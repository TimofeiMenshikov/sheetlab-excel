"""Original training quotas, group schedule and candidate selection for larger datasets."""
import argparse
from collections import Counter
from functools import lru_cache
import math
import random

import xl_dsl_data as dsl
import xl_joint_view as j
import xl_plan
import xl_plan_data as base
import xl_sheet_wide as wide
from xl_cases import create_prompt, get, put, sha

NAMES = ('mixmanual', 'mixnex', 'cmdmanual', 'cmdnex')
QUOTAS = {'mix': dict(E=250, W=350, P=125, S=275), 'cmd': dict(P=320, S=680)}
SEEDS = dict(P=1512202601, S=1512202602)
FRESH = 480
GROUPS = ('P', 'S')


def _block(groups, seed):
    seq = [k for k, n in groups.items() for _ in range(n)]
    random.Random(seed).shuffle(seq)
    return seq


def _extension(kind):
    if kind == 'mix':
        # 960 mixed tasks contain 240 E, 340 W, 120 P and 260 S.
        close = dict(E=10, W=10, P=5, S=15)
        return _block(close, 1512202610) + j.schedule() + _block(close, 1512202611)
    assert kind == 'cmd'
    # 480 commands contain 152 P and 328 S. Interleave both depths throughout.
    return (_block(dict(P=8, S=12), 1512202612)
            + [k for i in range(15) for k in _block(dict(P=32, S=68), 1512202620 + i)])


def _check_quota(kind, rows):
    assert len(rows) == 2000
    for i in (0, 1000):
        assert Counter(r['group'] for r in rows[i:i+1000]) == QUOTAS[kind]


@lru_cache(maxsize=1)
def _nex():
    import xl_joint_data as ds
    from pathlib import Path
    if not Path("xl_joint_nex.json").is_file():
        return {k: [] for k in "EWPS"}, ds.weights()
    data = get('xl_joint_nex.json')
    assert data['arm'] == 'nex' and set(data['records']) == set('EWPS')
    ideas = {k: v['data'] for k, v in data['records'].items()}
    assert all(ideas.values())
    return ideas, ds.weights()


class _Sampler:
    """Keep the original guided('nex') candidate window, weights and tie order."""
    def __init__(self, nex, seed):
        self.rng = random.Random(seed)
        self.usage = Counter()
        self.counts = Counter()
        self.nex = nex
        self.cache = {}
        if nex:
            self.ideas, self.priority = _nex()

    def options(self, k, row):
        key = (k, row['id'])
        if key not in self.cache:
            ops = set(j.actions(row))
            texts = [text for op, text in self.ideas[k] if op in ops]
            self.cache[key] = (texts, self.priority(row))
        return self.cache[key]

    def pick(self, k, pool):
        if not pool:
            raise RuntimeError(('exhausted training bank', k))
        if not self.nex:
            return j.adapt(pool.pop(0), k), ''
        choices = [(i, *self.options(k, z)) for i, z in enumerate(pool[:96])]
        choices = [item for item in choices if item[1]] or choices
        weights = [w / math.sqrt(1 + self.counts[k, pool[i]['family']]) for i, _, w in choices]
        i, texts, _ = self.rng.choices(choices, weights=weights)[0]
        lead = min(texts, key=lambda x: self.usage[x], default='')
        return j.adapt(pool.pop(i), k, lead), lead

    def observe(self, row, lead):
        self.counts[row['group'], row['family']] += 1
        self.usage[lead] += 1

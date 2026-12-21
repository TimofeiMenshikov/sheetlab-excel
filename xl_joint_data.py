"""Operation weighting used in the original profile selection."""
import math
import xl_joint_view as j
def weights():
    import xl_mined_plans as mp
    from xl_mine import mine
    matches=mp.stats()['requests_by_operation']
    cell=mine()['signals']
    mapping={'sumif':'sum','average':'mean','countif':'count','counta':'count','lookup':'key','arithmetic':'money',
             'running':'sum','weighted':'money','rolling':'mean','tier':'if','matrix':'key','pivot':'sum2','grid':'count2','duplicate':'count2'}
    def priority(r):
        if r['formula'].startswith('['):
            ops=j.actions(r)
            return 1+sum(math.sqrt(matches.get(op,0)) for op in ops)/len(ops)
        return 1+math.sqrt(cell.get(mapping.get(r['family'],r['family']),0))
    return priority

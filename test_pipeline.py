"""Small CPU checks using actual generated examples. No dataset or weights needed."""
import unittest
import xl_easy_data as easy
import xl_joint_view as joint
import xl_pipe
import xl_plan_data as plans
import xl_scale_data as scale
import xl_scale_focus as focus
from verify import check


class Pipeline(unittest.TestCase):
    def test_schedule(self):
        rows=[dict(group=k) for k in joint.schedule()+scale._extension('mix')]
        scale._check_quota('mix',rows)
        self.assertEqual(sum(sum(i<n for i in focus._mask(k)) for k,n in [('P',250),('S',550)]),320)

    def test_plans(self):
        rows=plans.generate(True)[:8]
        self.assertEqual(check(rows),24)
        for row in rows:
            plan=xl_pipe.decode(xl_pipe.encode(row['formula']))
            self.assertEqual(plan,row['formula'])
            self.assertIn('Target:',xl_pipe.convert(joint.adapt(row,'P')['prompt'],'clean'))

    def test_formulas(self):
        for row in easy.generate(True)[:12]:
            easy._validate(row)


if __name__=='__main__':
    unittest.main()

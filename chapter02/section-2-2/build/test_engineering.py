import math
import unittest

from engineering import NOMINAL, POINTS, max_pair, priority_outcome, project_xy


class ScatterTest(unittest.TestCase):
    def test_fixed_endpoints_and_pythagorean_distance(self):
        i,j,d=max_pair(POINTS)
        self.assertEqual((i,j),(0,4))
        x,y=POINTS[i]
        u,v=POINTS[j]
        self.assertAlmostEqual(d,math.sqrt((u-x)**2+(v-y)**2))
        self.assertNotEqual((i,j),max_pair(POINTS+(NOMINAL,))[:2])

    def test_isotropic_projection_preserves_distance_and_orientation(self):
        i,j,d=max_pair(POINTS)
        for origin,scale in (((10,90),140),((70,130),57)):
            a,b=[project_xy(POINTS[k],origin,scale) for k in (i,j)]
            self.assertAlmostEqual(math.dist(a,b),scale*d)
            self.assertLess(b[1],a[1])
            self.assertGreater(b[0],a[0])
            self.assertEqual(max_pair(tuple(project_xy(p,origin,scale) for p in POINTS))[:2],(i,j))


class PrioritiesTest(unittest.TestCase):
    def test_gate_and_unacceptable_delivery_short_circuit(self):
        self.assertEqual(priority_outcome({"gate":True}),"必须满足")
        self.assertEqual(priority_outcome({"gate":False,"delivery":True}),"必须满足")

    def test_discretionary_branches(self):
        base={"gate":False,"delivery":False}
        self.assertEqual(priority_outcome(dict(base,loss=True)),"应该满足")
        self.assertEqual(priority_outcome(dict(base,loss=False)),"可以增强或暂缓")


if __name__ == "__main__":
    unittest.main()

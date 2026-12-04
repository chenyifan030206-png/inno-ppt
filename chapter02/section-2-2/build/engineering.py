"""Data-space geometry and priority routes for editable teaching diagrams."""
from itertools import combinations
from math import dist

POINTS = ((.34,.31),(.43,.45),(.5,.49),(.48,.42),(.61,.62),(.53,.60),
          (.66,.56),(.44,.55),(.57,.48),(.63,.45))
NOMINAL = (.19, .19)
QUESTIONS = (
    ("gate", "属于强制门槛？", "必须满足", "delivery"),
    ("delivery", "缺失会使交付不可接受？", "必须满足", "loss"),
    ("loss", "缺失造成明显损失，但交付仍可接受？", "应该满足", "可以增强或暂缓"),
)


def max_pair(points):
    """Return two data indices and the maximum Euclidean distance in data units."""
    i, j = max(combinations(range(len(points)), 2), key=lambda ij: dist(points[ij[0]], points[ij[1]]))
    return i, j, dist(points[i], points[j])


def project_xy(point, origin, scale):
    """Map both axes at the same scale, with the page's Y axis pointing down."""
    x, y = point
    return origin[0] + x*scale, origin[1] - y*scale


def priority_outcome(answers):
    """Walk the same branches displayed in the authored decision tree."""
    route = {node: (yes, no) for node, _, yes, no in QUESTIONS}
    node = QUESTIONS[0][0]
    while node in route:
        yes, no = route[node]
        node = yes if answers[node] else no
    return node

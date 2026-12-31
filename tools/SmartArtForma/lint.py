"""What Office passes over without a word, told before it does: sizes given in two places, for nodes that do not exist, or
not given at all."""
from kit import D
from styles import LABELS

SPOT = {"w", "l", "r", "ctrX"}, {"h", "t", "b", "ctrY"}


def own(node):
    """The elements of a layout node down to the next layout nodes, which belong to it."""
    for child in node:
        yield child
        if child.tag != D + "layoutNode":
            yield from own(child)


def check(key, root):
    found = []
    nodes = list(root.iter(D + "layoutNode"))
    names = {n.get("name") for n in nodes}
    given = {}
    for node in nodes:
        for constraint in (c for part in own(node) if part.tag == D + "constrLst" for c in part):
            for name in (constraint.get("forName"), constraint.get("refForName")):
                if name and name not in names:
                    found.append(f"{node.get('name')}: size for {name}, which does not exist")
            if constraint.get("forName") and constraint.get("op") in (None, "none"):
                given.setdefault(constraint.get("forName"), set()).add(constraint.get("type"))
    for node in nodes:
        if node.get("styleLbl") not in (None, *LABELS):
            found.append(f"{node.get('name')}: no palette knows the label {node.get('styleLbl')}")
        parts = list(own(node))
        lists = [p for p in parts if p.tag == D + "constrLst"]
        direct = node.find(D + "constrLst") is not None
        if direct and len(lists) > 1:
            found.append(f"{node.get('name')}: sizes in the node and in a branch")
        if not any(p.tag == D + "presOf" for p in parts):
            found.append(f"{node.get('name')}: no presOf")
        algorithms = {p.get("type") for p in parts if p.tag == D + "alg"}
        if not algorithms:
            found.append(f"{node.get('name')}: no algorithm")
        if "composite" in algorithms:
            for child in (p for p in parts if p.tag == D + "layoutNode"):
                if any(p.tag == D + "alg" and p.get("type") == "conn" for p in own(child)):
                    continue
                types = given.get(child.get("name"), set()) | {c.get("type") for p in own(child) if p.tag == D + "constrLst" for c in p if not c.get("for")}
                for axis, size in zip(SPOT, "wh"):
                    if not (size in types or len(types & axis) > 1):
                        found.append(f"{child.get('name')}: no {size} in {node.get('name')}")
    return [f"{key}: {f}" for f in found]

"""Compare the named saves with the standard ZIP reader. Ignore compression and entry timestamps."""
import json
import os
import sys
from zipfile import ZipFile


def members(package):
    entries = package.infolist()
    names = [e.filename for e in entries]
    if not names or len(set(names)) != len(names):
        raise ValueError('empty package or duplicate part name')
    return names, [e.filename for e in sorted(entries, key=lambda e: e.header_offset)]


def compare(a, b):
    with ZipFile(a) as left, ZipFile(b) as right:
        before, physical = members(left)
        after, written = members(right)
        old, new = set(before), set(after)
        result = {}
        if old - new:
            result['removed'] = sorted(old - new)
        if new - old:
            result['added'] = sorted(new - old)
        if ([n for n in before if n in new] != [n for n in after if n in old] or
                [n for n in physical if n in new] != [n for n in written if n in old]):
            result['order'] = True
        changed = [n for n in before if n in new and left.read(n) != right.read(n)]
        if changed:
            result['changed'] = changed
        return result


differences = []
for name in json.load(sys.stdin):
    try:
        change = compare(os.path.join(sys.argv[1], name), os.path.join(sys.argv[2], name))
    except Exception as error:
        change = {'unreadable': str(error)}
    if change:
        differences.append(dict(file=name, **change))
json.dump(differences, sys.stdout)

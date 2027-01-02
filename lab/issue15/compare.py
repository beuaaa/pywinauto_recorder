"""Compare the replies written by record.py."""

import collections
import json
import sys


def load(name):
    with open(name, encoding='utf-8') as file:
        data = json.load(file)

    def order(element):
        return element['class'], element['auto_id'], element['name']

    # The ids follow the order of the roots, which changes from one run to the next: number the roots by name.
    roots = next(reply['value'] for request, reply in data['records'] if '"GetRoots"' in request)
    numbers = {root['id']: 'root %d' % number for number, root in enumerate(sorted(roots, key=order))}

    def clean(value):
        if isinstance(value, dict):
            return {key: '<pid>' if key == 'pid' else numbers.get(item, item) if key in ('id', 'element_id') else clean(item)
                    for key, item in value.items()}
        return [clean(item) for item in value] if isinstance(value, list) else value

    records = []
    for request, reply in data['records']:
        if request.startswith('{"action"'):
            request = json.dumps(clean(json.loads(request)), sort_keys=True)
        reply = clean(reply)
        if '"GetRoots"' in request:
            reply['value'].sort(key=order)
        records.append((request, reply))
    return records


first, second = load(sys.argv[1]), load(sys.argv[2])
differences = [(a, b) for a, b in zip(first, second) if a != b]
statuses = collections.Counter(reply.get('status_code') for _, reply in first)
actions = len({json.loads(request).get('action') for request, _ in first if request.startswith('{"action')})
print('%d and %d requests, %d actions, replies by status %s: %d differences' % (
    len(first), len(second), actions, dict(sorted(statuses.items())), len(differences)))
for a, b in differences[:int(sys.argv[3]) if len(sys.argv) > 3 else 10]:
    print('  ', a[0][:200], '\n      ', json.dumps(a[1])[:300], '\n      ', b[0][:100] if a[0] != b[0] else '',
          json.dumps(b[1])[:300])
sys.exit(1 if differences or len(first) != len(second) else 0)

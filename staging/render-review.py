"""Render a private offline review outside the repository. Never commit output."""
from pathlib import Path
import json,sys
data=json.load(sys.stdin)
assert len(data)==2 and all(len(s['points'])==14 for s in data)
assert len({p['id'] for s in data for p in s['points']})==28
template=Path(__file__).with_name('review-template.html').read_text()
with Path(sys.argv[1]).open('x') as out:
    out.write(template.replace('__PRIVATE_DATA__',json.dumps(data).replace('<','\\u003c')))

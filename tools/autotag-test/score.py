import json, re, subprocess, sys, collections
pdf, out = sys.argv[1], sys.argv[2]
ref = subprocess.run(['pdftotext', pdf, '-'], capture_output=True, text=True).stdout
norm = lambda t: re.findall(r"[a-z0-9]+", re.sub(r'\\\(.*?\\\)|\[\^[^\]]*\]', ' ', t.lower().replace('-\n', '')))
rw = norm(ref); rb = set(zip(rw, rw[1:]))
R = [json.loads(l) for l in open(out) if l.strip()]
live = [r for r in R if not r['skip']]
words = []; bad = 0; tot = 0
for r in live:
    if r['kind'] in ('p','h1','h2','h3','notes','ul','ol'):
        w = norm(r['text']); pairs = list(zip(w, w[1:])); tot += len(pairs); bad += sum(1 for p in pairs if p not in rb)
# clutter: lines repeated on 3+ pages that are not skipped
c = collections.Counter(re.sub(r'\d+', '#', r['text'])[:60] for r in R if r['text'])
clutter = sum(1 for r in live if r['text'] and c[re.sub(r'\d+', '#', r['text'])[:60]] >= 3)
frag = sum(1 for r in live if r['kind'] == 'p' and len(r['text'].strip()) < 25)
kinds = collections.Counter(r['kind'] for r in live)
print(f"order-score {100*(1-bad/max(1,tot)):.1f}%  (bad pairs {bad}/{tot})  clutter {clutter}  fragments {frag}  kinds {dict(kinds)}")
# block order: where each block's opening words appear in the reference text, and how often the order goes backwards
idx = {}
for i in range(len(rw) - 3): idx.setdefault(tuple(rw[i:i+4]), i)
pos = []
for r in live:
    if r['kind'] in ('p','h1','h2','h3','ul','ol'):
        w = norm(r['text'])
        if len(w) >= 6 and tuple(w[:4]) in idx: pos.append((r['p'], idx[tuple(w[:4])], r['text'][:40]))
back = [(a, b) for a, b in zip(pos, pos[1:]) if a[0] == b[0] and b[1] < a[1]]
split = sum(1 for a, b in zip(live, live[1:]) if a['kind'] == 'p' and b['kind'] == 'p' and not b.get('carry') and a['text'] and b['text'] and not re.search(r'[.:!?"”)\]]$', a['text'].strip()) and re.match(r'[a-z]', b['text'].strip()))
print(f"order-backwards {len(back)}/{len(pos)}  split-paragraphs {split}")
if '-c' in sys.argv:
    [print('   CLUTTER', r['p'], r['text'][:70]) for r in live if r['text'] and c[re.sub(r'\d+', '#', r['text'])[:60]] >= 3]
    [print('   FRAG', r['p'], r['text'][:70]) for r in live if r['kind'] == 'p' and len(r['text'].strip()) < 25]
    [print('   SPLIT', a['p'], a['text'][-50:], '||', b['text'][:40]) for a, b in zip(live, live[1:]) if a['kind'] == 'p' and b['kind'] == 'p' and not b.get('carry') and a['text'] and b['text'] and not re.search(r'[.:!?"”)\]]$', a['text'].strip()) and re.match(r'[a-z]', b['text'].strip())]
if '-v' in sys.argv: [print('   BACK', a, '->', b) for a, b in back[:15]]

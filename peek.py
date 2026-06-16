# -*- coding: utf-8 -*-
# 用法: python peek.py <tool-result-json-file> [abstract_chars]
import json, sys
sys.stdout.reconfigure(encoding='utf-8')
f = sys.argv[1]
alen = int(sys.argv[2]) if len(sys.argv) > 2 else 320
data = json.load(open(f, encoding='utf-8'))
arts = data.get('articles', data if isinstance(data, list) else [])
for a in arts:
    pmid = a.get('identifiers', {}).get('pmid', '?')
    doi = a.get('identifiers', {}).get('doi', '')
    j = a.get('journal', {}).get('iso_abbreviation') or a.get('journal', {}).get('title', '?')
    pd = a.get('publication_date', {})
    date = f"{pd.get('year','?')}-{pd.get('month','')}"
    types = ','.join(a.get('article_types', []))
    title = (a.get('title') or '').strip()
    ab = (a.get('abstract') or '').strip().replace('\n', ' ')
    print(f"PMID {pmid} | {j} | {date} | {types}")
    print(f"  T: {title}")
    print(f"  DOI: {doi}")
    if ab:
        print(f"  A: {ab[:alen]}")
    print()

"""Write parsed month JSONs (from sync_sheet.py) into the dashboard's <script id="liveData"> block.

Usage: python3 embed_data.py <months_dir> <dashboard.html> [sheet_modified_time]
sheet_modified_time is the sheet's Drive modifiedTime (ISO 8601); the page shows it as "updated".
Prints CHANGED (file rewritten, syncedAt bumped) or UNCHANGED (file untouched).
"""
import datetime, glob, json, os, re, sys

BLOCK = re.compile(r'(<script type="application/json" id="liveData">)(.*?)(</script>)', re.S)


def merge_month(cur, new):
    """Merge a Sheet month into the same month already on the page.

    A month on the page may have been built from the member-backend download (member_export.py) while the Sheet
    only carries part of it (e.g. one store row plus the CRM usage figures). So per store: the Sheet's row replaces
    the page's only when it has member numbers (cum / monthly / shipped); an all-zero Sheet row keeps the page's row.
    chat / chatStores / tags are taken from the Sheet whenever it has them. Channel totals are re-summed."""
    has_numbers = lambda s: any(s.get(k) for k in ('cum', 'monthly', 'shipped'))
    sheet_rows = {s['name']: s for s in new['stores']}
    stores = [sheet_rows[s['name']] if s['name'] in sheet_rows and has_numbers(sheet_rows[s['name']]) else s
              for s in cur['stores']]
    stores += [s for s in new['stores'] if s['name'] not in {c['name'] for c in cur['stores']} and has_numbers(s)]
    out = {**cur, 'stores': stores}
    for ch, is_sr in (('dds', False), ('showroom', True)):
        rows = [s for s in stores if s['name'].startswith('Showroom') == is_sr]
        tot = {k: sum(s.get(k, 0) for s in rows) for k in ('cum', 'monthly', 'shipped')}
        if all('conv' in s for s in rows):
            tot['conv'] = sum(s['conv'] for s in rows)
        out[ch] = tot
    for x in ('chat', 'chatStores', 'tags'):
        if x in new:
            out[x] = new[x]
    return out


def main(months_dir, html_path, sheet_modified=None):
    months = {}
    for f in sorted(glob.glob(os.path.join(months_dir, '*.json'))):
        months[os.path.splitext(os.path.basename(f))[0]] = json.load(open(f, encoding='utf-8'))
    if not months:
        sys.exit('no month files found — refusing to blank the dashboard')
    html = open(html_path, encoding='utf-8').read()
    m = BLOCK.search(html)
    if not m:
        sys.exit('liveData block not found in ' + html_path)
    current = json.loads(m.group(2).replace('<\\/', '</'))
    sheet_modified = sheet_modified or current.get('sheetModifiedAt')
    # Months already on the page but absent from months_dir (e.g. ones built from the member-backend download
    # by member_export.py) are kept; a month present in both is replaced by the new data.
    cur_months = current.get('months', {})
    for k in list(months):
        if k in cur_months:
            months[k] = merge_month(cur_months[k], months[k])
    months = {**cur_months, **months}
    if current.get('months') == months and current.get('sheetModifiedAt') == sheet_modified:
        print('UNCHANGED')
        return
    payload = {'syncedAt': datetime.datetime.now(datetime.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'), 'months': months}
    if sheet_modified:
        payload['sheetModifiedAt'] = sheet_modified
    body = json.dumps(payload, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/')
    html = html[:m.start(2)] + body + html[m.end(2):]
    open(html_path, 'w', encoding='utf-8').write(html)
    print('CHANGED', sorted(months))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else None)

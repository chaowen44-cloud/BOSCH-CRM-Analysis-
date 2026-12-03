"""Build one month of dashboard data from the member-backend download (會員後台匯出 xlsx).

Usage: python3 member_export.py <download.xlsx> <YYYYMM> <out_dir> [--ref docs/index.html]
                                [--carry "store name"]... [--status]

The download is one row per member x order. Members are de-duplicated by 會員ID; the month cut-off is the
member's 會員建立時間 (a member counts in every month from the one they were created in).
Per store (所屬店櫃; a member in several stores counts once in each):
  cum      members created on or before the end of <YYYYMM>
  monthly  members created inside <YYYYMM>
Writes <out_dir>/<YYYYMM>.json in the same shape sync_sheet.py writes (feed it to embed_data.py).

Store list and order come from the newest month already in --ref's liveData. Stores that cannot be derived
from the download are NOT guessed:
  * --carry NAME copies that store's cum/shipped/conv from the newest month and sets monthly 0 (cum can only
    grow, so this is the conservative placeholder until the real figure is supplied).
  * "shipped" (結案筆數) / "conv" (轉換筆數) come from the member tags, as the dashboard's 涵蓋範圍 says. Tags
    are a rolling status, so the download's current tags are used as-is (no month cut on the tags). Without
    --status shipped is 0 and conv is left out (the page then shows "–" for the conversion rate).
    DDS:      conv = 客戶狀態 已結單 未出貨 / 已結單 已出貨
              closed = conv + 至其他通路購買 / 環境因素 無法安裝 / 無購買意願
    Showroom: conv = 客戶類型 已購客 only (已購建案客 is NOT counted)
              closed = conv + 客戶狀態 至其他通路購買 / 環境因素 無法安裝 / 無購買意願
              (the sheet's 暫時無需求 has no tag in the download, so it cannot be counted)
    Each member counts once per store.
chat / chatStores / tags are CRM usage figures and are never derived here.
"""
import argparse, collections, json, os, re, sys
import openpyxl

SHOWROOM_ALIAS = {'台北旗艦店': 'Showroom- Taipei', '台中展示中心': 'Showroom- Taichung',
                  '新竹展示中心': 'Showroom- Hsinchu', '高雄旗艦店': 'Showroom- Kaohsiung'}
IGNORE_STORES = {'愛酷分店'}  # internal test store, never shown on the dashboard
CONV = ('已結單 未出貨', '已結單 已出貨')
CLOSED = CONV + ('至其他通路購買', '環境因素 無法安裝', '無購買意願')
SR_CLOSED = CLOSED[2:]
BLOCK = re.compile(r'<script type="application/json" id="liveData">(.*?)</script>', re.S)


def squash(s):
    return re.sub(r'\s+', '', s)


def read_members(path):
    ws = openpyxl.load_workbook(path, read_only=True, data_only=True).active
    rows = ws.iter_rows(values_only=True)
    head = {k: i for i, k in enumerate(next(rows))}
    for need in ('會員ID', '會員建立時間', '所屬店櫃', '標籤'):
        if need not in head:
            sys.exit('column missing from the download: ' + need)
    members = {}
    for r in rows:
        mid = r[head['會員ID']]
        if mid is None or mid in members:
            continue
        created = str(r[head['會員建立時間']] or '')
        members[mid] = {
            'ym': created[:7].replace('-', ''),
            'stores': [x.strip() for x in str(r[head['所屬店櫃']] or '').split(',') if x.strip()],
            'tags': [t.strip() for t in str(r[head['標籤']] or '').split(',') if t.strip()],
        }
    return members


def tag_values(member, raw_store, kind):
    """Values of one tag kind (客戶狀態 / 客戶類型) this member carries for one store; tags look like
    "南紡-台南-客戶狀態- 已結單 已出貨"."""
    prefix = raw_store + '-' + kind + '-'
    return {re.sub(r'\s+', ' ', t[len(prefix):]).strip() for t in member['tags'] if t.startswith(prefix)}


def main(a):
    html = open(a.ref, encoding='utf-8').read()
    live = json.loads(BLOCK.search(html).group(1).replace('<\\/', '</'))
    ref_id = max(m for m in live['months'] if m < a.month) if any(m < a.month for m in live['months']) else None
    if ref_id is None:
        sys.exit('no earlier month in ' + a.ref + ' to take the store list from')
    ref = live['months'][ref_id]
    by_squash = {squash(s['name']): s['name'] for s in ref['stores']}
    to_name = lambda raw: SHOWROOM_ALIAS.get(raw) or by_squash.get(squash(raw))

    members = read_members(a.xlsx)
    stat = {s['name']: {'cum': 0, 'monthly': 0, 'shipped': 0, 'conv': 0} for s in ref['stores']}
    unknown = collections.Counter()
    for m in members.values():
        if m['ym'] > a.month:
            continue  # created after the cut-off: belongs to a later month
        for raw in m['stores']:
            if raw in IGNORE_STORES:
                continue
            name = to_name(raw)
            if name is None:
                unknown[raw] += 1
                continue
            row = stat[name]
            row['cum'] += 1
            if m['ym'] == a.month:
                row['monthly'] += 1
            if a.status:
                vals = tag_values(m, raw, '客戶狀態')
                if name.startswith('Showroom'):
                    bought = '已購客' in tag_values(m, raw, '客戶類型')
                    row['conv'] += bought
                    row['shipped'] += bought or any(v in SR_CLOSED for v in vals)
                else:
                    row['conv'] += any(v in CONV for v in vals)
                    row['shipped'] += any(v in CLOSED for v in vals)

    carried = []
    for name in a.carry:
        old = next((s for s in ref['stores'] if s['name'] == name), None)
        if old is None:
            sys.exit('--carry: no such store in ' + ref_id + ': ' + name)
        stat[name] = {'cum': old['cum'], 'monthly': 0, 'shipped': old['shipped'], 'conv': old.get('conv', 0)}
        carried.append(name)

    stores, doc = [], {}
    for s in ref['stores']:
        row = dict(stat[s['name']])
        has_conv = a.status or s['name'] in carried and 'conv' in s
        if not has_conv:
            row.pop('conv')
        stores.append({'name': s['name'], **row})
    for ch, is_sr in (('dds', False), ('showroom', True)):
        rows = [s for s in stores if s['name'].startswith('Showroom') == is_sr]
        tot = {k: sum(s[k] for s in rows) for k in ('cum', 'monthly', 'shipped')}
        if all('conv' in s for s in rows):
            tot['conv'] = sum(s['conv'] for s in rows)
        doc[ch] = tot
    doc['stores'] = stores
    os.makedirs(a.out_dir, exist_ok=True)
    json.dump(doc, open(os.path.join(a.out_dir, a.month + '.json'), 'w', encoding='utf-8'), ensure_ascii=False)

    later = sum(1 for m in members.values() if m['ym'] > a.month)
    print(f"{a.month}: {len(members)} members in the download, {later} created after the cut-off (left for later months)")
    print(f"  DDS {doc['dds']}\n  Showroom {doc['showroom']}")
    if carried:
        print('  carried from', ref_id, '(not in the download):', ', '.join(carried))
    for raw, n in unknown.items():
        print(f"  WARNING: store '{raw}' is not on the dashboard — {n} member(s) skipped")


if __name__ == '__main__':
    p = argparse.ArgumentParser()
    p.add_argument('xlsx'); p.add_argument('month'); p.add_argument('out_dir')
    p.add_argument('--ref', default=os.path.join(os.path.dirname(__file__), '..', '..', 'docs', 'index.html'))
    p.add_argument('--carry', action='append', default=[])
    p.add_argument('--status', action='store_true')
    a = p.parse_args()
    if not re.fullmatch(r'\d{6}', a.month):
        sys.exit('month must be YYYYMM')
    main(a)

#!/usr/bin/env python3
"""
FLASH_REPORT 自動更新程式

1. 用 Google 服務帳號讀取指定的 Drive 資料夾（含所有子資料夾）
2. 找出所有 Excel 檔（.xlsx / .xls / Google 試算表），只採用含閃測資料（SN / PM 欄位）的檔案
3. 只下載新增或有修改的檔案（快取在 cache/ 目錄）
4. 解析每片模組的閃測數據，依序號去重
5. 重新產生網頁資料檔（web/data/ 裡的 files.js、pallets.js、m0~m3.js、meta.js）

用法：
  python update.py                     # 依 config.json 執行（Windows 請用 update.bat）
  python update.py --local-dir 資料夾   # 不連 Drive，直接解析本機資料夾裡的 Excel（測試用）
"""
import argparse, collections, datetime as dt, io, json, os, re, shutil, sys, tempfile

import openpyxl
import xlrd

HERE = os.path.dirname(os.path.abspath(__file__))
XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
XLS = 'application/vnd.ms-excel'
GSHEET = 'application/vnd.google-apps.spreadsheet'
META_KEYS = ['Module Type', 'Container No', 'Seal No', 'Cell Type', 'Date', 'Module Size']


def log(*a):
    print(dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S'), *a, flush=True)


# ---------------------------------------------------------------- Google Drive
def drive_service(key_file):
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    creds = service_account.Credentials.from_service_account_file(
        key_file, scopes=['https://www.googleapis.com/auth/drive.readonly'])
    return build('drive', 'v3', credentials=creds, cache_discovery=False)


def list_all(svc, keyword):
    """不限資料夾：列出這個帳戶「看得到」的所有 Excel / Google 試算表（我的雲端硬碟＋與我共用＋共用雲端硬碟）。"""
    out, token = [], None
    fields = 'nextPageToken, files(id,name,mimeType,modifiedTime,md5Checksum,size,parents)'
    q = "trashed=false and (" + " or ".join(f"mimeType='{m}'" for m in (XLSX, XLS, GSHEET)) + ")"
    while True:
        r = svc.files().list(q=q, fields=fields, pageSize=1000, pageToken=token, corpora='allDrives',
                             supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
        for f in r.get('files', []):
            if not keyword or keyword.upper() in f['name'].upper():
                out.append(f)
        token = r.get('nextPageToken')
        if not token:
            break
    cache = {}
    for f in out:
        f['folder'] = folder_path(svc, (f.get('parents') or [None])[0], cache)
    return out


def folder_path(svc, fid, cache, depth=0):
    """把資料夾 ID 轉成「上層/下層」路徑；服務帳號看不到的上層就停止。"""
    if not fid or depth > 8:
        return ''
    if fid not in cache:
        try:
            m = svc.files().get(fileId=fid, fields='name,parents', supportsAllDrives=True).execute()
            up = folder_path(svc, (m.get('parents') or [None])[0], cache, depth + 1)
            cache[fid] = (up + '/' if up else '') + m.get('name', '')
        except Exception:
            cache[fid] = ''
    return cache[fid]


def list_reports(svc, root_id, keyword):
    """遞迴列出 root 底下所有 Excel / Google 試算表；keyword 不是空白時，只取檔名含 keyword 的檔案。
    folder_id 填 "ALL"（或留空）時改為掃描整個雲端硬碟。"""
    if not root_id or str(root_id).strip().upper() in ('ALL', 'MY-DRIVE', 'MYDRIVE'):
        return list_all(svc, keyword)
    try:
        root_name = svc.files().get(fileId=root_id, fields='name', supportsAllDrives=True).execute().get('name', '')
    except Exception:
        root_name = ''
    out, queue, seen, path = [], [root_id], set(), {root_id: root_name}
    fields = 'nextPageToken, files(id,name,mimeType,modifiedTime,md5Checksum,size,parents)'
    while queue:
        fid = queue.pop()
        if fid in seen:
            continue
        seen.add(fid)
        token = None
        while True:
            r = svc.files().list(q=f"'{fid}' in parents and trashed=false", fields=fields,
                                 pageSize=1000, pageToken=token,
                                 supportsAllDrives=True, includeItemsFromAllDrives=True).execute()
            for f in r.get('files', []):
                if f['mimeType'] == 'application/vnd.google-apps.folder':
                    queue.append(f['id'])
                    path[f['id']] = (path.get(fid) + '/' if path.get(fid) else '') + f['name']
                elif f['mimeType'] in (XLSX, XLS, GSHEET) and (not keyword or keyword.upper() in f['name'].upper()):
                    f['folder'] = path.get(fid, '')
                    out.append(f)
            token = r.get('nextPageToken')
            if not token:
                break
    return out


def download(svc, f, dest):
    from googleapiclient.http import MediaIoBaseDownload
    if f['mimeType'] == GSHEET:
        req = svc.files().export_media(fileId=f['id'], mimeType=XLSX)
    else:
        req = svc.files().get_media(fileId=f['id'], supportsAllDrives=True)
    buf = io.BytesIO()
    dl = MediaIoBaseDownload(buf, req, chunksize=8 * 1024 * 1024)
    done = False
    while not done:
        _, done = dl.next_chunk()
    tmp = dest + '.part'
    with open(tmp, 'wb') as fh:
        fh.write(buf.getvalue())
    os.replace(tmp, dest)


def sync(cfg, cache_dir):
    svc = drive_service(cfg['service_account_key'])
    files = list_reports(svc, cfg['folder_id'], cfg.get('keyword', ''))
    log(f'Drive 上找到 {len(files)} 個報告檔')
    idx_path = os.path.join(cache_dir, 'index.json')
    old = json.load(open(idx_path, encoding='utf-8')) if os.path.exists(idx_path) else {}
    new, n_dl = {}, 0
    for f in files:
        ext = '.xls' if f['mimeType'] == XLS else '.xlsx'
        local = os.path.join(cache_dir, f['id'] + ext)
        stamp = f.get('md5Checksum') or f['modifiedTime']
        o = old.get(f['id'])
        if not (o and o.get('stamp') == stamp and os.path.exists(local)):
            try:
                download(svc, f, local)
                n_dl += 1
            except Exception as e:  # 下載失敗就沿用舊檔
                log('下載失敗，略過：', f['name'], e)
                if not os.path.exists(local):
                    continue
        new[f['id']] = dict(title=f['name'], stamp=stamp, local=local, modified=f['modifiedTime'],
                            folder=f.get('folder', ''),
                            link=f'https://drive.google.com/file/d/{f["id"]}/view')
    for fid, o in old.items():  # Drive 上已刪除的檔案，從快取移除
        if fid not in new and os.path.exists(o['local']):
            os.remove(o['local'])
    json.dump(new, open(idx_path, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    log(f'下載 {n_dl} 個新增或修改的檔案')
    return new


def local_files(folder):
    out = {}
    for name in sorted(os.listdir(folder)):
        if name.lower().endswith(('.xlsx', '.xls')) and not name.startswith('~$'):
            out[name] = dict(title=name, local=os.path.join(folder, name), link='', modified='')
    return out


# ---------------------------------------------------------------- 解析
def sheets_of(path):
    if path.lower().endswith('.xls'):
        wb = xlrd.open_workbook(path)
        for sh in wb.sheets():
            yield sh.name, (sh.row_values(i) for i in range(sh.nrows))
    else:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for ws in wb.worksheets:
            yield ws.title, ws.iter_rows(values_only=True)


def num(x):
    if x is None or x == '':
        return None
    try:
        return float(str(x).strip().replace('%', ''))
    except ValueError:
        return None


def parse_file(path):
    """每張工作表找 SN / PM 標題列，標題列上方讀 Module Type、Container No、Date 等資訊。"""
    recs = []
    for _, rows in sheets_of(path):
        meta, hdr = {}, None
        for r in rows:
            r = list(r)
            if hdr is None:
                cells = [str(c).strip() if c is not None else '' for c in r]
                up = [c.upper() for c in cells]
                if 'SN' in up and 'PM' in up:
                    hdr = {c: i for i, c in enumerate(up) if c}
                    continue
                for c in cells:
                    for k in META_KEYS:
                        if c.startswith(k + ':'):
                            meta[k] = c.split(':', 1)[1].strip()
                continue
            g = lambda k: r[hdr[k]] if k in hdr and hdr[k] < len(r) else None
            sn = g('SN')
            pm = num(g('PM'))
            if sn is None or str(sn).strip() == '' or pm is None:
                continue
            ff = num(g('FF'))
            if ff is not None and ff <= 1.5:
                ff *= 100
            recs.append(dict(sn=str(sn).strip(), pallet=str(g('PALLETSN') or '').strip(),
                             ctr=meta.get('Container No', ''), model=meta.get('Module Type', ''),
                             date=meta.get('Date', ''), pm=pm, voc=num(g('VOC')), isc=num(g('ISC')),
                             vm=num(g('VM')), im=num(g('IM')), ff=ff))
    return recs


def norm_date(s):
    m = re.search(r'(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})', s or '')
    return f'{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}' if m else ''


def build(files, out_dir):
    file_list, all_recs, skipped = [], [], 0
    for fid, f in sorted(files.items(), key=lambda kv: kv[1]['title']):
        try:
            recs = parse_file(f['local'])
        except Exception as e:
            log('解析失敗，略過：', f['title'], e)
            recs = []
        if not recs:  # 沒有閃測資料（找不到 SN / PM 標題列）的 Excel 不列入
            skipped += 1
            continue
        n = len(file_list)
        file_list.append((fid, f))
        f['rows'] = len(recs)
        for r in recs:
            r['fi'] = n
            r['date'] = norm_date(r['date'])
        all_recs += recs
    log(f'掃描 {len(files)} 個 Excel，其中 {len(file_list)} 個有閃測資料（略過 {skipped} 個），共 {len(all_recs):,} 列')
    if not file_list:
        sys.exit('沒有任何檔案含閃測資料，網頁資料未更動')

    # 補櫃號（同棧板）與測試日期（同序號）
    pal_ctr = collections.defaultdict(collections.Counter)
    sn_date = {}
    for r in all_recs:
        if r['ctr'] and r['pallet']:
            pal_ctr[r['pallet']][r['ctr']] += 1
        if r['date'] and (r['sn'] not in sn_date or r['date'] < sn_date[r['sn']]):
            sn_date[r['sn']] = r['date']
    for r in all_recs:
        if not r['ctr'] and r['pallet'] in pal_ctr:
            r['ctr'] = pal_ctr[r['pallet']].most_common(1)[0][0]
        if not r['date']:
            r['date'] = sn_date.get(r['sn'], '')

    # 依序號去重：優先保留有櫃號、日期較早的那一筆
    sn_files = collections.defaultdict(set)
    best = {}
    for r in all_recs:
        sn_files[r['sn']].add(r['fi'])
        k = (r['ctr'] == '', r['date'] or '9999')
        if r['sn'] not in best or k < best[r['sn']][0]:
            best[r['sn']] = (k, r)
    mods = [v[1] for v in best.values()]
    mods.sort(key=lambda r: (r['date'] or '9999', r['ctr'], r['pallet'], r['sn']))

    pid = {}
    for r in mods:
        key = (r['pallet'], r['ctr'], r['model'], r['date'])
        r['pid'] = pid.setdefault(key, len(pid))

    data_dir = os.path.join(out_dir, 'data')
    os.makedirs(data_dir, exist_ok=True)
    tmp = tempfile.mkdtemp(dir=data_dir, prefix='.tmp')
    clean = lambda s: str(s).replace(',', ' ').replace('\n', ' ').replace('\r', ' ')
    f3 = lambda x: '' if x is None else f'{x:.3f}'.rstrip('0').rstrip('.')

    def write_js(name, var, value):
        # 資料寫成 .js，網頁用 <script> 載入，雙擊 index.html（file://）或放在網路磁碟都能讀
        with open(os.path.join(tmp, name), 'w', encoding='utf-8', newline='\n') as fh:
            fh.write(f'window.{var}=' + json.dumps(value, ensure_ascii=False) + ';\n')

    write_js('pallets.js', 'FQ_P', 'pallet,ctr,model,date\n' + ''.join(','.join(clean(x) for x in k) + '\n' for k in pid))
    parts = 4
    step = -(-len(mods) // parts) if mods else 1
    for i in range(parts):
        lines = ['sn,pid,pm,voc,isc,vm,im,ff,files']
        for r in mods[i * step:(i + 1) * step]:
            fs = ';'.join(str(x) for x in sorted(sn_files[r['sn']]))
            lines.append(f"{clean(r['sn'])},{r['pid']},{f3(r['pm'])},{f3(r['voc'])},{f3(r['isc'])},"
                         f"{f3(r['vm'])},{f3(r['im'])},{'' if r['ff'] is None else round(r['ff'], 2)},{fs}")
        write_js(f'm{i}.js', f'FQ_M{i}', '\n'.join(lines) + '\n')
    write_js('files.js', 'FQ_FILES', [dict(t=f['title'], u=f['link'], p=f.get('folder', '')) for _, f in file_list])
    now = dt.datetime.now().astimezone()
    write_js('meta.js', 'FQ_META', dict(updated=now.isoformat(timespec='seconds'), v=now.strftime('%Y%m%d%H%M%S'),
                                        files=len(file_list), rows=len(all_recs), modules=len(mods),
                                        containers=len({r['ctr'] for r in mods if r['ctr']})))

    # 先換資料檔，最後才換 meta.js，避免網頁讀到一半新一半舊
    names = ['files.js', 'pallets.js'] + [f'm{i}.js' for i in range(parts)] + ['meta.js']
    for n in names:
        os.replace(os.path.join(tmp, n), os.path.join(data_dir, n))
    shutil.rmtree(tmp, ignore_errors=True)
    log(f'完成：{len(mods):,} 片模組（不重複序號），{len(pid):,} 個棧板，輸出到 {out_dir}')


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--config', default=os.path.join(HERE, 'config.json'))
    ap.add_argument('--local-dir', help='不連 Drive，直接解析這個資料夾裡的 Excel')
    a = ap.parse_args()
    cfg = json.load(open(a.config, encoding='utf-8')) if os.path.exists(a.config) else {}
    out_dir = os.path.abspath(os.path.join(HERE, cfg.get('output_dir', '../web')))
    os.makedirs(out_dir, exist_ok=True)
    if a.local_dir:
        files = local_files(a.local_dir)
    else:
        if not cfg:
            sys.exit('找不到 config.json，請先依 README 設定')
        if not os.path.isabs(cfg['service_account_key']):
            cfg['service_account_key'] = os.path.join(HERE, cfg['service_account_key'])
        cache = os.path.join(HERE, 'cache')
        os.makedirs(cache, exist_ok=True)
        files = sync(cfg, cache)
    if not files:
        sys.exit('沒有找到任何報告檔，網頁資料未更動')
    build(files, out_dir)


if __name__ == '__main__':
    main()

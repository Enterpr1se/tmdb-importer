"""
movie_name_scan.py：掃描 TMDB 所有電影嘅中文片名，加入 data/tw_hk_name.xlsx 嘅「Movie name」頁。

做法：
1. 下載 TMDB 每日電影 ID 匯出檔（files.tmdb.org，約 110 萬部），按熱門度由高到低逐部攞 /movie/{id}/translations。
   掃過嘅結果記錄喺 data/movie_name_scan.db，可以隨時 Ctrl+C 停，下次由未掃嘅繼續。
   之後每次運行：只掃新電影，同埋 TMDB 最近 14 日內有改動（/movie/changes）嘅電影。
2. 有 zh-HK 片名嘅電影：zh-TW、zh-CN 片名用主程式同一套轉換（normalize_to_hk + 中英數加空格，唔用 AI）繁體化，
   一部電影一行：TW Name | CN Name | HK Name（都加《》）。轉換後同 HK 一樣嘅格留空，CN 同 TW 一樣都留空。
   主程式（excel_handler._load_and_cache_sheet）會將 TW Name、CN Name 都換成 HK Name。
3. 寫入前：(名, HK 名) 已存在嗰格留空、成行都已有就唔加；新加嘅互相去重；頁入面原有一模一樣嘅重複行會刪走（保留第一行）。
   舊格式（冇 CN Name 欄）會自動喺 HK Name 前面插入 CN Name 欄。
   用 openpyxl 改（保留格式）、先備份到 data/backup/、經暫存檔驗證後先取代。Excel 開住個檔就唔寫，叫你關咗先。

注意：同一個 TW 名對應唔同 HK 名都照加（用家決定）；主程式讀取時同一個 TW 名用最後嗰行。
"""
import datetime as dt
import gzip
import json
import logging
import os
import queue
import re
import shutil
import sqlite3
import sys
import threading
import time

import requests

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
os.chdir(ROOT)  # OpenCC 字典、data/ 都用相對路徑
sys.path.insert(0, ROOT)

DB_PATH = os.path.join('data', 'movie_name_scan.db')
EXPORT_DIR = os.path.join('data', 'tmdb_exports')
XLSX_PATH = os.path.join('data', 'tw_hk_name.xlsx')
SHEET = 'Movie name'
API = 'https://api.themoviedb.org/3'
EXPORT_URL = 'http://files.tmdb.org/p/exports/{kind}_ids_{date}.json.gz'

WORKERS = 12
RATE_PER_SEC = 35          # TMDB 大約每秒 50 個請求上限，留啲位
COMMIT_EVERY = 500
CHANGES_MAX_DAYS = 14      # /movie/changes 最多查 14 日

logging.basicConfig(level=logging.WARNING, format='%(asctime)s - %(levelname)s - %(message)s')
log = logging.getLogger('movie_name_scan')
log.setLevel(logging.INFO)

CJK_RE = re.compile(r'[㐀-䶿一-鿿豈-﫿]')


# ---------------------------------------------------------------- 設定 / DB
def load_token():
    with open(os.path.join(ROOT, 'configs.json'), encoding='utf-8') as f:
        tok = json.load(f).get('tmdb_api')
    if not tok:
        sys.exit('configs.json 冇 tmdb_api，無法掃描。')
    return tok


def open_db():
    os.makedirs('data', exist_ok=True)
    con = sqlite3.connect(DB_PATH, check_same_thread=False)
    con.execute('PRAGMA journal_mode=WAL')
    con.execute('''CREATE TABLE IF NOT EXISTS movies (
        id INTEGER PRIMARY KEY, tw TEXT, cn TEXT, hk TEXT,
        scanned_at REAL, stale INTEGER DEFAULT 0)''')
    con.execute('CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)')
    con.commit()
    return con


def meta_get(con, key):
    row = con.execute('SELECT value FROM meta WHERE key=?', (key,)).fetchone()
    return row[0] if row else None


def meta_set(con, key, value):
    con.execute('INSERT OR REPLACE INTO meta(key, value) VALUES(?, ?)', (key, value))
    con.commit()


# ---------------------------------------------------------------- 匯出檔
def download_export(kind):
    """下載最新嘅 TMDB 每日匯出檔（kind = movie / adult_movie），回傳 [(id, popularity)]。"""
    os.makedirs(EXPORT_DIR, exist_ok=True)
    today = dt.datetime.now(dt.timezone.utc).date()
    for back in range(0, 5):
        date = (today - dt.timedelta(days=back)).strftime('%m_%d_%Y')
        path = os.path.join(EXPORT_DIR, f'{kind}_ids_{date}.json.gz')
        if not os.path.exists(path):
            url = EXPORT_URL.format(kind=kind, date=date)
            try:
                r = requests.get(url, timeout=60, stream=True)
            except requests.RequestException as e:
                log.warning(f'下載 {url} 失敗：{e}')
                continue
            if r.status_code != 200:
                continue
            print(f'下載 TMDB 匯出檔 {os.path.basename(path)} ...')
            tmp = path + '.part'
            with open(tmp, 'wb') as f:
                for chunk in r.iter_content(1 << 20):
                    f.write(chunk)
            os.replace(tmp, path)
        # 刪舊匯出檔
        for name in os.listdir(EXPORT_DIR):
            if name.startswith(f'{kind}_ids_') and name != os.path.basename(path):
                try:
                    os.remove(os.path.join(EXPORT_DIR, name))
                except OSError:
                    pass
        items = []
        with gzip.open(path, 'rt', encoding='utf-8') as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    d = json.loads(line)
                    items.append((int(d['id']), float(d.get('popularity') or 0)))
                except (ValueError, KeyError):
                    continue
        print(f'{kind} 匯出檔（{date}）：{len(items):,} 部')
        return items
    sys.exit(f'搵唔到最近 5 日嘅 TMDB {kind} 匯出檔。')


# ---------------------------------------------------------------- API
class RateLimiter:
    def __init__(self, per_sec):
        self.interval = 1.0 / per_sec
        self.lock = threading.Lock()
        self.next_t = time.monotonic()
        self.pause_until = 0.0

    def wait(self):
        with self.lock:
            now = time.monotonic()
            t = max(self.next_t, now, self.pause_until)
            self.next_t = t + self.interval
        delay = t - time.monotonic()
        if delay > 0:
            time.sleep(delay)

    def back_off(self, seconds):
        with self.lock:
            self.pause_until = max(self.pause_until, time.monotonic() + seconds)


def make_session(token):
    s = requests.Session()
    s.headers.update({'Authorization': f'Bearer {token}', 'accept': 'application/json'})
    return s


def api_get(session, limiter, path, params=None, stop=None, tries=6):
    """回傳 (status, json)；404 → (404, None)；多次失敗 → (None, None)。"""
    for attempt in range(tries):
        if stop is not None and stop.is_set():
            return None, None
        limiter.wait()
        try:
            r = session.get(API + path, params=params, timeout=20)
        except requests.RequestException:
            time.sleep(min(2 ** attempt, 30))
            continue
        if r.status_code == 200:
            try:
                return 200, r.json()
            except ValueError:
                time.sleep(1)
                continue
        if r.status_code == 404:
            return 404, None
        if r.status_code == 429:
            wait = float(r.headers.get('Retry-After') or 10)
            log.warning(f'TMDB 限流（429），暫停 {wait:.0f} 秒')
            limiter.back_off(wait)
            continue
        time.sleep(min(2 ** attempt, 30))
    return None, None


def zh_titles(translations):
    out = {}
    for t in translations or ():
        if t.get('iso_639_1') == 'zh' and t.get('iso_3166_1') in ('TW', 'CN', 'HK'):
            title = ((t.get('data') or {}).get('title') or '').strip()
            if title:
                out[t['iso_3166_1']] = title
    return out


# ---------------------------------------------------------------- 掃描
def mark_changed(con, session, limiter):
    """將 TMDB 最近有改動、之前掃過嘅電影標記為要重掃。"""
    today = dt.date.today()
    last = meta_get(con, 'changes_checked')
    if last is None:
        meta_set(con, 'changes_checked', today.isoformat())
        return 0
    start = max(dt.date.fromisoformat(last), today - dt.timedelta(days=CHANGES_MAX_DAYS - 1))
    if start > today:
        return 0
    ids, page, pages = set(), 1, 1
    while page <= pages and page <= 500:
        status, j = api_get(session, limiter, '/movie/changes',
                            {'start_date': start.isoformat(), 'end_date': today.isoformat(), 'page': page})
        if status != 200:
            print('攞 TMDB 改動清單失敗，今次唔重掃改動咗嘅電影。')
            return 0
        pages = j.get('total_pages') or 1
        ids.update(int(x['id']) for x in j.get('results', []) if x.get('id'))
        page += 1
    n = 0
    for chunk_start in range(0, len(ids), 900):
        chunk = list(ids)[chunk_start:chunk_start + 900]
        cur = con.execute(f'UPDATE movies SET stale=1 WHERE id IN ({",".join("?" * len(chunk))})', chunk)
        n += cur.rowcount
    con.commit()
    meta_set(con, 'changes_checked', today.isoformat())
    print(f'TMDB {start} 至 {today} 有改動：{len(ids):,} 部，其中 {n:,} 部之前掃過，會重掃。')
    return n


def scan(con, token, include_adult):
    session = make_session(token)
    limiter = RateLimiter(RATE_PER_SEC)
    mark_changed(con, session, limiter)

    items = download_export('movie')
    if include_adult:
        items += download_export('adult_movie')
    done = {row[0] for row in con.execute('SELECT id FROM movies WHERE stale=0')}
    todo = sorted({i: p for i, p in items if i not in done}.items(), key=lambda x: -x[1])
    print(f'已掃：{len(done):,} 部；今次要掃：{len(todo):,} 部（熱門度由高到低）。')
    if not todo:
        return
    print(f'大約要 {len(todo) / RATE_PER_SEC / 3600:.1f} 小時。隨時可以 Ctrl+C 停，下次會由未掃嘅繼續。\n')

    stop = threading.Event()
    jobs = queue.Queue(maxsize=WORKERS * 4)
    results = queue.Queue()

    def worker():
        s = make_session(token)
        while not stop.is_set():
            try:
                mid = jobs.get(timeout=0.5)
            except queue.Empty:
                continue
            if mid is None:
                break
            status, j = api_get(s, limiter, f'/movie/{mid}/translations', stop=stop)
            if status == 200:
                results.put((mid, zh_titles(j.get('translations'))))
            elif status == 404:
                results.put((mid, {}))
            # 其他失敗：唔記錄，下次再掃

    threads = [threading.Thread(target=worker, daemon=True, name=f'scan_{i}') for i in range(WORKERS)]
    for t in threads:
        t.start()

    def feeder():
        for mid, _ in todo:
            while not stop.is_set():
                try:
                    jobs.put(mid, timeout=0.5)
                    break
                except queue.Full:
                    continue
            if stop.is_set():
                return
        for _ in threads:
            jobs.put(None)

    threading.Thread(target=feeder, daemon=True, name='feeder').start()

    scanned = found = pending = 0
    t0 = time.time()
    last_print = 0

    def drain():
        nonlocal scanned, found, pending
        while True:
            try:
                mid, titles = results.get_nowait()
            except queue.Empty:
                break
            con.execute('INSERT OR REPLACE INTO movies(id, tw, cn, hk, scanned_at, stale) VALUES(?,?,?,?,?,0)',
                        (mid, titles.get('TW'), titles.get('CN'), titles.get('HK'), time.time()))
            scanned += 1
            pending += 1
            if titles.get('HK') and (titles.get('TW') or titles.get('CN')):
                found += 1
        if pending >= COMMIT_EVERY:
            con.commit()
            pending = 0

    try:
        while any(t.is_alive() for t in threads):
            time.sleep(0.5)
            drain()
            if time.time() - last_print >= 10:
                last_print = time.time()
                rate = scanned / max(1, time.time() - t0)
                left = (len(todo) - scanned) / max(rate, 0.1) / 3600
                print(f'\r已掃 {scanned:,}/{len(todo):,}（有 HK + TW/CN 片名：{found:,}）'
                      f' 每秒 {rate:.1f} 部，剩約 {left:.1f} 小時   ', end='', flush=True)
    except KeyboardInterrupt:
        print('\n\n收到 Ctrl+C，等緊進行中嘅請求完成...')
        stop.set()
        for t in threads:
            t.join(timeout=30)
    drain()
    con.commit()
    print(f'\n今次掃咗 {scanned:,} 部，有 HK + TW/CN 片名：{found:,} 部。')


# ---------------------------------------------------------------- 產生譯名
def strip_outer_brackets(text):
    """片名本身已經由一對《》包住（例如「《X》」）就拎走，之後先加返《》，避免變成《《X》》。
    只拎走成個片名外面嗰一對：「《A》與《B》」、「X《Y》」唔郁。"""
    def outer_pair(t):
        # 第一個《要同最後一個》配對（「《A》與《B》」第一個《喺中間已經關咗）
        if len(t) < 2 or t[0] != '《' or t[-1] != '》':
            return False
        depth = 0
        for i, ch in enumerate(t):
            if ch == '《':
                depth += 1
            elif ch == '》':
                depth -= 1
                if depth == 0:
                    return i == len(t) - 1
        return False

    while outer_pair(text):
        text = text[1:-1].strip()
    return text


def build_rows(con):
    """由掃描記錄產生 [(《TW》或 None, 《CN》或 None, 《HK》)]，一部電影一行。
    轉換後同 HK 一樣嘅格留空；CN 同 TW 一樣都留空；兩格都空就唔要。"""
    from others import ai_s2t
    ai_s2t.refine = lambda pre, txt, *a, **k: txt   # 唔用 AI（《》作品名 AI 本身都唔准改）
    from others.utils import normalize_to_hk, add_spaces_between_en_zh_num
    logging.getLogger().setLevel(logging.ERROR)     # normalize_text 每次轉換都會 log

    def tidy(text, convert):
        text = text.strip()
        if convert:
            text = normalize_to_hk(text)
        text = add_spaces_between_en_zh_num(text, is_long_text=False)
        return strip_outer_brackets(re.sub(r'\s+', ' ', text).strip())

    out, seen = [], set()
    rows = con.execute('SELECT tw, cn, hk FROM movies WHERE hk IS NOT NULL AND (tw IS NOT NULL OR cn IS NOT NULL)'
                       ' ORDER BY id').fetchall()
    for tw, cn, hk in rows:
        hk_t = tidy(hk, convert=False)
        if not CJK_RE.search(hk_t):
            continue
        keys = []
        for src in (tw, cn):
            key = tidy(src, convert=True) if src else ''
            ok = key and CJK_RE.search(key) and key != hk_t and key not in keys
            keys.append(key if ok else None)
        if not any(keys):
            continue
        row = (f'《{keys[0]}》' if keys[0] else None, f'《{keys[1]}》' if keys[1] else None, f'《{hk_t}》')
        if row not in seen:
            seen.add(row)
            out.append(row)
    print(f'掃描記錄：{len(rows):,} 部有 HK + TW/CN 片名 → {len(out):,} 行譯名。')
    return out


# ---------------------------------------------------------------- 寫入 Excel
HEADERS = ('TW Name', 'CN Name', 'HK Name')


def excel_is_open(path):
    d, name = os.path.split(path)
    return os.path.exists(os.path.join(d, '~$' + name))


def _cell_str(v):
    if v is None:
        return ''
    return str(v).strip()


def _header_cols(ws):
    return {_cell_str(ws.cell(1, c).value): c for c in range(1, ws.max_column + 1) if ws.cell(1, c).value is not None}


def ensure_columns(ws):
    """確保頁面有 TW Name | CN Name | HK Name；舊格式（冇 CN Name）喺 HK Name 前面插入 CN Name 欄。
    回傳 {欄名: 欄號}。"""
    from copy import copy
    from openpyxl.utils import get_column_letter
    cols = _header_cols(ws)
    if not cols:
        for i, h in enumerate(HEADERS, start=1):
            ws.cell(1, i, h)
        cols = _header_cols(ws)
    if 'TW Name' not in cols or 'HK Name' not in cols:
        raise RuntimeError(f'「{ws.title}」頁第一行搵唔到 TW Name / HK Name 欄。')
    if 'CN Name' not in cols:
        at = cols['HK Name']
        widths = {c: ws.column_dimensions[get_column_letter(c)].width for c in range(at, ws.max_column + 1)}
        ws.insert_cols(at)
        for c, w in widths.items():   # insert_cols 唔會移欄闊
            ws.column_dimensions[get_column_letter(c + 1)].width = w
        if widths.get(at):
            ws.column_dimensions[get_column_letter(at)].width = widths[at]
        ws.cell(1, at, 'CN Name')
        ws.cell(1, at).font = copy(ws.cell(1, at + 1).font)
        print(f'已喺「{ws.title}」頁 {get_column_letter(at)} 欄加入 CN Name。')
        cols = _header_cols(ws)
    return cols


def save_workbook_safely(wb, check_fn):
    """備份 → 暫存檔 → check_fn(暫存 workbook) 驗證 → 取代。成功回傳備份路徑，否則 None。"""
    import openpyxl
    if excel_is_open(XLSX_PATH):
        print('個檔案喺 Excel 開咗，唔寫入。關咗 Excel 再試。')
        return None
    os.makedirs(os.path.join('data', 'backup'), exist_ok=True)
    backup = os.path.join('data', 'backup', f'tw_hk_name.before_movie_scan_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx')
    shutil.copy2(XLSX_PATH, backup)
    tmp = XLSX_PATH + '.movie_scan.tmp.xlsx'
    wb.save(tmp)
    check = openpyxl.load_workbook(tmp, read_only=True)
    try:
        ok = set(check.sheetnames) == set(wb.sheetnames) and check_fn(check)
    finally:
        check.close()
    if not ok:
        os.remove(tmp)
        print('暫存檔驗證失敗，冇改 tw_hk_name.xlsx。')
        return None
    if excel_is_open(XLSX_PATH):
        os.remove(tmp)
        print('個檔案啱啱喺 Excel 開咗，唔寫入。關咗 Excel 再試。')
        return None
    os.replace(tmp, XLSX_PATH)
    return backup


def write_sheet(rows):
    import openpyxl
    while excel_is_open(XLSX_PATH):
        ans = input(f'\n{XLSX_PATH} 而家喺 Excel 開住。請儲存並關閉，然後撳 Enter 繼續（輸入 q 放棄寫入）：')
        if ans.strip().lower() == 'q':
            print('已放棄寫入。掃描記錄已保存，之後可以揀「只寫入」。')
            return

    wb = openpyxl.load_workbook(XLSX_PATH)
    if SHEET not in wb.sheetnames:
        wb.create_sheet(SHEET)
    ws = wb[SHEET]
    had_cn = 'CN Name' in _header_cols(ws)
    cols = ensure_columns(ws)
    c_tw, c_cn, c_hk = cols['TW Name'], cols['CN Name'], cols['HK Name']

    # 原有內容：一模一樣嘅重複行刪走（保留第一行）；記低已有嘅 (名, HK 名)
    existing_rows, mapped, dup_rows = set(), set(), []
    last = 1
    for r in range(2, ws.max_row + 1):
        tw, cn, hk = (_cell_str(ws.cell(r, c).value) for c in (c_tw, c_cn, c_hk))
        if not (tw or cn or hk):
            continue
        last = r
        if (tw, cn, hk) in existing_rows:
            dup_rows.append(r)
            continue
        existing_rows.add((tw, cn, hk))
        for k in (tw, cn):
            if k:
                mapped.add((k, hk))

    # 新行：已有同一個 (名, HK 名) 嘅格留空；成行都已有就唔加
    new_rows = []
    for tw, cn, hk in rows:
        tw = tw if tw and (tw, hk) not in mapped else None
        cn = cn if cn and (cn, hk) not in mapped else None
        if not (tw or cn):
            continue
        for k in (tw, cn):
            if k:
                mapped.add((k, hk))
        new_rows.append((tw, cn, hk))

    if not new_rows and not dup_rows and had_cn:
        print('Movie name 頁已經有齊所有譯名，亦冇重複行，唔使寫入。')
        return
    print(f'Movie name 頁原有 {len(existing_rows):,} 行；新加 {len(new_rows):,} 行；刪除原有重複行 {len(dup_rows):,} 行'
          + ('' if had_cn else '；會喺 B 欄加入 CN Name') + '。')
    if input('確定寫入 tw_hk_name.xlsx？(Y/n)：').strip().lower() == 'n':
        print('已取消寫入。')
        return

    for i, (tw, cn, hk) in enumerate(new_rows, start=last + 1):
        ws.cell(i, c_tw, tw)
        ws.cell(i, c_cn, cn)
        ws.cell(i, c_hk, hk)
    for r in reversed(dup_rows):   # 由底刪起，唔影響上面行號
        ws.delete_rows(r)

    def check(cwb):
        it = cwb[SHEET].iter_rows(values_only=True)
        hdr = [_cell_str(v) for v in next(it)]
        if any(h not in hdr for h in HEADERS):
            return False
        idx = [hdr.index(h) for h in HEADERS]
        got = {tuple(_cell_str(row[i]) if i < len(row) else '' for i in idx) for row in it}
        return all(tuple(v or '' for v in nr) in got for nr in new_rows)

    backup = save_workbook_safely(wb, check)
    if backup:
        print(f'已寫入 {XLSX_PATH}（備份：{backup}）。')


# ---------------------------------------------------------------- main
def main():
    print('=== TMDB 電影片名 → tw_hk_name.xlsx「Movie name」===')
    con = open_db()
    n_scanned = con.execute('SELECT COUNT(*) FROM movies').fetchone()[0]
    print(f'掃描記錄：{n_scanned:,} 部（{DB_PATH}）\n')
    print('1. 掃描（新電影 + 最近有改動）然後寫入 Excel')
    print('2. 只寫入 Excel（用已有掃描記錄）')
    choice = input('請選擇 (1/2，預設 1)：').strip() or '1'
    if choice == '1':
        adult = input('包括成人電影？(y/N)：').strip().lower() == 'y'
        scan(con, load_token(), adult)
    elif choice != '2':
        print('無效選擇。')
        return
    write_sheet(build_rows(con))
    con.close()


if __name__ == '__main__':
    main()

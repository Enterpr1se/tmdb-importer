"""
【2026-12-05】每張工作表用唔同嘅 TMDB 帳號。

configs.json（冇填 = 全部用現有 tmdb_username / tmdb_password / tmdb_api，行為同以前一樣）：
    "tmdb_accounts": {
        "viutv": {"username": "my_viu_account", "password": "...", "api": ""},
        "anime": {"username": "my_anime_account", "password": "...", "api": "eyJ..."}
    },
    "tmdb_sheet_accounts": {"Viu.com": "viutv", "每周更新": "anime"}

- 帳號代號 "default" = 現有 tmdb_username / tmdb_password / tmdb_api。
- 每個帳號用自己嘅瀏覽器設定檔（browser_profile_<用途>_acct_<代號>）同 port，登入狀態各自保留。
- 登入後核對用戶頁網址 /u/<用戶名>；登入失敗或者登入咗第二個帳號 → 成個程式安全停止（用家要求：被封就停）。
- 每個帳號每日嘅登入 / 開頁 / 提交 / 限流次數記錄喺 data/account_stats.json，方便比較邊種做法出事。
- 密碼只會喺 configs.json；log 只寫帳號代號同用戶名。
"""
import json
import logging
import os
import re
import threading
import time

DEFAULT = 'default'
STATS_FILE = os.path.join('data', 'account_stats.json')
STAT_KEYS = ('logins', 'login_failures', 'pages', 'submits', 'rate_limits', 'refusals')   # refusals = 撳咗儲存但 TMDB 唔肯存

_current = DEFAULT
_lock = threading.Lock()
_stats_lock = threading.Lock()


def _configs():
    from others.credentials import load_configs
    try:
        return load_configs() or {}
    except Exception:
        return {}


def configured_accounts(configs=None):
    """configs.json 入面嘅額外帳號 {代號: {...}}（唔包括 default）。"""
    accounts = (configs if configs is not None else _configs()).get('tmdb_accounts') or {}
    return {str(k): v for k, v in accounts.items() if isinstance(v, dict) and k != DEFAULT}


def all_aliases(configs=None):
    return [DEFAULT] + sorted(configured_accounts(configs))


def account_for_sheet(sheet, configs=None):
    """工作表用邊個帳號（冇指定 / 指定咗唔存在嘅代號 → default）。"""
    configs = configs if configs is not None else _configs()
    mapping = configs.get('tmdb_sheet_accounts') or {}
    alias = mapping.get(sheet) if sheet is not None else None
    if alias is None and sheet is not None:   # 唔分大細楷再搵一次
        alias = next((v for k, v in mapping.items() if str(k).strip().lower() == str(sheet).strip().lower()), None)
    if not alias or alias == DEFAULT:
        return DEFAULT
    if alias not in configured_accounts(configs):
        logging.warning(f"[帳號] 工作表 '{sheet}' 指定咗帳號 '{alias}'，但 configs.json 嘅 tmdb_accounts 冇呢個代號 → 用 default。")
        return DEFAULT
    return alias


def credentials(alias=None, configs=None):
    """(username, password)；缺少 → (None, None)。"""
    alias = alias or current()
    configs = configs if configs is not None else _configs()
    if alias == DEFAULT:
        return configs.get('tmdb_username') or None, configs.get('tmdb_password') or None
    acc = configured_accounts(configs).get(alias) or {}
    return acc.get('username') or None, acc.get('password') or None


def api_token(alias=None, configs=None):
    alias = alias or current()
    configs = configs if configs is not None else _configs()
    if alias == DEFAULT:
        return configs.get('tmdb_api') or ''
    return (configured_accounts(configs).get(alias) or {}).get('api') or ''


def username(alias=None):
    return credentials(alias)[0] or ''


def label(alias=None):
    alias = alias or current()
    user = username(alias)
    return f"{alias}（{user}）" if user else alias


def current():
    return _current


def set_current(alias):
    """轉帳號（轉工作表時叫）。帳號唔同就清走「已登入」快取。回傳 True = 有轉。"""
    global _current
    with _lock:
        alias = alias or DEFAULT
        if alias == _current:
            return False
        _current = alias
    try:
        from others import credentials as _cred
        _cred._tmdb_confirmed_login_status_session = False
    except Exception:
        pass
    return True


def _safe(alias):
    return re.sub(r'[^0-9A-Za-z_-]', '_', alias)


def profile_suffix(base_suffix, alias=None):
    """瀏覽器設定檔：default 用原本嘅（例如 _uploader），其他帳號 _uploader_acct_<代號>。"""
    alias = alias or current()
    return base_suffix if alias == DEFAULT else f"{base_suffix}_acct_{_safe(alias)}"


def port(base_port, alias=None):
    """每個帳號一個固定 port：default 用原本嘅；第 n 個帳號 = base + 1000 + 10 × n。"""
    alias = alias or current()
    if alias == DEFAULT:
        return base_port
    names = sorted(configured_accounts())
    n = names.index(alias) + 1 if alias in names else 1
    return base_port + 1000 + 10 * n


def logged_in_user(driver):
    """用戶頁網址 /u/<用戶名> 入面嘅用戶名；唔喺用戶頁 → None。"""
    m = re.search(r'/u/([^/?#]+)', driver.current_url or '')
    return m.group(1) if m else None


def user_matches(driver, expected):
    """登入咗嘅係咪預期帳號。預期係 email（用 email 登入）就核對唔到 → 當啱，但寫 warning。"""
    got = logged_in_user(driver)
    if got is None:
        return False
    if '@' in (expected or ''):
        logging.warning(f"[帳號] 用 email 登入，核對唔到用戶名（網址用戶名: {got}）。")
        return True
    from urllib.parse import unquote
    return unquote(got).strip().lower() == (expected or '').strip().lower()


def stop_program(message):
    """帳號問題（登入失敗 / 登入錯帳號 / 疑似被封）→ 成個程式安全停止。"""
    from others import utils
    msg = f"[帳號] {message} 程式安全停止。"
    logging.error(msg)
    print(f"\n{msg}\n")
    if not utils._PROGRAM_INTERRUPTED:
        utils._PROGRAM_INTERRUPTED = True
        try:
            utils._on_first_interrupt()
        except Exception:
            pass


def login_current(driver, alias=None, stop_on_failure=True):
    """用目前（或指定）帳號登入並核對用戶名。失敗 → 記錄 + （預設）成個程式安全停止。回傳 True = 已登入啱嘅帳號。"""
    from others.credentials import login
    alias = alias or current()
    user, password = credentials(alias)
    if not user or not password:
        if stop_on_failure:
            stop_program(f"帳號 {alias} 喺 configs.json 冇用戶名 / 密碼。")
        return False
    ok = login(driver, user, password)
    if ok and not user_matches(driver, user):
        record('login_failures', alias)
        if stop_on_failure:
            stop_program(f"帳號 {label(alias)} 登入後見到嘅係另一個帳號（{logged_in_user(driver)}），避免用錯帳號改資料。")
        return False
    if not ok:
        record('login_failures', alias)
        if stop_on_failure:
            stop_program(f"帳號 {label(alias)} 登入失敗（可能被封、密碼錯或者 TMDB 有問題），詳情見上面 log。")
        return False
    record('logins', alias)
    logging.info(f"[帳號] 已用 {label(alias)} 登入 TMDB。")
    return True


def record(key, alias=None, n=1):
    """每日統計：data/account_stats.json → {日期: {帳號: {logins, login_failures, pages, submits, rate_limits}}}。"""
    alias = alias or current()
    day = time.strftime('%Y-%m-%d')
    with _stats_lock:
        try:
            try:
                with open(STATS_FILE, encoding='utf-8') as f:
                    data = json.load(f)
            except (FileNotFoundError, ValueError):
                data = {}
            entry = data.setdefault(day, {}).setdefault(alias, {k: 0 for k in STAT_KEYS})
            entry[key] = entry.get(key, 0) + n
            os.makedirs(os.path.dirname(STATS_FILE), exist_ok=True)
            tmp = STATS_FILE + '.tmp'
            with open(tmp, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
            os.replace(tmp, STATS_FILE)
        except Exception as e:
            logging.debug(f"[帳號] 寫入統計失敗: {e}")

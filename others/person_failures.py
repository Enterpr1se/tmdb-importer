# 【2026-11-23】演員頁面失敗次數記錄（data/person_failures.json）。
# 有啲演員嘅 TMDB zh-HK 編輯頁有 bug（例如撳唔到「新增翻譯」），每次都會失敗，
# 令成套片 Done=0、每次重啟都重做。呢度按演員 ID 記低失敗咗幾多次（每次上傳算一次），
# 夠 MAX_FAILURES 次之後就跳過嗰個演員；之後成功一次就清除記錄。
# 用家想再試嗰個演員：喺 data/person_failures.json 刪除佢嗰行（或者成個檔案）。
import json
import logging
import os
import re
import threading
import time

FAILURES_FILE = os.path.join('data', 'person_failures.json')
MAX_FAILURES = 3
_lock = threading.Lock()


def _person_key(url):
    m = re.search(r'/person/(\d+)', str(url or ''))
    return m.group(1) if m else None


def _load():
    try:
        with open(FAILURES_FILE, encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _save(data):
    os.makedirs(os.path.dirname(FAILURES_FILE), exist_ok=True)
    tmp = FAILURES_FILE + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, FAILURES_FILE)


def failure_count(url):
    key = _person_key(url)
    if not key:
        return 0
    with _lock:
        entry = _load().get(key) or {}
    try:
        return int(entry.get('count', 0))
    except (TypeError, ValueError):
        return 0


def should_skip(url):
    """失敗次數已達上限 → True（今次唔再處理呢個演員）。"""
    return failure_count(url) >= MAX_FAILURES


def record_failure(url, name='', reason=''):
    """記錄一次失敗，回傳新嘅次數。"""
    key = _person_key(url)
    if not key:
        return 0
    try:
        with _lock:
            data = _load()
            entry = data.get(key) or {}
            count = int(entry.get('count', 0) or 0) + 1
            data[key] = {'count': count, 'name': str(name or entry.get('name') or ''),
                         'reason': str(reason or ''), 'last_failed': time.strftime('%Y-%m-%d %H:%M:%S'),
                         'url': f"https://www.themoviedb.org/person/{key}"}
            _save(data)
        return count
    except Exception as e:
        logging.warning(f"記錄演員失敗次數時出錯: {e}")
        return 0


def clear(url):
    """成功處理 → 清除記錄。"""
    key = _person_key(url)
    if not key:
        return
    try:
        with _lock:
            data = _load()
            if data.pop(key, None) is not None:
                _save(data)
    except Exception as e:
        logging.warning(f"清除演員失敗記錄時出錯: {e}")

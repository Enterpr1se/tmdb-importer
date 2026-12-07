"""
【2026-12-04】唔用 TMDB API 嘅提取器：登入咗嘅瀏覽器讀 TMDB 編輯頁。

- 讀 zh-TW、zh-CN、zh-HK 三種語言嘅劇集 / 季 / 分集（或電影）名同簡介（見 tmdb_extractor.read_tmdb_edit_data）。
- 唔處理演員（People）；演員網址（/person/）當提取失敗，唔會標成完成。
- 唔做維基譯名搜尋（要 API 先知原始語言），亦冇英文名後備。
- 候選值決策同 API 版共用（tmdb_extractor_api 嘅 decide_* 函數），輸出同一格式嘅 details xlsx。
- main() 參數同回傳值同 tmdb_extractor_api.main 一樣，tmdb_importer 可以直接替換使用。
"""
import logging
import os
import time

from others import utils
from others.excel_handler import (
    check_create_excel, save_season_info_to_excel, save_episode_info_to_excel,
    save_skipped_identical_to_bulk_excel, check_and_release_excel_control,
)
from extractors.tmdb_extractor import read_tmdb_edit_data, TmdbEditPageError
from importers.tmdb_uploader import edit_snapshot_path
from extractors.tmdb_extractor_api import (
    convert_runtime_to_minutes, decide_and_save_series, decide_season_row,
    decide_episode_row, decide_and_save_movie,
)

_LANG_KEYS = {'zh-HK': 'zh_hk', 'zh-TW': 'zh_tw', 'zh-CN': 'zh_cn'}


def _item_dict(values_by_lang, original_name='', runtime=None):
    """將編輯頁讀到嘅 {lang: {name, overview}} 轉成 get_api_data_for_item 嘅格式。"""
    data = {'en_title': '', 'en_desc': '', 'original_title_or_name': original_name or '',
            'zh_hk_runtime': runtime, 'zh_tw_runtime': runtime, 'zh_cn_runtime': runtime}
    for lang, key in _LANG_KEYS.items():
        v = values_by_lang.get(lang) or {}
        data[f'{key}_title'] = (v.get('name') or '').strip()
        data[f'{key}_desc'] = (v.get('overview') or '').strip()
    return data


def _runtime(values_by_lang):
    """zh-HK 優先，冇就用 zh-TW / zh-CN 嘅片長（分鐘）。"""
    for lang in ('zh-HK', 'zh-TW', 'zh-CN'):
        minutes = convert_runtime_to_minutes(str((values_by_lang.get(lang) or {}).get('runtime') or '').strip())
        if minutes:
            return minutes
    return None


def _snapshot_from_edit_data(data):
    """編輯頁讀到嘅 zh-HK 現有內容 → uploader 預檢用嘅快照（格式見 tmdb_uploader._snapshot_item）。"""
    def pick(v):
        v = v or {}
        return {'name': v.get('name', ''), 'overview': v.get('overview', ''),
                'runtime': convert_runtime_to_minutes(str(v.get('runtime') or '').strip())}
    hk = data['languages'].get('zh-HK')
    snapshot = {'tmdb_id': data['tmdb_id'], 'media_type': data['media_type'],
                ('series' if data['media_type'] == 'tv' else 'movie'): pick(hk),
                'seasons': {}, 'episodes': {}}
    for snum, season in data['seasons'].items():
        snapshot['seasons'][str(snum)] = pick(season['languages'].get('zh-HK'))
        snapshot['episodes'][str(snum)] = {
            str(n): {**pick(e), 'air_date': None}   # 播出日期唔記（日期格式跟網頁語系，唔可靠；TMDB 網址行冇播出日期要上傳）
            for n, e in (season['episodes'].get('zh-HK') or {}).items()}
    return snapshot


def write_edit_snapshot(data, file_path):
    import json
    path = edit_snapshot_path(file_path)
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(_snapshot_from_edit_data(data), f, ensure_ascii=False)
    logging.info(f"[TMDB 編輯頁] 已記低 TMDB 現有 zh-HK 快照（上傳前預檢用）: {path}")


def save_zh_hk_snapshot(driver, tmdb_url, file_path):
    """影片網站行（viu、Netflix…）喺唔用 API 模式：只讀 zh-HK 編輯頁，記低現有內容畀 uploader 預檢。
    失敗唔影響提取（uploader 會當 TMDB 冇 zh-HK，照 Excel 寫）。"""
    if not tmdb_url or not any(t in tmdb_url for t in ('/tv/', '/movie/')):
        return False
    try:
        data = read_tmdb_edit_data(driver, tmdb_url, languages=('zh-HK',), recover=True)
        write_edit_snapshot(data, file_path)
        return True
    except TmdbEditPageError as e:
        logging.warning(f"[TMDB 編輯頁] 讀取現有 zh-HK 失敗，上傳時會當 TMDB 冇 zh-HK: {e}")
        return False


def _process_tv(data, file_path):
    tmdb_id = data['tmdb_id']
    context_main = f"TV Show {tmdb_id}"
    langs = data['languages']
    show = _item_dict(langs, original_name=(langs.get('zh-TW') or {}).get('original_name', ''))
    _, _, title_should_write, desc_should_write = decide_and_save_series(show, '', context_main, file_path)

    seasons_to_write, episodes_to_write = [], []
    for snum in sorted(data['seasons']):
        season = data['seasons'][snum]
        row = decide_season_row(_item_dict(season['languages']), snum, f"{context_main} Season {snum}")
        if row:
            seasons_to_write.append(row)
        eps_by_lang = season['episodes']
        ep_numbers = sorted({n for eps in eps_by_lang.values() for n in eps})
        for enum in ep_numbers:
            values = {lang: eps.get(enum) for lang, eps in eps_by_lang.items()}
            ep = _item_dict(values, runtime=_runtime(values))
            row = decide_episode_row(ep, snum, enum, f"{context_main} S{snum}E{enum}")
            if row:
                episodes_to_write.append(row)
    if seasons_to_write:
        save_season_info_to_excel(seasons_to_write, file_name=file_path)
    if episodes_to_write:
        save_episode_info_to_excel(episodes_to_write, file_name=file_path)
    logging.info(f"{context_main}: 需寫入季數 {len(seasons_to_write)}，需寫入集數 {len(episodes_to_write)}")
    return not (title_should_write or desc_should_write or seasons_to_write or episodes_to_write)


def _process_movie(data, file_path):
    context_main = f"Movie {data['tmdb_id']}"
    langs = data['languages']
    movie = _item_dict(langs, original_name=(langs.get('zh-TW') or {}).get('original_name', ''),
                       runtime=_runtime(langs))
    _, _, _, title_should_write, desc_should_write, runtime_should_write = decide_and_save_movie(movie, '', context_main, file_path)
    return not (title_should_write or desc_should_write or runtime_should_write)


def main(url, api_key=None, driver=None, overwrite_titles_str="ask", overwrite_descriptions_str="ask",
         bulk_mode=False, row_index=None, file_path='data/video_detail.xlsx'):
    """回傳 (全部唔使寫入, 冇中文內容跳過)，同 tmdb_extractor_api.main 一樣；提取失敗回傳 None。
    api_key / overwrite_* 只為同 API 版參數一致（覆蓋選項由 utils 嘅全域 / 每行設定處理）。"""
    utils.reload_dictionaries_and_converters()
    if '/person/' in url:
        logging.error(f"唔用 API 模式唔處理演員，跳過: {url}")
        return None
    if driver is None:
        logging.error(f"唔用 API 模式需要已登入 TMDB 嘅瀏覽器，但冇提供: {url}")
        return None

    t0 = time.time()
    try:
        data = read_tmdb_edit_data(driver, url, recover=True)
    except TmdbEditPageError as e:
        logging.error(f"讀取 TMDB 編輯頁失敗: {e}")
        return None
    logging.info(f"[TMDB 編輯頁] 讀完 {url}，用咗 {time.time() - t0:.0f} 秒")

    check_create_excel(file_path)
    if data['media_type'] == 'tv':
        identical = _process_tv(data, file_path)
    else:
        identical = _process_movie(data, file_path)
    logging.info(f"TMDB Extractor (編輯頁) 最終判斷 for {url}: 全部唔使寫入 = {identical}")

    if identical:
        if bulk_mode and row_index is not None and row_index >= 0:
            save_skipped_identical_to_bulk_excel(row_index=row_index, video_url=url, tmdb_url=url,
                                                 file_name='data/bulk_videos.xlsx')
        for attempt in range(50):
            try:
                if os.path.exists(file_path):
                    check_and_release_excel_control(file_path)
                    os.remove(file_path)
                    logging.info(f"TMDB Extractor (編輯頁): 因無任何內容更新，已刪除空的快取檔案: {file_path}")
                break
            except OSError as e:
                if attempt == 49:
                    logging.error(f"TMDB Extractor (編輯頁): 無法刪除空的快取檔案 {file_path}: {e}")
                time.sleep(1)
    else:
        write_edit_snapshot(data, file_path)
        check_and_release_excel_control(file_path)   # 只喺保留檔案時做（佢用 'ab' 開檔，刪咗之後再叫會開返個空檔）
    # 第二個值（冇中文內容跳過）固定 False：唔使寫 = 同 TMDB 現有 zh-HK 一樣，Single 模式會照咁顯示
    return identical, False

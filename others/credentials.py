import os
import json
import time  # 確保已導入 time 模組
import logging
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import NoSuchElementException, TimeoutException

_tmdb_confirmed_login_status_session = False

def load_configs():
    config_path = os.path.join(os.path.dirname(__file__), '../configs.json')
    if os.path.exists(config_path):
        # 【2026-12-05】指明 UTF-8（容許 BOM）：Windows 預設 cp950 讀唔到中文（例如 tmdb_sheet_accounts 嘅工作表名）
        with open(config_path, 'r', encoding='utf-8-sig') as config_file:
            return json.load(config_file)
    return {}

def save_configs(configs):
    config_path = os.path.join(os.path.dirname(__file__), '../configs.json')
    with open(config_path, 'w', encoding='utf-8') as config_file:
        json.dump(configs, config_file, indent=4, ensure_ascii=False)

def get_tmdb_credentials(configs):
    # 【2026-12-05】目前工作表用緊其他帳號（configs.json tmdb_accounts）→ 用嗰個帳號，唔會問
    from others import tmdb_accounts
    if tmdb_accounts.current() != tmdb_accounts.DEFAULT:
        return tmdb_accounts.credentials(configs=configs)
    if 'tmdb_username' not in configs or 'tmdb_password' not in configs:
        tmdb_username = input("請輸入 TMDB 的 username: ")
        tmdb_password = input("請輸入 TMDB 的 password: ")
        save_config = input("是否希望儲存這些資料留待下次使用? (y/n): ")
        if save_config.lower() == 'y':
            configs['tmdb_username'] = tmdb_username
            configs['tmdb_password'] = tmdb_password
            save_configs(configs)
    else:
        tmdb_username = configs['tmdb_username']
        tmdb_password = configs['tmdb_password']
    return tmdb_username, tmdb_password

def get_disneyplus_credentials(configs):
    if 'disneyplus_email' not in configs or 'disneyplus_password' not in configs:
        disneyplus_email = input("請輸入 Disney+ 的 email: ")
        disneyplus_password = input("請輸入 Disney+ 的 password: ")
        save_config = input("是否希望儲存這些資料留待下次使用? (y/n): ")
        if save_config.lower() == 'y':
            configs['disneyplus_email'] = disneyplus_email
            configs['disneyplus_password'] = disneyplus_password
            save_configs(configs)
    else:
        disneyplus_email = configs['disneyplus_email']
        disneyplus_password = configs['disneyplus_password']
    return disneyplus_email, disneyplus_password

def is_tmdb_logged_in(driver):
    """
    檢查 TMDB 是否已登入。
    如果已透過快取確認登入，則直接返回 True。
    否則，訪問登入頁面並檢查是否重定向到用戶頁面。
    """
    global _tmdb_confirmed_login_status_session
    if _tmdb_confirmed_login_status_session:
        logging.info("已從快取確認登入狀態。")
        return True

    try:
        # 為了避免在已知登入狀態下依然載入 profile 頁，
        # 這裡的 get 操作是必要的，用以確認當前實際的登入狀態（如果快取未命中）
        # 但如果_tmdb_confirmed_login_status_session 為 True，則不會執行到這裡。
        logging.info("正在透過網頁檢查 TMDB 登入狀態...")
        driver.get("https://www.themoviedb.org/login") # 導航到登入頁
        # 在實際應用中，根據頁面載入速度和元素出現時機，可能需要更長的 time.sleep 或 WebDriverWait
        time.sleep(2) # 等待頁面可能的重定向
        
        current_url = driver.current_url
        if '/u/' in current_url:  # 如果 URL 包含 /u/，表示已登入並跳轉到使用者頁面
            logging.info("已檢測到登入狀態 (透過網頁驗證)。")
            _tmdb_confirmed_login_status_session = True # 更新快取
            return True
        else:
            # 檢查是否仍在登入頁面或發生其他情況
            # 例如，可以檢查頁面上是否有登入表單元素來進一步確認
            logging.info("未檢測到登入狀態 (當前 URL: %s)，需要登入。", current_url)
            return False
    except Exception as e:
        logging.error(f"檢查登入狀態時發生錯誤: {e}")
        return False

def login(driver, username, password):
    """
    登入到 TMDB。
    如果登入成功，會更新快取的登入狀態。
    """
    global _tmdb_confirmed_login_status_session
    logging.info("嘗試登入 TMDB。")
    login_url = "https://www.themoviedb.org/login" # 修正變數名稱
    try:
        driver.get(login_url) # 使用修正後的變數
        logging.info("導航到登入頁面。")
        time.sleep(2) # 等待頁面載入
        if '/u/' in driver.current_url:   # 已登入會跳去用戶頁
            # 【2026-12-05】核對係咪預期帳號（同一個瀏覽器設定檔可能登入咗另一個帳號）
            from others import tmdb_accounts
            if not tmdb_accounts.user_matches(driver, username):
                _tmdb_confirmed_login_status_session = False
                logging.error(f"TMDB 已經登入，但係另一個帳號（{tmdb_accounts.logged_in_user(driver)}），唔係 {username}。")
                return False
            _tmdb_confirmed_login_status_session = True
            logging.info("TMDB 已經登入。")
            return True

        # 接受 cookies (如果存在)
        try:
            accept_button = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.ID, "onetrust-accept-btn-handler"))
            )
            accept_button.click()
            time.sleep(1)
            logging.info("接受 Cookie。")
        except Exception:
            logging.info("無需接受 Cookie 或 Cookie 按鈕未找到/已接受。")
        
        # 【2026-11-17】填寫登入信息：頁面可能有隱藏咗嘅同名欄位（曾出現 element not interactable），
        # 揀睇得見嗰個；輸入前捲到欄位、click 一下，最多等 15 秒。
        username_field = _visible_field(driver, "username")
        password_field = _visible_field(driver, "password")
        _type_into(driver, username_field, username)
        _type_into(driver, password_field, password)
        logging.info("已填寫用戶名和密碼。")
        password_field.send_keys(Keys.RETURN) # 提交表單
        logging.info("提交登入信息。")

        # 等待登入完成後的跳轉（網址有 /u/ = 已登入），最多 15 秒
        try:
            WebDriverWait(driver, 15).until(lambda d: '/u/' in d.current_url)
        except Exception:
            pass
        # 【2026-11-17】直接睇網址確認，唔用快取（快取可能係其他瀏覽器設定）
        if '/u/' in driver.current_url:
            _tmdb_confirmed_login_status_session = True
            logging.info("成功登入到 TMDB。")
            return True
        _tmdb_confirmed_login_status_session = False
        logging.error(f"TMDB 登入失敗：提交後未見已登入（當前網址: {driver.current_url}）。請檢查 configs.json 帳號密碼或登入頁。")
        return False

    except Exception as e:
        logging.error(f"TMDB 登入失敗（登入過程中出錯）: {str(e).splitlines()[0] if str(e) else type(e).__name__}")
        _tmdb_confirmed_login_status_session = False # 登入異常，狀態視為未登入
        try:
            if "Wait and try again" in driver.page_source: # 檢查特定錯誤訊息
                logging.warning("TMDB 登入頁面提示 'Wait and try again'。")
        except Exception:
            pass
        return False


def _visible_field(driver, name, timeout=15):
    """回傳第一個睇得見、可輸入嘅 name=<name> 欄位；超時 raise TimeoutException。"""
    def _find(d):
        for el in d.find_elements(By.NAME, name):
            try:
                if el.is_displayed() and el.is_enabled():
                    return el
            except Exception:
                continue
        return False
    return WebDriverWait(driver, timeout).until(_find)


def _type_into(driver, el, text):
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
    try:
        el.click()
    except Exception:
        pass
    el.clear()
    el.send_keys(text)

def login_failsafe(driver, current_url, username, password):
    try:
        logging.info(f"進入 login failsafe 模式的 URL: {current_url}")
        if "Wait and try again" in driver.page_source:
            logging.warning("檢測到 'Wait and try again' 訊息，等待 1 分鐘後重試...")
            time.sleep(60)
            logging.info("重新加載頁面...")
            driver.get(current_url)
            login(driver, username, password)
        else:
            logging.error("未知錯誤，請檢查。")
    except Exception as e:
        logging.error(f"login failsafe 過程中發生錯誤: {e}")

# ─── Netflix ──────────────────────────────────────────────────────────────────

_netflix_confirmed_login_status_session = False

def get_netflix_credentials(configs):
    if 'netflix_username' not in configs or 'netflix_password' not in configs:
        netflix_username = input("請輸入 Netflix 的 email 或手機號碼: ")
        netflix_password = input("請輸入 Netflix 的 password (如使用 OTP 登入可留空): ")
        save_config = input("是否希望儲存這些資料留待下次使用? (y/n): ")
        if save_config.lower() == 'y':
            configs['netflix_username'] = netflix_username
            configs['netflix_password'] = netflix_password
            save_configs(configs)
    else:
        netflix_username = configs['netflix_username']
        netflix_password = configs['netflix_password']
    return netflix_username, netflix_password

def _select_first_netflix_profile(driver):
    """若當前頁面出現帳戶選擇畫面，點選第一個可用帳戶。"""
    try:
        profile_container = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, 'div.list-profiles'))
        )
        profile_links = profile_container.find_elements(By.CSS_SELECTOR, 'a.profile-link[href]')
        if profile_links:
            profile_links[0].click()
            logging.info("已選擇第一個可用的 Netflix 帳戶。")
            time.sleep(3)
            return True
    except (TimeoutException, NoSuchElementException):
        pass
    except Exception as e:
        logging.info("帳戶選擇略過: %s", e)
    return False

def is_netflix_logged_in(driver):
    global _netflix_confirmed_login_status_session
    if _netflix_confirmed_login_status_session:
        logging.info("已從快取確認 Netflix 登入狀態。")
        return True
    try:
        logging.info("正在透過網頁檢查 Netflix 登入狀態...")
        driver.get("https://www.netflix.com/browse")
        time.sleep(3)
        # 帳戶選擇畫面可能阻擋瀏覽器停留在 /browse，先行處理
        _select_first_netflix_profile(driver)
        time.sleep(2)
        current_url = driver.current_url
        if 'netflix.com/browse' in current_url:
            logging.info("Netflix 已登入。")
            _netflix_confirmed_login_status_session = True
            return True
        logging.info("Netflix 未登入，當前 URL: %s", current_url)
        return False
    except Exception as e:
        logging.error(f"檢查 Netflix 登入狀態時發生錯誤: {e}")
        return False

def login_netflix(driver, username, password):
    global _netflix_confirmed_login_status_session
    logging.info("嘗試登入 Netflix。")
    try:
        driver.get("https://www.netflix.com/login")
        wait = WebDriverWait(driver, 20)

        # 填寫帳號 (email 或手機號碼)
        username_field = wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, 'input[name="userLoginId"]')
        ))
        username_field.clear()
        username_field.send_keys(username)
        logging.info("已填寫 Netflix 帳號。")

        # 點擊 Continue 按鈕
        continue_button = wait.until(EC.element_to_be_clickable(
            (By.CSS_SELECTOR, 'button[data-uia="continue-button"]')
        ))
        continue_button.click()
        logging.info("已點擊 Continue，等待下一步...")
        time.sleep(3)

        # 若出現密碼欄位則填寫密碼
        password_fields = driver.find_elements(By.CSS_SELECTOR, 'input[type="password"]')
        if password_fields and password:
            password_fields[0].send_keys(password)
            logging.info("已填寫 Netflix 密碼。")
            sign_in_buttons = driver.find_elements(By.CSS_SELECTOR,
                'button[data-uia="sign-in-button"], button[type="submit"]')
            if sign_in_buttons:
                sign_in_buttons[0].click()
                logging.info("已點擊登入按鈕。")
                time.sleep(3)

        # 檢查是否出現 OTP 驗證碼頁面
        try:
            otp_title_elements = driver.find_elements(By.CSS_SELECTOR, '[data-uia="title"]')
            is_otp_page = any(
                "code" in el.text.lower() or "驗證" in el.text or "verify" in el.text.lower()
                for el in otp_title_elements if el.text
            )
            if is_otp_page:
                logging.info("Netflix 要求輸入驗證碼。")
                print("\nNetflix 已發送 4 位驗證碼到您的 email，請查收。")
                otp_code = input("請輸入 4 位驗證碼: ").strip()

                # 優先嘗試 4 個獨立的單字元輸入框
                digit_inputs = driver.find_elements(By.CSS_SELECTOR, 'input[maxlength="1"]')
                if len(digit_inputs) >= 4:
                    for i, digit in enumerate(otp_code[:4]):
                        digit_inputs[i].clear()
                        digit_inputs[i].send_keys(digit)
                        time.sleep(0.3)
                    logging.info("已分別輸入 4 位驗證碼。")
                else:
                    # 嘗試單一輸入框
                    single_inputs = driver.find_elements(By.CSS_SELECTOR,
                        'input[name="passcode"], input[data-uia*="code"], input[type="tel"]')
                    if not single_inputs:
                        single_inputs = driver.find_elements(By.CSS_SELECTOR, 'input[type="text"]')
                    if single_inputs:
                        single_inputs[0].clear()
                        single_inputs[0].send_keys(otp_code)
                        single_inputs[0].send_keys(Keys.RETURN)
                        logging.info("已輸入驗證碼（單一欄位）。")
                    else:
                        logging.error("找不到驗證碼輸入欄位。")
                        return
                time.sleep(5)
        except Exception as e:
            logging.info("OTP 頁面檢查略過: %s", e)

        # 若出現帳戶選擇頁面，點選第一個有連結的帳戶
        time.sleep(2)
        if not _select_first_netflix_profile(driver):
            logging.info("未出現帳戶選擇頁面，繼續。")

        # 確認登入結果
        current_url = driver.current_url
        if 'netflix.com' in current_url and 'login' not in current_url:
            logging.info("Netflix 登入成功，當前 URL: %s", current_url)
            _netflix_confirmed_login_status_session = True
        else:
            logging.warning("Netflix 登入後頁面狀態未知，當前 URL: %s", current_url)
            _netflix_confirmed_login_status_session = True

    except Exception as e:
        logging.error(f"Netflix 登入過程中出錯: {e}")
        _netflix_confirmed_login_status_session = False

def ensure_netflix_logged_in(driver):
    """確保 Netflix 已登入，否則自動執行登入流程。"""
    if is_netflix_logged_in(driver):
        return
    configs = load_configs()
    username, password = get_netflix_credentials(configs)
    login_netflix(driver, username, password)

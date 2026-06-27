"""
Agile PLM BOM 自動下載模組
使用 Selenium 自動登入 Agile、搜尋料號、匯出 BOM Excel

用法：
    from agile_downloader import AgileDownloader
    dl = AgileDownloader(username, password, download_dir)
    filepath = dl.download_bom('1E1-S00019600G')
    dl.close()
"""

import os, time, glob, json, base64, logging
from pathlib import Path
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException, WebDriverException
)

try:
    from webdriver_manager.chrome import ChromeDriverManager
except ImportError:
    ChromeDriverManager = None

logger = logging.getLogger(__name__)

# Agile PLM URL (範例網址，真實網址保存在本地的 config.json 中而不被 Git 追蹤)
AGILE_LOGIN_URL = "https://your-company-agile-url:port/Agile/default/login-cms.jsp"

# 等待超時（秒）
PAGE_LOAD_TIMEOUT = 30
DOWNLOAD_TIMEOUT = 60


class AgileDownloadError(Exception):
    """Agile 下載相關錯誤"""
    pass


class AgileDownloader:
    """Agile PLM BOM 自動下載器"""

    def __init__(self, username: str, password: str, download_dir: str,
                 agile_url: str = None, headless: bool = True):
        self.username = username
        self.password = password
        self.download_dir = str(Path(download_dir).resolve())
        self.agile_url = agile_url or AGILE_LOGIN_URL
        self.driver = None
        self._logged_in = False

        # 記錄下載前已存在的 agile 檔案
        self._existing_files = set(
            glob.glob(os.path.join(self.download_dir, "agile_*.xls"))
        )

        self._init_driver(headless)

    def _init_driver(self, headless: bool):
        """初始化 Chrome WebDriver"""
        options = ChromeOptions()

        if headless:
            options.add_argument("--headless=new")

        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--disable-gpu")
        options.add_argument("--window-size=1920,1080")
        options.add_argument("--ignore-certificate-errors")
        options.add_argument("--ignore-ssl-errors")
        options.add_argument("--disable-popup-blocking")

        # 設定下載目錄
        prefs = {
            "download.default_directory": self.download_dir,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        }
        options.add_experimental_option("prefs", prefs)
        options.add_experimental_option("excludeSwitches", ["enable-automation"])
        options.add_experimental_option("useAutomationExtension", False)

        try:
            if ChromeDriverManager:
                service = ChromeService(ChromeDriverManager().install())
                self.driver = webdriver.Chrome(service=service, options=options)
            else:
                self.driver = webdriver.Chrome(options=options)
        except WebDriverException as e:
            raise AgileDownloadError(
                f"無法啟動 Chrome WebDriver：{e}\n"
                "請確認已安裝 Google Chrome 瀏覽器"
            )

        self.driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT)
        if headless:
            self.driver.execute_cdp_cmd("Page.setDownloadBehavior", {
                "behavior": "allow",
                "downloadPath": self.download_dir
            })

    def _login(self):
        """登入 Agile PLM"""
        if self._logged_in:
            return

        logger.info("正在登入 Agile PLM...")
        self.driver.get(self.agile_url)

        wait = WebDriverWait(self.driver, PAGE_LOAD_TIMEOUT)

        # 等待登入表單
        username_field = wait.until(
            EC.presence_of_element_located((By.ID, "j_username"))
        )
        password_field = self.driver.find_element(By.ID, "j_password")
        login_btn = self.driver.find_element(By.ID, "login")

        username_field.clear()
        username_field.send_keys(self.username)
        password_field.clear()
        password_field.send_keys(self.password)

        # 記住登入視窗
        login_window = self.driver.current_window_handle

        login_btn.click()
        time.sleep(5)

        # Agile 登入後用 window.open() 開新視窗到 PLMServlet
        # 新視窗才是實際操作視窗（含搜尋框）
        all_windows = self.driver.window_handles

        if len(all_windows) > 1:
            # 找到新開的 PLMServlet 主視窗
            new_window = None
            for w in all_windows:
                if w != login_window:
                    new_window = w
                    break

            if new_window:
                # 關閉舊的登入 Welcome 頁
                try:
                    self.driver.switch_to.window(login_window)
                    self.driver.close()
                except Exception:
                    pass
                # 切到主操作視窗
                self.driver.switch_to.window(new_window)
                logger.info("已切換到 Agile 主視窗")
        else:
            # popup 被擋 → Agile 自動重導
            current_url = self.driver.current_url
            if "QUICKSEARCH" not in self.driver.page_source:
                logger.info("嘗試手動導航到主頁面...")
                self.driver.get(
                    "https://agileap.tul.com.tw:7002/Agile/PLMServlet"
                    "?module=LoginHandler&opcode=handlePopupBlocker"
                )
                time.sleep(5)

        # 確認登入成功
        try:
            WebDriverWait(self.driver, PAGE_LOAD_TIMEOUT).until(
                EC.presence_of_element_located((By.ID, "QUICKSEARCH_STRING"))
            )
            self._logged_in = True
            logger.info("登入成功")
        except TimeoutException:
            raise AgileDownloadError(
                "登入失敗：無法進入 Agile 主頁面，請檢查帳號密碼"
            )

    def _search_part(self, part_number: str):
        """搜尋料號並進入詳情頁面"""
        logger.info(f"搜尋料號：{part_number}")
        wait = WebDriverWait(self.driver, PAGE_LOAD_TIMEOUT)

        search_box = wait.until(
            EC.presence_of_element_located((By.ID, "QUICKSEARCH_STRING"))
        )
        search_box.clear()
        search_box.send_keys(part_number)
        search_box.send_keys(Keys.RETURN)
        time.sleep(3)

        # 檢查是否已進入詳情頁或停留在搜尋結果
        start_time = time.time()
        while time.time() - start_time < PAGE_LOAD_TIMEOUT:
            try:
                # 1. 檢查是否已在詳情頁 (尋找 Title Block 或 BOM tab)
                tabs = self.driver.find_elements(By.XPATH, "//a[contains(text(),'Title Block')] | //a[contains(text(),'BOM')]")
                if tabs and any(tab.is_displayed() for tab in tabs):
                    logger.info("進入料號詳情頁")
                    time.sleep(1)
                    return
            except Exception:
                pass

            try:
                # 2. 檢查是否在搜尋結果頁 (尋找料號連結並點擊)
                links = self.driver.find_elements(By.LINK_TEXT, part_number)
                if not links:
                    links = self.driver.find_elements(By.PARTIAL_LINK_TEXT, part_number)
                
                visible_links = [l for l in links if l.is_displayed()]
                if visible_links:
                    visible_links[0].click()
                    logger.info("已點擊料號連結")
                    time.sleep(3)
                    return
            except Exception:
                pass
                
            time.sleep(1)

        raise AgileDownloadError(f"搜尋逾時或找不到 {part_number}，請確認該料號是否存在")



    def _export_to_excel(self):
        """按照正確步驟匯出：Actions → Microsoft Excel → Export to Excel

        Agile 使用 YUI Menu，Actions 下有「Microsoft Excel」子選單，
        hover 後會展開子選單，再點擊「Export to Excel」直接觸發下載。
        """
        logger.info("開始匯出 BOM（Actions → Microsoft Excel → Export to Excel）...")
        wait = WebDriverWait(self.driver, PAGE_LOAD_TIMEOUT)
        actions = ActionChains(self.driver)

        # Step 1: 點擊 "Actions" 按鈕
        try:
            actions_btn = wait.until(
                EC.element_to_be_clickable(
                    (By.XPATH,
                     "//a[contains(@class,'button') and .//span[text()='Actions']] | "
                     "//a[contains(@class,'button') and contains(text(),'Actions')] | "
                     "//button[contains(text(),'Actions')]")
                )
            )
            actions_btn.click()
            time.sleep(2)
            logger.info("已點擊 Actions 按鈕")
        except TimeoutException:
            raise AgileDownloadError("找不到 Actions 按鈕")

        # Step 2: 將滑鼠游標移動到 "Microsoft Excel" 選項上（hover 展開子選單）
        try:
            # YUI Menu 中的 "Microsoft Excel" 選項
            ms_excel_item = wait.until(
                EC.visibility_of_element_located(
                    (By.XPATH,
                     "//a[contains(@class,'yuimenuitemlabel') and "
                     "contains(normalize-space(text()),'Microsoft Excel')] | "
                     "//li[contains(@class,'yuimenuitem')]//a["
                     "contains(normalize-space(text()),'Microsoft Excel')]")
                )
            )
            # Hover over 此選項以展開子選單
            actions.move_to_element(ms_excel_item).perform()
            time.sleep(2)
            logger.info("已將滑鼠移到 Microsoft Excel 選項")
        except TimeoutException:
            # 備用方案：嘗試找任何包含 Excel 的選項
            try:
                ms_excel_item = self.driver.find_element(
                    By.XPATH,
                    "//*[contains(text(),'Microsoft Excel') or "
                    "contains(text(),'Excel')]"
                )
                actions.move_to_element(ms_excel_item).perform()
                time.sleep(2)
                logger.info("已將滑鼠移到 Excel 選項（備用）")
            except NoSuchElementException:
                raise AgileDownloadError(
                    "Actions 選單中找不到 Microsoft Excel 選項"
                )

        # Step 3: 在子選單中點擊 "Export to Excel"
        try:
            export_to_excel = wait.until(
                EC.element_to_be_clickable(
                    (By.XPATH,
                     "//a[contains(@class,'yuimenuitemlabel') and "
                     "contains(normalize-space(text()),'Export to Excel')] | "
                     "//li[contains(@class,'yuimenuitem')]//a["
                     "contains(normalize-space(text()),'Export to Excel')]")
                )
            )
            export_to_excel.click()
            time.sleep(5)
            logger.info("已點擊 Export to Excel")
        except TimeoutException:
            # 備用：嘗試用 JavaScript 點擊
            try:
                export_link = self.driver.find_element(
                    By.XPATH,
                    "//*[contains(text(),'Export to Excel')]"
                )
                self.driver.execute_script("arguments[0].click();", export_link)
                time.sleep(5)
                logger.info("已點擊 Export to Excel（JavaScript）")
            except NoSuchElementException:
                # 除錯：列出所有可見的選單項目
                menu_items = self.driver.find_elements(
                    By.CSS_SELECTOR, "a.yuimenuitemlabel"
                )
                item_texts = [m.text for m in menu_items if m.is_displayed()]
                raise AgileDownloadError(
                    f"子選單中找不到 Export to Excel。可見選單項目: {item_texts}"
                )

    def _wait_for_download(self) -> str:
        """等待檔案下載完成

        Export to Excel 會直接觸發瀏覽器下載 agile_*.xls 檔案，
        不會開新視窗。只需輪詢下載目錄等待新檔案出現即可。
        """
        logger.info("等待檔案下載...")

        # 輪詢等待新的 agile_*.xls 出現
        start_time = time.time()
        while time.time() - start_time < DOWNLOAD_TIMEOUT:
            current_files = set(
                glob.glob(os.path.join(self.download_dir, "agile_*.xls"))
            )
            new_files = current_files - self._existing_files

            if new_files:
                crdownloads = glob.glob(
                    os.path.join(self.download_dir, "*.crdownload")
                )
                if not crdownloads:
                    filepath = max(new_files, key=os.path.getmtime)
                    logger.info(f"下載完成：{filepath}")
                    return filepath
            time.sleep(1)

        raise AgileDownloadError(
            f"下載逾時（{DOWNLOAD_TIMEOUT}秒），請檢查網路連線"
        )

    def download_bom(self, part_number: str) -> str:
        """主流程：從 Agile 下載 BOM Excel"""
        try:
            self._login()
            # 下載前重新掃描已存在的檔案，避免重複判定舊檔案
            self._existing_files = set(
                glob.glob(os.path.join(self.download_dir, "agile_*.xls"))
            )
            self._search_part(part_number)
            self._export_to_excel()
            filepath = self._wait_for_download()
            return filepath
        except AgileDownloadError:
            raise
        except Exception as e:
            raise AgileDownloadError(f"未預期的錯誤：{e}")

    def close(self):
        """關閉瀏覽器"""
        if self.driver:
            try:
                self.driver.quit()
            except Exception:
                pass
            self.driver = None


# ---- 設定檔工具 ----

def _config_path(base_dir: str) -> str:
    return os.path.join(base_dir, "config.json")


def save_config(base_dir: str, username: str, password: str, agile_url: str = None):
    """儲存 Agile 帳密與網址到 config.json"""
    config = {
        "agile_username": username,
        "agile_password": base64.b64encode(password.encode()).decode(),
        "agile_url": agile_url or AGILE_LOGIN_URL,
    }
    with open(_config_path(base_dir), "w", encoding="utf-8") as f:
        json.dump(config, f, ensure_ascii=False, indent=2)


def load_config(base_dir: str) -> dict:
    """讀取 config.json"""
    path = _config_path(base_dir)
    if not os.path.exists(path):
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            config = json.load(f)
            
        pwd_encoded = config.get("agile_password", "")
        pwd_decoded = base64.b64decode(pwd_encoded.encode()).decode() if pwd_encoded else ""
        
        return {
            "username": config.get("agile_username", ""),
            "password": pwd_decoded,
            "agile_url": config.get("agile_url", ""),
        }
    except Exception:
        return {}


# ---- CLI 測試 ----

if __name__ == "__main__":
    import sys
    logging.basicConfig(level=logging.INFO,
                        format="%(asctime)s [%(levelname)s] %(message)s")

    if len(sys.argv) < 2:
        print("Usage: python agile_downloader.py <part_no> [headless|visible]")
        sys.exit(1)

    part_no = sys.argv[1]
    headless = True if len(sys.argv) < 3 else sys.argv[2] != "visible"

    base = Path(__file__).parent
    cfg = load_config(str(base))

    if not cfg:
        username = input("Agile username: ")
        password = input("Agile password: ")
        save_config(str(base), username, password)
    else:
        username = cfg["username"]
        password = cfg["password"]
        print(f"Using saved account: {username}")

    dl = AgileDownloader(username, password, str(base), headless=headless)
    try:
        filepath = dl.download_bom(part_no)
        print(f"\nSUCCESS: {filepath}")
    except AgileDownloadError as e:
        print(f"\nFAILED: {e}")
    finally:
        dl.close()

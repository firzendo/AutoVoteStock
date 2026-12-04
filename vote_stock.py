#!/usr/bin/env python
# coding: utf-8

print("啟動中，請稍待...")
import os
import sys
import time
import datetime
import logging
from dotenv import load_dotenv

# 加入src目錄到Python path
script_dir = os.path.dirname(os.path.abspath(__file__))
src_path = os.path.join(script_dir, 'src')
if src_path not in sys.path:
    sys.path.insert(0, src_path)

from login_handler import LoginHandler
from vote_handler import VoteHandler
from screenshot_handler import ScreenshotHandler
from page_navigator import PageNavigator
from screenshot import execute_final_screenshot
from report_generator import ReportGenerator
from account_config import get_folder_name, get_target_indices, set_current_index, load_accounts
from selenium import webdriver

# 載入.env配置
load_dotenv()

# pyinstaller -D .\股東e票通輔助工具.py 打包成exe
# python -m PyInstaller -D .\股東e票通輔助工具.py  打包成exe


# --- 1. 初始化 Log 系統 ---
_LOG_FORMAT = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
_file_handler = None

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.StreamHandler()],
)


def setup_file_log(folder_name: str):
    """依帳號資料夾切換 log 檔（多帳號時每個帳號各自一個 log）"""
    global _file_handler
    root_logger = logging.getLogger()
    if _file_handler:
        root_logger.removeHandler(_file_handler)
        _file_handler.close()

    log_dir = os.path.join("log", folder_name)
    os.makedirs(log_dir, exist_ok=True)
    log_filename = os.path.join(log_dir, datetime.datetime.now().strftime("%Y%m%d_%H%M%S.log"))
    _file_handler = logging.FileHandler(log_filename, encoding="utf-8")
    _file_handler.setFormatter(_LOG_FORMAT)
    root_logger.addHandler(_file_handler)

def log_msg(msg: str):
    """同時輸出到 console + log 檔"""
    logging.info(msg)

logger = logging.getLogger(__name__)


# --- 2. 初始化WebDriver ---
def setup_chrome_driver():
    """設置Chrome WebDriver"""
    options = webdriver.ChromeOptions()
    
    # 開啟Chrome無痕模式
    options.add_argument("--incognito")
    
    # 強制解決區域網路彈窗與通知
    prefs = {
        "profile.default_content_setting_values.local_network_access": 1,
        "profile.managed_default_content_settings.local_network_access": 1,
        "profile.default_content_setting_values.notifications": 2
    }
    options.add_experimental_option("prefs", prefs)
    
    # 移除自動化偵測特徵
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--log-level=3")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option('useAutomationExtension', False)

    # 關閉「區域網路存取」權限檢查，避免跳出「存取這部裝置上的其他應用程式和服務」彈窗
    options.add_argument(
        "--disable-features=LocalNetworkAccessChecks,LocalNetworkAccessPermissionPrompt,"
        "PrivateNetworkAccessPermissionPrompt"
    )

    driver = webdriver.Chrome(options=options)

    # 備援：透過 CDP 直接授予 TDCC 網站區域網路存取權限（不同 Chrome 版本權限名稱不同，逐一嘗試）
    for perm in ("localNetworkAccess", "localNetwork", "loopbackNetwork"):
        try:
            driver.execute_cdp_cmd("Browser.setPermission", {
                "origin": "https://stockservices.tdcc.com.tw",
                "permission": {"name": perm},
                "setting": "granted",
            })
        except Exception:
            pass

    return driver


# --- 3. 主程式 ---
def run_account() -> bool:
    """執行目前帳號的登入、投票、截圖、報告、登出流程，回傳是否正常完成"""

    folder_name = get_folder_name()
    setup_file_log(folder_name)

    log_msg("=" * 60)
    log_msg(f"股東e票通輔助工具 - 啟動（帳號: {folder_name}）")
    log_msg("=" * 60)

    driver = None
    login_handler = None
    completed_successfully = False
    page_navigator = None
    vote_handler = None

    try:
        # 設置WebDriver
        driver = setup_chrome_driver()
        
        # 初始化登入處理器
        login_handler = LoginHandler(driver)

        # --- 步驟1：登入流程 ---
        log_msg("\n【步驟1】執行登入...")
        login_success, login_msg = login_handler.execute_login_flow(log_msg)
        if not login_success:
            raise Exception(f"登入失敗: {login_msg}")

        # --- 步驟2：循環投票流程 ---
        log_msg("\n【步驟2】進行循環投票...")
        
        # 建立實體
        page_navigator = PageNavigator(driver)
        screenshot_dir = os.path.join("screenshots", folder_name)
        screenshot_handler = ScreenshotHandler(driver, page_navigator, screenshot_dir=screenshot_dir)
        vote_handler = VoteHandler(driver, page_navigator, screenshot_handler, screenshot_dir=screenshot_dir)
        
        # 投票
        voting_stats = vote_handler.execute_voting_loop(log_msg)
        
        # 檢查是否系統維護中（使用 vote_handler 的標記）
        if vote_handler.is_maintenance:
            log_msg("\n⏸️  系統維護中，略過截圖流程")
        else:
            log_msg("\n✓ 所有投票已完成，準備進行截圖...")
            
            # 等待所有投票完成，頁面恢復穩定狀態
            time.sleep(2)  # 截圖前讓頁面穩定（此處保留 sleep 因為截圖不需要等待特定元素）
            
            # 執行最終截圖流程
            execute_final_screenshot(driver, voting_stats, log_msg, vote_handler, page_navigator, output_dir=screenshot_dir)

        completed_successfully = True

    except Exception as e:
        log_msg(f"❌ 程式錯誤: {str(e)}")
        import traceback
        log_msg(traceback.format_exc())
        log_msg("\n⛔ 發生錯誤，程式已中斷（網頁維持現狀）")

    finally:
        # 生成執行結果報告
        if completed_successfully and driver and vote_handler and page_navigator and not vote_handler.is_maintenance:
            try:
                log_msg("\n【報告生成】生成投票結果統計...")
                log_msg(f"ℹ️  共收集 {len(vote_handler.companies_info)} 家公司信息")
                report_gen = ReportGenerator(driver, page_navigator, output_dir=os.path.join("output", folder_name))
                report_gen.generate_voting_report(
                    vote_handler.companies_info,
                    vote_handler.screenshot_handler.screenshotted_companies,
                    log_msg,
                    egift_skipped_companies=vote_handler.screenshot_handler.egift_skipped_companies,
                    manual_skipped_companies=vote_handler.screenshot_handler.manual_skip_companies
                )
            except Exception as e:
                log_msg(f"⚠️  報告生成過程出錯: {str(e)}")
                import traceback
                logger.error(traceback.format_exc())
        
        # 步驟3：登出（僅在正常完成時執行）
        if completed_successfully and driver and login_handler:
            log_msg("\n【步驟3】執行登出...")
            login_handler.logout(log_msg)

        if driver and completed_successfully:
            driver.quit()
            log_msg("✓ 已關閉瀏覽器")

        log_msg("\n【完成】程式執行結束")
        log_msg("=" * 60)

    return completed_successfully


def main():
    """主程式 - ACCOUNT_INDEX < 0 時依序執行所有帳號，否則只執行指定帳號"""
    indices = get_target_indices()

    if len(indices) <= 1:
        if indices:
            set_current_index(indices[0])
        run_account()
        return

    accounts = load_accounts()
    results = []
    for i, index in enumerate(indices, 1):
        set_current_index(index)
        log_msg(f"\n######## 帳號 {i}/{len(indices)}: {get_folder_name()} ########")
        results.append((get_folder_name(), run_account()))

    log_msg("\n" + "=" * 60)
    log_msg(f"全部帳號執行完畢（共 {len(accounts)} 組）")
    for name, ok in results:
        log_msg(f"  {'✓' if ok else '❌'} {name}")
    log_msg("=" * 60)


if __name__ == "__main__":
    main()

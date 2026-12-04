#!/usr/bin/env python
# coding: utf-8
import os
import re
import time
import datetime
import logging
from selenium import webdriver
from selenium.webdriver.common.by import By
from page_navigator import PageNavigator

logger = logging.getLogger(__name__)


class ScreenshotHandler:
    def __init__(self, driver: webdriver.Chrome, page_navigator: PageNavigator = None, screenshot_dir: str = "screenshots"):
        self.driver = driver
        self.screenshot_dir = screenshot_dir
        # 確保截圖目錄存在
        if not os.path.exists(self.screenshot_dir):
            os.makedirs(self.screenshot_dir)
        self.screenshotted_companies = self._load_screenshotted_from_disk()
        self.egift_skipped_companies: set = set()  # 因符合eGift資格而略過截圖的公司代碼
        self.manual_skip_companies: set = self._load_skip_list_from_env()  # .env 手動截圖跳過名單
        self.screenshot_failed_keys: set = set()  # 本次截圖失敗的 (code, meeting_date)，不再重試，避免無限迴圈
        # 使用傳入的 page_navigator 或創建新的
        self.page_navigator = page_navigator

    def _load_skip_list_from_env(self) -> set:
        """從 .env 的 SCREENSHOT_SKIP_LIST=[1432,6757] 載入截圖跳過名單"""
        raw = os.getenv('SCREENSHOT_SKIP_LIST', '')
        codes = {c.strip() for c in re.sub(r'[\[\]]', '', raw).split(',') if c.strip()}
        if codes:
            logger.info("📋 截圖跳過名單（手動）: %s", ', '.join(sorted(codes)))
        return codes
    
    def _load_screenshotted_from_disk(self) -> dict:
        """遞迴掃描 screenshot_dir 及所有子資料夾，載入已截圖的公司代碼與截圖日期。
        回傳 {(code, meeting_date): date_str}；
        新格式檔名：YYYYMMDD_m{7位民國日期}_code_name.png"""
        codes = {}
        if not os.path.exists(self.screenshot_dir):
            return codes
        for dirpath, _dirnames, filenames in os.walk(self.screenshot_dir):
            for fname in filenames:
                if not fname.endswith('.png'):
                    continue
                fname_no_ext = fname[:-4]
                # 新格式：YYYYMMDD_m{7digits}_{code}_{name}
                m = re.match(r'^(\d{8})_m(\d{7})_([^_]+)_', fname_no_ext)
                if not m:
                    continue
                raw_date = m.group(1)
                roc = m.group(2)
                code = m.group(3)
                date_str = f"{raw_date[:4]}/{raw_date[4:6]}/{raw_date[6:]}"
                meeting_date = f"{roc[:3]}/{roc[3:5]}/{roc[5:]}"
                codes[(code, meeting_date)] = date_str
        return codes

    def save_error_screenshot(self, error_id: str = "") -> str:
        """發生錯誤時截圖並寫入 log。回傳截圖路徑（失敗時回傳空字串）"""
        try:
            if not os.path.exists(self.screenshot_dir):
                os.makedirs(self.screenshot_dir)
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            safe_id = re.sub(r'[<>:"/\\|?*.\s]', '_', error_id)[:40] if error_id else "error"
            filename = f"ERROR_{ts}_{safe_id}.png"
            filepath = os.path.join(self.screenshot_dir, filename)
            self.driver.save_screenshot(filepath)
            logger.error("[ERROR截圖] id=%s → %s", safe_id, filepath)
            return filepath
        except Exception as exc:
            logger.warning("錯誤截圖失敗 (%s): %s", error_id, exc)
            return ""

    def capture(self, checkpoint: str) -> str:
        """在流程關鍵點截圖，用於 debug 狀態轉換。
        檔名格式：CP_<timestamp>_<checkpoint>.png。
        失敗時靜默，不影響主流程。"""
        try:
            if not os.path.exists(self.screenshot_dir):
                os.makedirs(self.screenshot_dir)
            ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            safe_cp = checkpoint.replace(" ", "_")[:50] if checkpoint else "cp"
            filename = f"CP_{ts}_{safe_cp}.png"
            filepath = os.path.join(self.screenshot_dir, filename)
            self.driver.save_screenshot(filepath)
            logger.debug("checkpoint截圖: %s → %s", safe_cp, filepath)
            return filepath
        except Exception as exc:
            logger.debug("checkpoint截圖失敗 (%s): %s", checkpoint, exc)
            return ""

    def screenshot_all_companies_results(self, log_msg_func, screenshot_func):
        log_msg_func("\n【步驟3】逐一查詢各公司投票結果並截圖...")
        time.sleep(2)
        
        # 第一步：回到第一頁
        log_msg_func("\n📄 【分頁處理】返回到第一頁...")
        self.page_navigator.go_to_first_page()
        time.sleep(2)
        
        # 第二步：逐頁捲動並截圖
        while True:
            log_msg_func(f"\n📄 檢查當前頁的已投票公司...")
            current_page_completed = False
            
            # 每次重新獲取列表（因為 DOM 在返回後會更新）
            while True:
                rows = self.driver.find_elements(By.TAG_NAME, "tr")
                found_unscreenshotted = False
                
                # 逐行檢查（跳過第一行表頭）
                for index, row in enumerate(rows[1:], start=1):
                    try:
                        if "已投票" not in row.text:
                            continue
                        
                        # 解析代碼和名稱（第1欄）
                        try:
                            cols = row.find_elements(By.TAG_NAME, "td")
                            first_col_text = cols[0].text.strip()
                            parts = first_col_text.split()
                            company_code = parts[0] if parts else ""
                            company_name = " ".join(parts[1:]) if len(parts) > 1 else "未知"
                        except Exception:
                            company_code = "未知"
                            company_name = "未知"
                        
                        # 解析會議日期（第2欄），用於區分同一代碼的不同次會議
                        try:
                            date_col_text = cols[1].text.strip() if len(cols) > 1 else ""
                            date_parts_col = date_col_text.split()
                            company_meeting_date = date_parts_col[0] if date_parts_col else ""
                        except Exception:
                            company_meeting_date = ""
                        
                        screen_key = (company_code, company_meeting_date)
                        
                        # 已截圖過則跳過（以 (code, meeting_date) 為鍵）
                        if screen_key in self.screenshotted_companies:
                            log_msg_func(f"   ℹ️  {company_name} ({company_code}) 已截圖，跳過")
                            continue

                        # 本次已嘗試但失敗者不再重試（否則會一直重新處理同一家）
                        if screen_key in self.screenshot_failed_keys:
                            continue
                        
                        # 手動跳過名單（.env SCREENSHOT_SKIP_LIST）
                        if company_code in self.manual_skip_companies:
                            logger.info("📋 %s (%s) 在手動跳過名單中，略過截圖", company_name, company_code)
                            log_msg_func(f"   📋 {company_name} ({company_code}) 在跳過名單中，略過截圖")
                            self.screenshotted_companies[screen_key] = '-'
                            continue

                        # 檢查是否符合 eGift 發放資格（col[4]），符合者不需截圖
                        try:
                            egift_text = cols[4].text.strip() if len(cols) > 4 else ""
                            # 有內容（非空、非"-"）表示符合資格
                            if egift_text and egift_text != "-":
                                logger.info(
                                    "⏭️  %s (%s) 符合eGift發放資格，略過截圖",
                                    company_name, company_code
                                )
                                log_msg_func(f"   ⏭️  {company_name} ({company_code}) 符合eGift資格，略過截圖")
                                # 記錄到 egift_skipped，並標記為已處理避免重複掃描
                                self.egift_skipped_companies.add(company_code)
                                self.screenshotted_companies[screen_key] = '-'
                                continue
                        except Exception:
                            pass
                        
                        # 找到未截圖的公司
                        found_unscreenshotted = True
                        log_msg_func(f"\n   {company_name} ({company_code}) 查詢中...")
                        
                        # 參考 template：操作欄是 td[3]（根據 HTML 結構），找含「查詢」的 <a>
                        query_clicked = False
                        try:
                            op_cells = row.find_elements(By.TAG_NAME, "td")
                            if len(op_cells) > 3:  # 確保有操作欄
                                for link in op_cells[3].find_elements(By.TAG_NAME, "a"):
                                    link_text = link.text.strip()
                                    if "查詢" in link_text:
                                        link.click()
                                        query_clicked = True
                                        log_msg_func(f"   ✓ 已點擊查詢")
                                        break
                        except Exception as e:
                            log_msg_func(f"   ⚠️  查詢按鈕定位失敗: {str(e)[:60]}")
                        
                        if not query_clicked:
                            log_msg_func(f"   ⚠️  找不到查詢連結，跳過此公司")
                            self.screenshot_failed_keys.add(screen_key)
                            continue
                        
                        time.sleep(3)  # 等待查詢結果頁面加載
                        
                        # 截圖
                        try:
                            screenshot_func(company_code, company_name, company_meeting_date)
                            self.screenshotted_companies[screen_key] = datetime.datetime.now().strftime("%Y/%m/%d")
                            log_msg_func(f"   ✓ 截圖完成")
                        except Exception as e:
                            log_msg_func(f"   ⚠️  截圖失敗: {str(e)[:50]}")
                            self.screenshot_failed_keys.add(screen_key)
                        
                        # 返回列表頁
                        time.sleep(1)
                        log_msg_func(f"   返回投票列表...")
                        
                        back_success = False
                        try:
                            # 方法1: 用 CSS 選擇器找返回按鈕
                            self.driver.execute_script(
                                "arguments[0].click();",
                                self.driver.find_element(By.CSS_SELECTOR, 'button[onclick="back(); return false;"]')
                            )
                            back_success = True
                        except Exception:
                            # 方法2: 找含「返回」文字的按鈕
                            try:
                                for by, val in [
                                    (By.XPATH, '//a[contains(text(), "返回")]'),
                                    (By.XPATH, '//button[contains(text(), "返回")]'),
                                ]:
                                    btns = self.driver.find_elements(by, val)
                                    for btn in btns:
                                        if btn.is_displayed():
                                            self.driver.execute_script("arguments[0].click();", btn)
                                            back_success = True
                                            break
                                    if back_success:
                                        break
                            except Exception:
                                pass
                        
                        if not back_success:
                            # 方法3: 用瀏覽器返回
                            log_msg_func(f"   ⚠️  未找到返回按鈕，使用瀏覽器返回")
                            self.driver.back()
                        
                        time.sleep(2)  # 等待返回到列表頁
                        break  # 處理完一家後，重新獲取列表
                    
                    except Exception as row_error:
                        # 此行處理失敗，繼續下一行；若已開始處理該公司，標記失敗避免重複處理
                        log_msg_func(f"   ⚠️  行處理失敗: {str(row_error)[:50]}")
                        if found_unscreenshotted and screen_key not in self.screenshotted_companies:
                            self.screenshot_failed_keys.add(screen_key)
                        continue
                
                # 如果沒找到未截圖的公司，表示當前頁完成
                if not found_unscreenshotted:
                    current_page_completed = True
                    break
            
            # 檢查是否還有下一頁
            log_msg_func(f"\n📄 檢查是否有下一頁...")
            if self.page_navigator.go_to_next_page():
                log_msg_func(f"   ✓ 已翻到下一頁，繼續處理...")
                time.sleep(2)
                continue
            else:
                log_msg_func(f"   ℹ️  已是最後一頁，截圖完成")
                break

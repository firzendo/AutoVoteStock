#!/usr/bin/env python
# coding: utf-8

"""
登入模組 - 處理股東e票通登入流程
"""

import os
import logging
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import Select
from selenium.webdriver.support import expected_conditions as EC
import time
from account_config import get_current_account


logger = logging.getLogger(__name__)

class LoginHandler:
    """登入處理器"""
    
    def __init__(self, driver: webdriver.Chrome):
        """
        初始化登入處理器
        
        Args:
            driver: Selenium WebDriver 實例
        """
        self.driver = driver
        self.id_number, _ = get_current_account()
        self.login_timeout = int(os.getenv('LOGIN_TIMEOUT', '30'))
        self.login_url = os.getenv('LOGIN_URL', '')
        self.logout_url = os.getenv('LOGOUT_URL', 'https://stockservices.tdcc.com.tw/evote/logout.html')
        self.cert_type = os.getenv('CERT_TYPE', '券商網路')
    
    def _get_id_number(self):
        """從.env取得身份證字號"""
        return self.id_number
    
    def _set_id_number(self, id_number: str):
        """設置身份證字號"""
        if len(id_number) != 10:
            raise ValueError(f"身份證字號長度應為10個字元，收到: {len(id_number)}")
        self.id_number = id_number
    
    def _login(self):
        """
        執行登入流程
        
        Returns:
            tuple: (code, msg) - 0成功，<0為錯誤代碼
        """
        if not self.id_number:
            return (-200, "身份證字號未設置，請先在.env中設置ACCOUNTS與ACCOUNT_INDEX")
        
        # 導向至登入頁面
        if self.login_url:
            logger.info("正在導入登入頁面: %s", self.login_url)
            self.driver.get(self.login_url)
            time.sleep(3)
        
        # 尋找身份證字號輸入框
        code, result = self._find_id_input_field()
        if code != 0:
            logger.error("❌ 無法自動找到輸入框")
            logger.info("👉 手動操作模式已啟動")
            logger.info("請在瀏覽器中手動進行以下操作:")
            logger.info("1. 輸入身份證號")
            logger.info("2. 選擇憑證種類: 券商網路")
            logger.info("3. 點擊登入按鈕")
            logger.info("定位元素提示:")
            logger.info("- 打開開發者工具 (F12)")
            logger.info("- 檢查身份證輸入框的屬性 (id, name, placeholder)")
            logger.info("- 或在下方輸入框找到元素說明")
            try:
                input("🔔 請完成登入，然後按 Enter 鍵繼續...\n")
            except EOFError:
                logger.warning("⚠️  無互動終端，自動繼續登入流程")
            return (0, "手動登入完成")
        
        id_input = result
        id_input.clear()
        id_input.send_keys(self.id_number)
        logger.info("✓ 已輸入身份證字號: %s****", self.id_number[:4])
        
        # 選擇憑證種類
        if self.cert_type:
            code, msg = self._select_cert_type()
            if code == 0:
                logger.info("✓ 已選擇憑證種類: %s", self.cert_type)
            else:
                logger.warning("⚠️  無法自動選擇憑證種類「%s」", self.cert_type)
                try:
                    input("🔔 請在瀏覽器中手動選擇憑證種類，然後按 Enter 鍵繼續...\n")
                except EOFError:
                    return (-202, f"無法選擇憑證種類: {self.cert_type}")
        
        # 嘗試找到並點擊登入/確認按鈕
        code, msg = self._click_login_button()
        if code == 0:
            logger.info("✓ 已點擊登入按鈕")
            time.sleep(2)
        
        # 處理登入後可能出現的權限請求對話框
        logger.info("🔍 檢查是否有權限請求對話框...")
        code, msg = self._handle_permission_dialog()
        if code == 0:
            logger.info("✓ %s", msg)
            time.sleep(2)
        
        return (0, "登入流程完成")
    
    def _click_login_button(self):
        """
        尋找並點擊登入/確認按鈕
        
        Returns:
            tuple: (code, msg) - 0成功，-201為錯誤
        """
        button_selectors = [
            (By.CSS_SELECTOR, 'button[type="submit"]'),
            (By.XPATH, '//button[contains(text(), "登入")]'),
            (By.XPATH, '//button[contains(text(), "確認")]'),
            (By.CSS_SELECTOR, 'input[type="submit"]'),
        ]
        
        for by, value in button_selectors:
            buttons = self.driver.find_elements(by, value)
            for button in buttons:
                button.click()
                return (0, "已點擊登入按鈕")
        
        raise Exception("無法找到登入按鈕")
    
    def _handle_permission_dialog(self):
        """
        處理登入後的權限請求對話框
        （例如：存取這部裝置上的其他應用程式和服務）
        
        Returns:
            tuple: (code, msg) - 0成功，-205為沒有對話框（不是錯誤）
        """
        try:
            # 只點擊「權限相關對話框」內文字為「允許」的按鈕；
            # 不再點擊頁面上任意的「確認／同意」按鈕，避免誤同意條款或授權等非預期對話框。
            # （註：Chrome 原生的區域網路權限彈窗不在 DOM 中，已改由 vote_stock.py 以 CDP 授權處理）
            dialog_xpath = (
                '//*[(@role="dialog" or contains(@class, "modal") or contains(@class, "dialog"))'
                ' and (contains(., "權限") or contains(., "存取"))]'
            )
            allow_button_selectors = [
                (By.XPATH, dialog_xpath + '//button[normalize-space(.)="允許"]'),
                (By.XPATH, dialog_xpath + '//a[normalize-space(.)="允許"]'),
            ]

            for by, value in allow_button_selectors:
                buttons = self.driver.find_elements(by, value)
                for button in buttons:
                    if button.is_displayed():
                        button_text = button.text.strip() or button.get_attribute('title') or "按鈕"
                        logger.info("📍 找到權限按鈕: %s", button_text)
                        try:
                            button.click()
                            logger.info("✓ 已點擊權限允許按鈕")
                            return (0, "已處理權限請求")
                        except Exception as e:
                            # 嘗試 JavaScript 點擊
                            logger.warning("⚠️  直接點擊失敗，嘗試 JavaScript...")
                            self.driver.execute_script("arguments[0].click();", button)
                            logger.info("✓ 已使用 JavaScript 點擊權限按鈕")
                            return (0, "已使用 JavaScript 處理權限請求")
            
            # 如果沒有找到按鈕，不視為錯誤
            logger.info("ℹ️  未發現權限請求對話框（正常）")
            return (0, "無權限對話框")
        
        except Exception as e:
            logger.warning("⚠️  處理權限對話框時出錯: %s", str(e)[:50])
            return (0, "權限對話框處理完畢")
    
    def _select_cert_type(self):
        """
        選擇憑證種類
        
        Returns:
            tuple: (code, msg) - 0成功，-202為錯誤
        """
        logger.info("🔍 正在尋找憑證種類選擇器（目標: %s）...", self.cert_type)
        time.sleep(1)
        target = self._normalize_cert_text(self.cert_type)

        # 方式1：Radio buttons（必須比對到標籤文字與 CERT_TYPE 相符才點擊）
        radios = self.driver.find_elements(By.XPATH, '//input[@type="radio"]')
        for radio in radios:
            label = self._normalize_cert_text(self._get_radio_label_text(radio))
            if not label or target not in label:
                continue
            if not radio.is_selected():
                try:
                    radio.click()
                except Exception:
                    self.driver.execute_script("arguments[0].click();", radio)
                time.sleep(0.3)
            if radio.is_selected():
                logger.info("✓ 已選擇: %s", label)
                return (0, f"已選擇: {label}")

        # 方式2：Select dropdown（忽略空白選項，避免空字串誤判為相符）
        selects = self.driver.find_elements(By.TAG_NAME, 'select')
        for dropdown in selects:
            if dropdown.is_displayed():
                select = Select(dropdown)
                for option in select.options:
                    text = self._normalize_cert_text(option.text)
                    if text and (target in text or text in target):
                        option.click()
                        logger.info("✓ 已選擇: %s", option.text)
                        return (0, f"已選擇: {option.text}")

        # 方式3：Buttons
        for button in self.driver.find_elements(By.TAG_NAME, 'button'):
            if button.is_displayed() and target in self._normalize_cert_text(button.text):
                button.click()
                logger.info("✓ 已點擊按鈕: %s", button.text.strip())
                return (0, "已點擊憑證按鈕")

        logger.warning("⚠️  頁面上找不到與 CERT_TYPE「%s」相符的憑證選項", self.cert_type)
        return (-202, "無法自動選擇憑證種類")

    @staticmethod
    def _normalize_cert_text(text: str) -> str:
        """正規化憑證文字：去空白、統一「証/證」異體字"""
        return (text or '').replace('証', '證').replace(' ', '').replace('　', '').strip()

    def _get_radio_label_text(self, radio) -> str:
        """取得 radio 對應的標籤文字（label[for=id] → 外層 label → 父元素文字）"""
        radio_id = radio.get_attribute('id')
        if radio_id:
            labels = self.driver.find_elements(By.CSS_SELECTOR, f'label[for="{radio_id}"]')
            if labels and labels[0].text.strip():
                return labels[0].text
        for xpath in ('./ancestor::label[1]', './parent::*'):
            parents = radio.find_elements(By.XPATH, xpath)
            if parents and parents[0].text.strip():
                return parents[0].text
        return radio.get_attribute('value') or ''

    def _find_id_input_field(self):
        """
        尋找身份證輸入框
        
        Returns:
            tuple: (code, element or msg) - 0成功返回元素，-203為錯誤
        """
        # 尋找 iframe
        iframes = self.driver.find_elements(By.TAG_NAME, 'iframe')
        logger.info("🔍 發現 %s 個 iframe", len(iframes))
        
        for idx, iframe in enumerate(iframes):
            self.driver.switch_to.frame(iframe)
            code, element = self._search_input_in_current_frame()
            if code == 0:
                logger.info("✓ 在 iframe [%s] 中找到輸入框", idx)
                return (0, element)
            self.driver.switch_to.default_content()
        
        # 在主頁面中尋找
        logger.info("🔍 在主頁面中尋找輸入框...")
        code, element = self._search_input_in_current_frame()
        if code == 0:
            logger.info("✓ 在主頁面中找到輸入框")
            return (0, element)
        
        raise Exception("無法找到身份證輸入框")
    
    def _search_input_in_current_frame(self):
        """
        在當前 frame 中搜尋輸入框
        
        Returns:
            tuple: (code, element or msg) - 0成功返回元素，非0為找不到
        """
        selectors = [
            (By.ID, 'idno'),
            (By.ID, 'idNo'),
            (By.ID, 'userId'),
            (By.CSS_SELECTOR, 'input[type="text"]'),
            (By.XPATH, '//input[@type="text" and @required]'),
        ]
        
        for by, value in selectors:
            elements = self.driver.find_elements(by, value)
            for elem in elements:
                if elem.is_displayed():
                    logger.info("✓ 找到輸入框")
                    return (0, elem)
        
        return (-1, "未找到輸入框")
    
    def _verify_login_success(self):
        """
        驗證登入成功
        
        Returns:
            tuple: (code, msg) - 0成功，-204為錯誤
        """
        # 若輸入框是在 iframe 中找到的，先切回主頁面再判斷
        try:
            self.driver.switch_to.default_content()
        except Exception:
            pass

        # 在 LOGIN_TIMEOUT 秒內輪詢，直到出現投票列表頁（或系統維護頁）才算登入成功；
        # 券商網路憑證需等待本機元件處理，不能只等固定秒數就當作成功
        logger.info("⏳ 等待登入完成（最多 %s 秒）...", self.login_timeout)
        deadline = time.time() + self.login_timeout
        while time.time() < deadline:
            try:
                if self._is_logged_in_page():
                    logger.info("✓ 已進入投票列表頁面: %s", self.driver.current_url)
                    return (0, "登入成功")

                error_elements = [e for e in self.driver.find_elements(By.CSS_SELECTOR, ".alert-danger, .error")
                                  if e.is_displayed() and e.text.strip()]
                if error_elements:
                    msg = error_elements[0].text.strip()[:50]
                    logger.error("❌ 登入失敗: %s", msg)
                    return (-204, f"登入失敗: {msg}")
            except Exception:
                # 頁面跳轉中、alert 出現等暫時性狀況，下一輪再判斷
                pass
            time.sleep(1)

        logger.error("❌ 等待 %s 秒仍未進入投票列表頁面（目前 URL: %s）", self.login_timeout, self.driver.current_url)
        return (-204, f"登入逾時（{self.login_timeout} 秒），請確認憑證是否完成驗證，或調高 .env 的 LOGIN_TIMEOUT")

    def _is_logged_in_page(self) -> bool:
        """判斷是否已在登入後頁面：投票列表（投票狀況欄/未投票/已投票）、系統維護訊息，
        或已離開登入頁且頁面上有登出按鈕（例如沒有任何股東會時的空列表）"""
        markers = (
            '//*[contains(text(), "投票狀況")]'
            ' | //td[contains(., "未投票") or contains(., "已投票")]'
            ' | //*[contains(text(), "系統維護中") or contains(text(), "Scheduled system maintenance")]'
        )
        if self.driver.find_elements(By.XPATH, markers):
            return True
        if "login" not in self.driver.current_url.lower():
            return bool(self.driver.find_elements(By.XPATH, '//*[contains(text(), "登出") and not(contains(text(), "登出後"))]'))
        return False
    
    def execute_login_flow(self, log_msg_func):
        """
        執行完整的登入流程（包括讀取 ID、登入、驗證）
        
        Args:
            log_msg_func: 用於輸出log的函數
        
        Returns:
            tuple: (success, msg) - (True/False, 消息文本)
                - 成功: (True, "登入成功")
                - 失敗: (False, 錯誤訊息)
        """
        try:
            # 1. 讀取身份證號
            id_number = self._get_id_number()
            if not id_number:
                log_msg_func("⚠️  .env中未設置ACCOUNTS或ACCOUNT_INDEX超出範圍，請先設置身份證字號")
                return (False, "未設置身份證")
            
            log_msg_func(f"✓ 已讀取身份證號: {id_number[:4]}****")
            
            # 2. 執行登入
            code, msg = self._login()
            if code != 0:
                log_msg_func(f"✗ 登入失敗 (代碼:{code}): {msg}")
                return (False, msg)
            
            log_msg_func("✓ 身份證號輸入成功")
            
            # 3. 驗證登入
            code, msg = self._verify_login_success()
            if code != 0:
                log_msg_func(f"✗ 登入驗證失敗 (代碼:{code}): {msg}")
                return (False, msg)
            
            log_msg_func("✓ 登入成功")
            return (True, "登入成功")
            
        except Exception as e:
            error_msg = f"登入流程異常: {str(e)}"
            log_msg_func(f"❌ {error_msg}")
            return (False, error_msg)

    def logout(self, log_msg_func=None):
        """
        執行登出流程（點擊左上角登出按鈕，並確認對話框）
        
        Returns:
            tuple: (code, msg) - 0成功，<0為錯誤代碼
        """
        def _log(msg):
            if log_msg_func:
                log_msg_func(msg)

        try:
            _log("   尋找登出按鈕...")

            # 嘗試點擊頁面上的登出按鈕（左上角）
            logout_selectors = [
                (By.XPATH, '//*[contains(text(), "登出") and not(contains(text(), "登出後"))]'),
                (By.CSS_SELECTOR, 'a[href*="logout"]'),
                (By.CSS_SELECTOR, 'button[onclick*="logout"]'),
            ]

            clicked = False
            for by, selector in logout_selectors:
                try:
                    elements = self.driver.find_elements(by, selector)
                    for el in elements:
                        if el.is_displayed():
                            el.click()
                            clicked = True
                            _log("   ✓ 已點擊登出按鈕")
                            break
                    if clicked:
                        break
                except Exception:
                    pass

            if not clicked:
                # Fallback：直接導航到登出頁
                _log("   ⚠️ 找不到登出按鈕，使用URL導航登出")
                self.driver.get(self.logout_url)

            time.sleep(1)

            # 處理 JavaScript alert 確認框
            try:
                alert = self.driver.switch_to.alert
                alert.accept()
                _log("   ✓ 已確認登出 alert")
                time.sleep(1)
            except Exception:
                pass

            # 處理頁面內彈出的確認按鈕
            confirm_selectors = [
                (By.ID, 'comfirmDialog_okBtn'),
                (By.XPATH, '//button[contains(text(), "確認") or contains(text(), "確定") or contains(text(), "OK")]'),
                (By.XPATH, '//a[contains(text(), "確認") or contains(text(), "確定")]'),
            ]
            for by, selector in confirm_selectors:
                try:
                    els = self.driver.find_elements(by, selector)
                    for el in els:
                        if el.is_displayed():
                            el.click()
                            _log("   ✓ 已確認登出對話框")
                            time.sleep(1)
                            break
                except Exception:
                    pass

            _log("✓ 登出完成")
            return (0, "登出成功")

        except Exception as e:
            _log(f"⚠️ 登出時發生例外: {str(e)}")
            return (-1, f"登出失敗: {str(e)}")


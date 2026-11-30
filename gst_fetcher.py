import time
from typing import Dict, List, Optional, Tuple

from PyQt6.QtCore import QThread, pyqtSignal
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

from database import GSTDatabase

GST_URL = "https://services.gst.gov.in/services/searchtp"


class GSTFetchWorker(QThread):
    """Background worker that drives Chrome via Selenium to fetch GST details and store them in SQLite."""

    log_signal = pyqtSignal(str)
    progress_signal = pyqtSignal(int, int, str)  # current, total, gstin
    record_saved_signal = pyqtSignal(dict)
    finished_signal = pyqtSignal(int, int)  # success_count, total_count

    def __init__(self, gst_items: List[Tuple[str, str]], db_path: str):
        """
        gst_items: list of (gstin, source_file)
        """
        super().__init__()
        self.gst_items = gst_items
        self.db_path = db_path
        self._is_running = True
        self.driver: Optional[webdriver.Chrome] = None

    def stop(self) -> None:
        self._is_running = False
        self.log_signal.emit("🛑 Stopping automation... Please wait for current step.")

    def _setup_driver(self) -> None:
        self.log_signal.emit("🚀 Starting Chrome Driver...")
        options = webdriver.ChromeOptions()
        options.add_experimental_option("detach", True)
        options.add_argument("--start-maximized")
        self.driver = webdriver.Chrome(options=options)

    def _process_gst(self, gst_number: str, source_file: str, index: int, total: int) -> Optional[Dict]:
        self.log_signal.emit("-" * 50)
        self.log_signal.emit(f"🔄 Processing {index}/{total}: {gst_number}")

        try:
            self.driver.get(GST_URL)
            wait = WebDriverWait(self.driver, 10)
            try:
                gst_input = wait.until(EC.presence_of_element_located((By.ID, "for_gstin")))
            except Exception:
                gst_input = self.driver.find_element(
                    By.XPATH, "//input[@placeholder='Enter GSTIN/UIN of the Taxpayer...']"
                )

            gst_input.clear()
            gst_input.send_keys(gst_number)
            self.log_signal.emit("   ✅ GSTIN filled")
            self.log_signal.emit("   👉 Please type CAPTCHA in Chrome and press ENTER to search...")

            try:
                captcha_input = self.driver.find_element(By.ID, "fo-captcha")
                self.driver.execute_script("arguments[0].scrollIntoView(true);", captcha_input)
                self.driver.execute_script("arguments[0].focus();", captcha_input)
                js_code = """
                arguments[0].addEventListener('keydown', function(e) {
                    if (e.key === 'Enter') {
                        e.preventDefault();
                        var btn = document.getElementById('lotsearch');
                        if(btn) btn.click();
                    }
                });
                """
                self.driver.execute_script(js_code, captcha_input)
            except Exception:
                pass

            self.log_signal.emit("   ⏳ Waiting for CAPTCHA submission...")

            result_found = False
            error_found = False
            start_time = time.time()
            timeout = 300

            while time.time() - start_time < timeout:
                if not self._is_running:
                    return None

                try:
                    inner_ps = self.driver.find_elements(By.CLASS_NAME, "inner")
                    if len(inner_ps) > 0:
                        result_found = True
                        break
                except Exception:
                    pass

                try:
                    error_elems = self.driver.find_elements(
                        By.XPATH,
                        "//span[contains(text(), 'The GSTIN/UIN that you have entered is invalid')]",
                    )
                    if len(error_elems) > 0 and error_elems[0].is_displayed():
                        error_found = True
                        break
                except Exception:
                    pass

                time.sleep(1)

            if error_found:
                self.log_signal.emit(f"   ❌ Invalid GSTIN: {gst_number}")
                return {
                    "gstin": gst_number,
                    "legal_name": "N/A",
                    "trade_name": "N/A",
                    "effective_date": "N/A",
                    "constitution": "N/A",
                    "status": "Invalid GSTIN",
                    "admin_office": "N/A",
                    "principal_address": "N/A",
                    "core_activity": "N/A",
                    "source_file": source_file,
                }

            if not result_found:
                self.log_signal.emit("   ⚠️ Timed out waiting for results.")
                return {
                    "gstin": gst_number,
                    "legal_name": "N/A",
                    "trade_name": "N/A",
                    "effective_date": "N/A",
                    "constitution": "N/A",
                    "status": "Timeout",
                    "admin_office": "N/A",
                    "principal_address": "N/A",
                    "core_activity": "N/A",
                    "source_file": source_file,
                }

            self.log_signal.emit("   ✅ Search results detected! Extracting data...")
            time.sleep(0.15)

            data = {
                "gstin": gst_number,
                "legal_name": "N/A",
                "trade_name": "N/A",
                "effective_date": "N/A",
                "constitution": "N/A",
                "status": "N/A",
                "admin_office": "N/A",
                "principal_address": "N/A",
                "core_activity": "N/A",
                "source_file": source_file,
            }

            try:
                inner_ps = self.driver.find_elements(By.CSS_SELECTOR, ".inner p")
                if len(inner_ps) > 8:
                    data["legal_name"] = inner_ps[1].text.strip()
                    data["trade_name"] = inner_ps[3].text.strip()
                    data["effective_date"] = inner_ps[5].text.strip()
                    data["constitution"] = inner_ps[7].text.strip()
                    data["status"] = inner_ps[8].text.strip()

                try:
                    juris_list = self.driver.find_elements(By.CSS_SELECTOR, ".jurisdictList li")
                    if juris_list:
                        data["admin_office"] = ", ".join(li.text.strip() for li in juris_list)
                except Exception:
                    pass

                try:
                    addr_p = self.driver.find_element(By.CSS_SELECTOR, "p.wordCls")
                    data["principal_address"] = addr_p.text.strip()
                except Exception:
                    pass

                try:
                    core_panel = self.driver.find_element(By.ID, "ntcrbs")
                    data["core_activity"] = core_panel.text.strip().replace("\n", " ")
                except Exception:
                    pass
            except Exception as exc:
                self.log_signal.emit(f"   ⚠️ Scraping error: {exc}")
                data["status"] = "Error Extraction"

            self.log_signal.emit(f"   ✅ Data extracted for {gst_number}")
            return data

        except Exception as exc:
            self.log_signal.emit(f"   ❌ Error: {exc}")
            return {
                "gstin": gst_number,
                "legal_name": "N/A",
                "trade_name": "N/A",
                "effective_date": "N/A",
                "constitution": "N/A",
                "status": "Error",
                "admin_office": "N/A",
                "principal_address": "N/A",
                "core_activity": "N/A",
                "source_file": source_file,
            }

    def run(self) -> None:
        db = GSTDatabase(self.db_path)
        total = len(self.gst_items)
        saved_count = 0

        try:
            self._setup_driver()
            for idx, (gstin, source_file) in enumerate(self.gst_items, 1):
                if not self._is_running:
                    break
                self.progress_signal.emit(idx, total, gstin)
                result = self._process_gst(gstin, source_file, idx, total)
                if result:
                    db.upsert_record(result)
                    saved_count += 1
                    self.record_saved_signal.emit(result)
                    self.log_signal.emit(f"   💾 Saved {gstin} to SQLite database!")

            self.log_signal.emit("\n🎉 Automation Complete!")
        except Exception as exc:
            self.log_signal.emit(f"❌ Critical Error: {exc}")
        finally:
            if self.driver:
                try:
                    self.driver.quit()
                except Exception:
                    pass
            self.finished_signal.emit(saved_count, total)

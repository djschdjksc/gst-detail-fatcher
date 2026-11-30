import tkinter as tk
from tkinter import filedialog, scrolledtext, messagebox
import csv
import threading
import time
import os

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# --- Configuration ---
GST_URL = "https://services.gst.gov.in/services/searchtp"
OUTPUT_FILE = "gst_output.csv"

class GSTAutomationApp:
    def __init__(self, root):
        self.root = root
        self.root.title("GST AutoPilot - UI Mode")
        self.root.geometry("600x700")
        
        # Variables
        self.gst_numbers = []
        self.is_running = False
        self.driver = None
        
        # Ask for save location
        self.root.withdraw() # Hide momentarily
        selected_dir = filedialog.askdirectory(title="Select Folder to Save Output (gst_output.csv)")
        self.root.deiconify() # Show main window again
        
        global OUTPUT_FILE
        if selected_dir:
            OUTPUT_FILE = os.path.join(selected_dir, "gst_output.csv")
        else:
            OUTPUT_FILE = "gst_output.csv" # Fallback to current dir
        
        # UI Elements
        self.create_widgets()

    def create_widgets(self):
        # Header
        header_frame = tk.Frame(self.root, bg="#2c3e50", pady=10)
        header_frame.pack(fill="x")
        
        title_label = tk.Label(header_frame, text="GST AUTO-PILOT", font=("Arial", 16, "bold"), fg="white", bg="#2c3e50")
        title_label.pack()
        
        subtitle_label = tk.Label(header_frame, text="Complete Automation Utility", font=("Arial", 10), fg="#ecf0f1", bg="#2c3e50")
        subtitle_label.pack()

        # File Selection Frame
        file_frame = tk.Frame(self.root, pady=20)
        file_frame.pack(fill="x", padx=20)
        
        self.file_label = tk.Label(file_frame, text="No file selected", fg="gray", font=("Arial", 10))
        self.file_label.pack(side="left", expand=True)
        
        import_btn = tk.Button(file_frame, text="📂 Import CSV", command=self.import_csv, bg="#3498db", fg="white", font=("Arial", 10, "bold"), padx=10)
        import_btn.pack(side="right")

        # Status & Controls
        control_frame = tk.Frame(self.root, pady=10)
        control_frame.pack(fill="x", padx=20)
        
        self.count_label = tk.Label(control_frame, text="Total GSTs: 0", font=("Arial", 11, "bold"))
        self.count_label.pack(side="left")

        self.open_btn = tk.Button(control_frame, text="📄 Open File", command=self.open_output_file, bg="#f39c12", fg="white", font=("Arial", 11, "bold"), padx=10)
        self.open_btn.pack(side="right", padx=5)

        self.stop_btn = tk.Button(control_frame, text="⏹ Stop", command=self.stop_automation, bg="#e74c3c", fg="white", font=("Arial", 11, "bold"), state="disabled", padx=10)
        self.stop_btn.pack(side="right", padx=5)

        self.start_btn = tk.Button(control_frame, text="🚀 Start", command=self.start_thread, bg="#27ae60", fg="white", font=("Arial", 11, "bold"), state="disabled", padx=10)
        self.start_btn.pack(side="right", padx=5)
        
        # Log Area
        log_frame = tk.Frame(self.root, pady=10)
        log_frame.pack(fill="both", expand=True, padx=20, pady=10)
        
        tk.Label(log_frame, text="Execution Log:", font=("Arial", 10, "bold")).pack(anchor="w")
        
        self.log_area = scrolledtext.ScrolledText(log_frame, height=15, font=("Consolas", 10), bg="#ecf0f1")
        self.log_area.pack(fill="both", expand=True)

    def log(self, message):
        """Updates the log area in a thread-safe way."""
        self.root.after(0, self._append_log, message)

    def _append_log(self, message):
        self.log_area.insert(tk.END, message + "\n")
        self.log_area.see(tk.END)
        
        # Auto-scroll? Yes, done by see(tk.END)

    def update_button_state(self, state, text=None):
        self.root.after(0, self._update_button, state, text)

    def _update_button(self, state, text):
        self.start_btn.config(state=state)
        if text:
            self.start_btn.config(text=text)
        if state == "normal":
            self.stop_btn.config(state="disabled")

    def show_message(self, title, message, is_error=False):
        self.root.after(0, self._show_message_box, title, message, is_error)

    def _show_message_box(self, title, message, is_error):
        if is_error:
            messagebox.showerror(title, message)
        else:
            messagebox.showinfo(title, message)

    def stop_automation(self):
        if self.is_running:
            self.is_running = False
            self.log("🛑 Stopping automation... Please wait for current task to finish.")
            self.stop_btn.config(state="disabled")

    def open_output_file(self):
        if os.path.exists(OUTPUT_FILE):
            os.startfile(OUTPUT_FILE)
        else:
            self.show_message("File Not Found", f"No output file found yet.", is_error=True)

    def import_csv(self):
        file_path = filedialog.askopenfilename(filetypes=[("CSV Files", "*.csv"), ("Text Files", "*.txt")])
        if not file_path:
            return
            
        self.file_label.config(text=os.path.basename(file_path), fg="black")
        self.gst_numbers = []
        
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                # Check extension to decide how to read
                if file_path.endswith('.csv'):
                    reader = csv.reader(f)
                    for row in reader:
                        if row: # Skip empty rows
                            # Take the first column, strip whitespace
                            gst = row[0].strip()
                            # Basic validation: ignore headers (heuristic: length check or keyword)
                            if len(gst) > 10 and "GSTIN" not in gst.upper():
                                self.gst_numbers.append(gst)
                else:
                    # Fallback for .txt
                    self.gst_numbers = [line.strip() for line in f if line.strip() and not line.startswith("#")]
            
            self.count_label.config(text=f"Total GSTs: {len(self.gst_numbers)}")
            self.log(f"✅ Loaded {len(self.gst_numbers)} GST numbers from {os.path.basename(file_path)}")
            
            if self.gst_numbers:
                self.start_btn.config(state="normal")
            else:
                self.log("❌ No valid GST numbers found in column 1.")
                
        except Exception as e:
            messagebox.showerror("Error", f"Failed to read file: {str(e)}")
            self.log(f"❌ Error reading file: {e}")

    def start_thread(self):
        if not self.gst_numbers:
            return
        
        self.is_running = True
        self.start_btn.config(state="disabled", text="Running...")
        self.stop_btn.config(state="normal")
        
        # Run automation in separate thread
        t = threading.Thread(target=self.run_automation)
        t.start()

    def setup_driver(self):
        self.log("🚀 Starting Chrome Driver...")
        options = webdriver.ChromeOptions()
        options.add_experimental_option("detach", True)
        options.add_argument("--start-maximized")
        # Selenium 4.6+ manages drivers automatically
        self.driver = webdriver.Chrome(options=options)

    def process_gst(self, gst_number, index, total):
        self.log(f"--------------------------------------------------")
        self.log(f"🔄 Processing {index}/{total}: {gst_number}")
        
        try:
            self.driver.get(GST_URL)
            
            # 1. Fill GSTIN
            wait = WebDriverWait(self.driver, 10)
            try:
                gst_input = wait.until(EC.presence_of_element_located((By.ID, "for_gstin"))) 
            except:
                 gst_input = self.driver.find_element(By.XPATH, "//input[@placeholder='Enter GSTIN/UIN of the Taxpayer...']")
                 
            gst_input.clear()
            gst_input.send_keys(gst_number)
            self.log("   ✅ GSTIN filled")

            # 2. Captcha Handling - Manual
            self.log("   👉 Please type CAPTCHA and press ENTER to search...")
            try:
                captcha_input = self.driver.find_element(By.ID, "fo-captcha")
                self.driver.execute_script("arguments[0].scrollIntoView(true);", captcha_input)
                self.driver.execute_script("arguments[0].focus();", captcha_input)
                
                # Inject JS to trigger Search when Enter is pressed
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
            except:
                pass
            
            self.log("   ⏳ Waiting for you to solve CAPTCHA and submit...")
            
            # 3. Wait for Results or Invalid Error
            result_found = False
            error_found = False
            start_time = time.time()
            timeout = 300 # Wait up to 5 minutes for the user
            
            while time.time() - start_time < timeout:
                if not self.is_running: return None
                
                try:
                    inner_ps = self.driver.find_elements(By.CLASS_NAME, "inner")
                    if len(inner_ps) > 0:
                        result_found = True
                        break
                except: pass
                
                try:
                    error_msg_elems = self.driver.find_elements(By.XPATH, "//span[contains(text(), 'The GSTIN/UIN that you have entered is invalid')]")
                    if len(error_msg_elems) > 0 and error_msg_elems[0].is_displayed():
                        error_found = True
                        break
                except: pass
                
                time.sleep(1) # Poll every 1 second
            
            if error_found:
                self.log(f"   ❌ Invalid GSTIN: {gst_number}")
                return {
                    "GSTIN": gst_number,
                    "Legal Name": "N/A",
                    "Trade Name": "N/A",
                    "Effective Date": "N/A",
                    "Constitution": "N/A",
                    "Status": "Invalid GSTIN",
                    "Admin Office": "N/A",
                    "Principal Address": "N/A",
                    "Core Activity": "N/A"
                }
            elif not result_found:
                self.log("   ⚠️ Timed out waiting for results.")
                return {"GSTIN": gst_number, "Status": "Timeout", "Error": "Took too long to solve CAPTCHA"}

            self.log("   ✅ Search results detected!")

            # 4. Extract Data (User Specific Logic)
            self.log("   📊 Extracting data...")
            time.sleep(0.1) # Short settlement wait
            
            data = {
                "GSTIN": gst_number,
                "Legal Name": "N/A",
                "Trade Name": "N/A",
                "Effective Date": "N/A",
                "Constitution": "N/A",
                "Status": "N/A",
                "Admin Office": "N/A",
                "Principal Address": "N/A",
                "Core Activity": "N/A"
            }
            
            # --- Inner Paragraphs (Legal Name, Trade Name, Date, Constitution, Status) ---
            # User Guide:
            # Legal Name: .inner p [index 1] (2nd p)
            # Trade Name: .inner p [index 3] (4th p)
            # Effective Date: .inner p [index 5] (6th p)
            # Constitution: .inner p [index 7] (8th p)
            # Status: .inner p [index 8] (9th p)
            
            try:
                inner_ps = self.driver.find_elements(By.CSS_SELECTOR, ".inner p")
                if len(inner_ps) > 8:
                    data["Legal Name"] = inner_ps[1].text.strip()
                    data["Trade Name"] = inner_ps[3].text.strip()
                    data["Effective Date"] = inner_ps[5].text.strip()
                    data["Constitution"] = inner_ps[7].text.strip()
                    data["Status"] = inner_ps[8].text.strip()
                
                # --- Administrative Office (.jurisdictList) ---
                try:
                    juris_list = self.driver.find_elements(By.CSS_SELECTOR, ".jurisdictList li")
                    # Combine all li texts
                    data["Admin Office"] = ", ".join([li.text.strip() for li in juris_list])
                except: pass

                # --- Principal Place of Business (p.wordCls) ---
                try:
                    addr_p = self.driver.find_element(By.CSS_SELECTOR, "p.wordCls")
                    data["Principal Address"] = addr_p.text.strip()
                except: pass

                # --- Core Business Activity (#ntcrbs) ---
                try:
                    core_panel = self.driver.find_element(By.ID, "ntcrbs")
                    # Get text from span or just the panel text
                    data["Core Activity"] = core_panel.text.strip().replace("\n", " ")
                except: pass

            except Exception as e:
                self.log(f"   ⚠️ Scraping error: {e}")
                data["Status"] = "Error Extraction"

            self.log(f"   ✅ Data extracted for {gst_number}")
            return data

        except Exception as e:
            self.log(f"   ❌ Error: {str(e)}")
            return {"GSTIN": gst_number, "Status": "Error", "Error": str(e)}

    def save_to_csv(self, results):
        if not results: return
        
        fieldnames = results[0].keys()
        file_exists = os.path.isfile(OUTPUT_FILE)
        
        with open(OUTPUT_FILE, 'a', newline='', encoding='utf-8') as csvfile:
            writer = csv.DictWriter(csvfile, fieldnames=fieldnames)
            if not file_exists:
                writer.writeheader()
            writer.writerow(results[-1]) # Write last result

    def run_automation(self):
        try:
            self.setup_driver()
            
            results = []
            total = len(self.gst_numbers)
            
            for i, gst in enumerate(self.gst_numbers, 1):
                if not self.is_running: break
                
                result = self.process_gst(gst, i, total)
                if result:
                    results.append(result)
                    self.save_to_csv(results)
                    self.log(f"   💾 Saved to {OUTPUT_FILE}")

            self.log("\n🎉 Automation Complete!")
            self.show_message("Success", "Automation completed successfully!")
            
        except Exception as e:
            self.log(f"❌ Critical Error: {e}")
            self.show_message("Error", str(e), is_error=True)
            
        finally:
            self.is_running = False
            self.update_button_state("normal", "🚀 Start Automation")
            if self.driver:
                self.driver.quit()

if __name__ == "__main__":
    root = tk.Tk()
    app = GSTAutomationApp(root)
    root.mainloop()
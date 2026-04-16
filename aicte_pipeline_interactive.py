"""
AICTE Complete Resume Processing Pipeline
Combines all 4 scripts into a single unified workflow:
1. Scrape Interactive - Extract document links from AICTE portal
2. Separate Document Links - Categorize documents by type
3. Download Resumes - Download all resume PDFs
4. Resume Extract - Extract contact information from resumes
5. Final Merge - Combine all data into a single Excel file
"""

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from webdriver_manager.chrome import ChromeDriverManager
import time
import os
import csv
import re
import pdfplumber
import pandas as pd
from urllib.parse import urlparse

# ===========================
# CONFIGURATION
# ===========================

PORTAL_URL = "https://internship.aicte-india.org/module_corporate/interview_management.php"
MASTER_FOLDER = "candidate_documents"
RESUMES_FOLDER = os.path.join(MASTER_FOLDER, "resumes")
LOGIN_WAIT_TIME = 50
PAGE_LOAD_WAIT = 10
DOWNLOAD_WAIT_TIME = 5

# CSV Files
CSV_DOCUMENT_LINKS = os.path.join(MASTER_FOLDER, "candidates_with_document_links.csv")
CSV_SEPARATED_LINKS = os.path.join(MASTER_FOLDER, "candidates_with_separated_document_links.csv")
EXCEL_OUTPUT = os.path.join(MASTER_FOLDER, "resume_extracted_data.xlsx")
FINAL_MATCHED_EXCEL = os.path.join(MASTER_FOLDER, "final_candidate_data.xlsx")
FAILED_DOWNLOADS_LOG = os.path.join(RESUMES_FOLDER, "failed_downloads.csv")

# Document type patterns
DOCUMENT_PATTERNS = {
    'resume': r'resume',
    'transcript': r'transcript',
    'government_id': r'government_id',
    'marksheet': r'marksheet',
    'certificate': r'certificate',
    'photo': r'photo',
    'signature': r'signature',
}

# Regex patterns for resume extraction
EMAIL_RE = re.compile(r'[\w\.-]+@[\w\.-]+\.\w+')
PHONE_RE = re.compile(r'(?:\+?\d{1,3}[-.\s]?)?(?:\d{10}|\d{5}[-.\s]?\d{5}|\d{3}[-.\s]?\d{3}[-.\s]?\d{4})')


# ===========================
# AICTE COMPLETE PIPELINE
# ===========================

class AICTECompletePipeline:
    def __init__(self):
        self.driver = None
        self.wait = None
        self.extracted_data = []
        self.total_downloaded = 0
        self.failed_downloads = []
        
    # ========================================
    # PHASE 1: SCRAPE INTERACTIVE
    # ========================================
    
    def setup_driver(self, download_enabled=False):
        """Setup Chrome driver"""
        os.makedirs(MASTER_FOLDER, exist_ok=True)
        
        chrome_options = Options()
        
        if download_enabled:
            os.makedirs(RESUMES_FOLDER, exist_ok=True)
            download_path = os.path.abspath(RESUMES_FOLDER)
            chrome_options.add_experimental_option('prefs', {
                'download.default_directory': download_path,
                'download.prompt_for_download': False,
                'download.directory_upgrade': True,
                'plugins.always_open_pdf_externally': True,
                'safebrowsing.enabled': True
            })
            print(f"Downloads will be saved to: {download_path}")
        
        self.driver = webdriver.Chrome(
            service=Service(ChromeDriverManager().install()),
            options=chrome_options
        )
        self.driver.maximize_window()
        self.wait = WebDriverWait(self.driver, PAGE_LOAD_WAIT)
        
    def login(self):
        """Navigate to page and wait for manual login"""
        print(f"\nOpening {PORTAL_URL}")
        self.driver.get(PORTAL_URL)
        
        print(f"\n{'='*60}")
        print(f"PLEASE LOGIN MANUALLY")
        print(f"You have {LOGIN_WAIT_TIME} seconds to complete login...")
        print(f"{'='*60}\n")
        
        for i in range(LOGIN_WAIT_TIME, 0, -5):
            print(f"Time remaining: {i} seconds...")
            time.sleep(5)
        
        print("\nLogin complete. Loading table data...\n")
    
    def get_all_candidates(self):
        """Extract all candidate data from the table"""
        try:
            table = self.wait.until(EC.presence_of_element_located((By.ID, "example")))
            tbody = table.find_element(By.TAG_NAME, "tbody")
            rows = tbody.find_elements(By.TAG_NAME, "tr")
            
            candidates = []
            for row in rows:
                cells = row.find_elements(By.TAG_NAME, "td")
                if len(cells) >= 5:
                    name = cells[1].text.strip()
                    location = cells[2].text.strip()
                    date = cells[3].text.strip()
                    
                    # Get student UID
                    view_cv_btn = cells[4].find_element(By.CLASS_NAME, "studentProfileViewBtn")
                    student_uid = view_cv_btn.get_attribute("tabindex")
                    
                    candidates.append({
                        'name': name,
                        'location': location,
                        'date': date,
                        'student_uid': student_uid
                    })
            
            return candidates
        except Exception as e:
            print(f"Error extracting candidates: {e}")
            return []
    
    def get_processing_range(self, candidates):
        """Interactive prompt to get start and end rows"""
        total_rows = len(candidates)
        
        while True:
            print(f"\n{'='*60}")
            print(f"Total candidates found: {total_rows}")
            print(f"{'='*60}")
            
            try:
                # Get Start Row
                start_row = int(input(f"\nEnter the row number to start from (1-{total_rows}): "))
                
                if start_row < 1 or start_row > total_rows:
                    print(f"❌ Invalid row number! Please enter a number between 1 and {total_rows}")
                    continue
                
                # Convert to 0-based index
                index = start_row - 1
                candidate = candidates[index]
                
                # Display candidate info
                print(f"\n{'='*60}")
                print(f"Row {start_row} Details:")
                print(f"{'='*60}")
                print(f"Name:     {candidate['name']}")
                print(f"Location: {candidate['location']}")
                print(f"Date:     {candidate['date']}")
                print(f"{'='*60}")
                
                # Ask for confirmation
                confirmation = input("\nStart extraction from this row? (yes/no): ").strip().lower()
                
                if confirmation in ['yes', 'y']:
                    # Get Stop Row
                    stop_input = input(f"\nEnter the row number to stop at details (Start: {start_row}, Max: {total_rows}) [Press Enter for End]: ").strip()
                    
                    if not stop_input:
                        end_row = total_rows
                    else:
                        end_row = int(stop_input)
                        
                    if end_row < start_row or end_row > total_rows:
                        print(f"❌ Invalid stop row! Must be between {start_row} and {total_rows}")
                        continue
                    
                    # Display stop row info
                    end_candidate = candidates[end_row - 1]
                    print(f"\n{'='*60}")
                    print(f"Stop Row {end_row} Details:")
                    print(f"{'='*60}")
                    print(f"Name:     {end_candidate['name']}")
                    print(f"Location: {end_candidate['location']}")
                    print(f"Date:     {end_candidate['date']}")
                    print(f"{'='*60}")
                        
                    print(f"\n✓ Starting extraction from row {start_row} to {end_row}...\n")
                    # Return start index (0-based) and end index (exclusive for range)
                    return index, end_row
                else:
                    print("\n↻ Let's try again...")
                    
            except ValueError:
                print("❌ Please enter a valid number!")
            except KeyboardInterrupt:
                print("\n\nExiting...")
                return None, None
    
    def process_candidate(self, row_index, candidate_info):
        """Process a single candidate - extract document links"""
        print(f"\n--- Processing Candidate {row_index + 1}: {candidate_info['name']} ---")
        
        document_links = []
        
        try:
            # Re-find the table
            table = self.driver.find_element(By.ID, "example")
            tbody = table.find_element(By.TAG_NAME, "tbody")
            rows = tbody.find_elements(By.TAG_NAME, "tr")
            
            if row_index >= len(rows):
                print(f"  ✗ Row index out of range")
                return
            
            current_row = rows[row_index]
            cells = current_row.find_elements(By.TAG_NAME, "td")
            
            # Click "View CV" button
            view_cv_btn = cells[4].find_element(By.CLASS_NAME, "studentProfileViewBtn")
            self.driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", view_cv_btn)
            time.sleep(0.5)
            self.driver.execute_script("arguments[0].click();", view_cv_btn)
            print("  Clicked 'View CV' button")
            time.sleep(2)
            
            # Wait for first modal
            self.wait.until(EC.presence_of_element_located((By.CLASS_NAME, "modal")))
            print("  First popup opened")
            
            # Click "View uploaded documents"
            try:
                view_docs_btn = self.wait.until(
                    EC.element_to_be_clickable((By.XPATH, 
                        "//button[contains(text(), 'View uploaded documents') or contains(text(), 'View Uploaded Documents')]"))
                )
                self.driver.execute_script("arguments[0].click();", view_docs_btn)
                print("  Clicked 'View Uploaded Documents' button")
                time.sleep(2)
                
                # Extract document links
                doc_links = self.driver.find_elements(By.XPATH, "//a[contains(@href, '.pdf')]")
                
                if not doc_links:
                    doc_links = self.driver.find_elements(By.XPATH, "//div[contains(@class, 'modal')]//a[@href]")
                
                print(f"  Found {len(doc_links)} document links")
                
                for link in doc_links:
                    try:
                        doc_url = link.get_attribute("href")
                        if doc_url and '.pdf' in doc_url.lower():
                            filename = os.path.basename(urlparse(doc_url).path)
                            document_links.append(doc_url)
                            print(f"  ✓ Link: {filename}")
                    except Exception as e:
                        print(f"  ⚠ Error getting link: {e}")
                
            except Exception as e:
                print(f"  ⚠ 'View Uploaded Documents' button not found: {e}")
            
            # Close modals
            self.close_modals()
            
            # Save candidate data
            candidate_info['document_links'] = " | ".join(document_links) if document_links else "No documents"
            candidate_info['document_count'] = len(document_links)
            self.extracted_data.append(candidate_info)
            
            print(f"  ✓ Collected {len(document_links)} document links")
            
        except Exception as e:
            print(f"  ✗ Error: {e}")
            self.close_modals()
            candidate_info['document_links'] = " | ".join(document_links) if document_links else "Error"
            candidate_info['document_count'] = len(document_links)
            self.extracted_data.append(candidate_info)
    
    def close_modals(self):
        """Close all open modals"""
        try:
            close_selectors = [
                "button.close",
                "button[data-dismiss='modal']",
                ".modal-close",
                "button.btn-close"
            ]
            
            for selector in close_selectors:
                try:
                    close_btns = self.driver.find_elements(By.CSS_SELECTOR, selector)
                    for btn in close_btns:
                        if btn.is_displayed():
                            btn.click()
                            time.sleep(0.5)
                except:
                    pass
            
            ActionChains(self.driver).send_keys(Keys.ESCAPE).perform()
            time.sleep(0.5)
            
        except Exception as e:
            print(f"  ⚠ Error closing modals: {e}")
    
    def save_data_to_csv(self):
        """Save extracted data to CSV"""
        with open(CSV_DOCUMENT_LINKS, 'w', newline='', encoding='utf-8') as f:
            fieldnames = ['name', 'location', 'date', 'student_uid', 'document_count', 'document_links']
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(self.extracted_data)
        
        print(f"\n✓ Saved data to {CSV_DOCUMENT_LINKS}")
    
    # ========================================
    # PHASE 2: SEPARATE DOCUMENT LINKS
    # ========================================
    
    def identify_document_type(self, url):
        """Identify document type from URL"""
        url_lower = url.lower()
        
        for doc_type, pattern in DOCUMENT_PATTERNS.items():
            if re.search(pattern, url_lower):
                return doc_type
        
        return 'other'
    
    def separate_document_links(self, document_links_str):
        """Parse pipe-separated links and categorize by document type"""
        result = {doc_type: '' for doc_type in DOCUMENT_PATTERNS.keys()}
        result['other'] = ''
        result['all_other_documents'] = []
        
        if not document_links_str or document_links_str in ['No documents', 'Error']:
            return result
        
        links = [link.strip() for link in document_links_str.split('|')]
        
        for link in links:
            if not link:
                continue
                
            doc_type = self.identify_document_type(link)
            
            if doc_type == 'other':
                result['all_other_documents'].append(link)
            else:
                if result[doc_type]:
                    result[doc_type] += ' | ' + link
                else:
                    result[doc_type] = link
        
        if result['all_other_documents']:
            result['other'] = ' | '.join(result['all_other_documents'])
        
        del result['all_other_documents']
        
        return result
    
    def process_csv_separation(self):
        """Process the CSV file and separate document links"""
        print(f"\n{'='*60}")
        print("PHASE 2: SEPARATING DOCUMENT LINKS")
        print(f"{'='*60}\n")
        
        if not os.path.exists(CSV_DOCUMENT_LINKS):
            print(f"❌ Error: Input file not found: {CSV_DOCUMENT_LINKS}")
            return False
        
        print(f"Reading from: {CSV_DOCUMENT_LINKS}")
        
        with open(CSV_DOCUMENT_LINKS, 'r', encoding='utf-8') as f:
            reader = csv.DictReader(f)
            input_rows = list(reader)
        
        print(f"Found {len(input_rows)} candidates")
        
        output_rows = []
        for row in input_rows:
            new_row = {
                'name': row['name'],
                'location': row['location'],
                'date': row['date'],
                'student_uid': row['student_uid'],
                'document_count': row['document_count'],
            }
            
            document_links = row.get('document_links', '')
            separated_docs = self.separate_document_links(document_links)
            
            new_row.update({
                'resume_link': separated_docs['resume'],
                'transcript_link': separated_docs['transcript'],
                'government_id_link': separated_docs['government_id'],
                'marksheet_link': separated_docs['marksheet'],
                'certificate_link': separated_docs['certificate'],
                'photo_link': separated_docs['photo'],
                'signature_link': separated_docs['signature'],
                'other_documents': separated_docs['other'],
                'original_document_links': document_links,
            })
            
            output_rows.append(new_row)
        
        fieldnames = [
            'name', 'location', 'date', 'student_uid', 'document_count',
            'resume_link', 'transcript_link', 'government_id_link', 'marksheet_link',
            'certificate_link', 'photo_link', 'signature_link', 'other_documents',
            'original_document_links',
        ]
        
        with open(CSV_SEPARATED_LINKS, 'w', newline='', encoding='utf-8') as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(output_rows)
        
        print(f"\n✓ Successfully processed {len(output_rows)} candidates")
        print(f"✓ Output saved to: {os.path.abspath(CSV_SEPARATED_LINKS)}")
        
        # Print statistics
        doc_stats = {doc_type: 0 for doc_type in DOCUMENT_PATTERNS.keys()}
        doc_stats['other'] = 0
        
        for row in output_rows:
            for doc_type in doc_stats.keys():
                col_name = f'{doc_type}_link' if doc_type != 'other' else 'other_documents'
                if row.get(col_name):
                    doc_stats[doc_type] += 1
        
        print(f"\n{'='*60}")
        print("Document Type Statistics:")
        print(f"{'='*60}")
        for doc_type, count in doc_stats.items():
            percentage = (count / len(output_rows) * 100) if output_rows else 0
            print(f"{doc_type.replace('_', ' ').title():20s}: {count:3d} ({percentage:5.1f}%)")
        print(f"{'='*60}\n")
        
        return True
    
    # ========================================
    # PHASE 3: DOWNLOAD RESUMES
    # ========================================
    
    def sanitize_filename(self, name):
        """Sanitize candidate name for use as filename"""
        name = re.sub(r'[<>:"/\\|?*]', '', name)
        name = name.replace(' ', '_')
        name = re.sub(r'_+', '_', name)
        name = name.strip('_')
        if len(name) > 200:
            name = name[:200]
        return name
    
    def download_resume(self, candidate_name, resume_url, student_uid):
        """Download a single resume"""
        if not resume_url or resume_url in ['No documents', 'Error', '']:
            print(f"  [SKIP] {candidate_name} - No resume link available")
            self.failed_downloads.append({
                'name': candidate_name,
                'reason': 'No resume link'
            })
            return False
        
        try:
            safe_name = self.sanitize_filename(candidate_name)
            if not safe_name:
                safe_name = f"candidate_{student_uid}"
            
            expected_filename = f"{safe_name}.pdf"
            expected_path = os.path.join(RESUMES_FOLDER, expected_filename)
            
            if os.path.exists(expected_path):
                print(f"  [EXISTS] {candidate_name} - Already downloaded")
                self.total_downloaded += 1
                return True
            
            print(f"  [DOWNLOADING] {candidate_name}...")
            self.driver.get(resume_url)
            
            time.sleep(DOWNLOAD_WAIT_TIME)
            
            pdf_files = [f for f in os.listdir(RESUMES_FOLDER) if f.endswith('.pdf')]
            if pdf_files:
                pdf_files_with_time = [(f, os.path.getmtime(os.path.join(RESUMES_FOLDER, f))) 
                                       for f in pdf_files]
                pdf_files_with_time.sort(key=lambda x: x[1], reverse=True)
                latest_file = pdf_files_with_time[0][0]
                latest_path = os.path.join(RESUMES_FOLDER, latest_file)
                
                if time.time() - os.path.getmtime(latest_path) < (DOWNLOAD_WAIT_TIME + 2):
                    if latest_file != expected_filename:
                        os.rename(latest_path, expected_path)
                        print(f"  [OK] {candidate_name} - Downloaded and renamed")
                    else:
                        print(f"  [OK] {candidate_name} - Downloaded")
                    
                    self.total_downloaded += 1
                    return True
            
            print(f"  [FAILED] {candidate_name} - Download verification failed")
            self.failed_downloads.append({
                'name': candidate_name,
                'reason': 'Download verification failed',
                'url': resume_url
            })
            return False
            
        except Exception as e:
            print(f"  [ERROR] {candidate_name} - {str(e)}")
            self.failed_downloads.append({
                'name': candidate_name,
                'reason': str(e),
                'url': resume_url
            })
            return False
    
    def process_downloads(self):
        """Download all resumes"""
        print(f"\n{'='*60}")
        print("PHASE 3: DOWNLOADING RESUMES")
        print(f"{'='*60}\n")
        
        if not os.path.exists(CSV_SEPARATED_LINKS):
            print(f"❌ Error: Input file not found: {CSV_SEPARATED_LINKS}")
            return False
        
        print(f"Reading from: {CSV_SEPARATED_LINKS}\n")
        with open(CSV_SEPARATED_LINKS, 'r', encoding='utf-8') as f:
            reader = csv.DictReader(f)
            candidates = list(reader)
        
        total_candidates = len(candidates)
        print(f"Found {total_candidates} candidates\n")
        print(f"{'='*60}")
        
        for idx, candidate in enumerate(candidates, 1):
            print(f"\n[{idx}/{total_candidates}] Processing: {candidate['name']}")
            
            self.download_resume(
                candidate['name'],
                candidate.get('resume_link', ''),
                candidate.get('student_uid', '')
            )
            
            time.sleep(1)
        
        print(f"\n{'='*60}")
        print(f"DOWNLOAD COMPLETE!")
        print(f"{'='*60}")
        print(f"Total candidates: {total_candidates}")
        print(f"Successfully downloaded: {self.total_downloaded}")
        print(f"Failed/Skipped: {len(self.failed_downloads)}")
        print(f"{'='*60}")
        
        if self.failed_downloads:
            with open(FAILED_DOWNLOADS_LOG, 'w', newline='', encoding='utf-8') as f:
                if self.failed_downloads:
                    fieldnames = self.failed_downloads[0].keys()
                    writer = csv.DictWriter(f, fieldnames=fieldnames)
                    writer.writeheader()
                    writer.writerows(self.failed_downloads)
            print(f"\nFailed downloads log saved to: {FAILED_DOWNLOADS_LOG}")
        
        print(f"\nAll resumes saved to: {os.path.abspath(RESUMES_FOLDER)}")
        return True
    
    # ========================================
    # PHASE 4: EXTRACT RESUME DATA
    # ========================================
    
    def extract_text_from_pdf(self, pdf_path):
        """Extract text from PDF"""
        text = ""
        try:
            with pdfplumber.open(pdf_path) as pdf:
                for page in pdf.pages:
                    page_text = page.extract_text()
                    if page_text:
                        text += page_text + "\n"
        except Exception as e:
            print(f"  ❌ ERROR reading PDF {pdf_path}: {e}")
        return text
    
    def extract_fields(self, text):
        """Extract name, email, phone from text"""
        email = None
        phone = None
        name = None
        
        # Email
        emails = EMAIL_RE.findall(text)
        if emails:
            email = emails[0]
        
        # Phone
        phones = PHONE_RE.findall(text)
        if phones:
            def digits_only(s): return re.sub(r'\D', '', s)
            phones_sorted = sorted(phones, key=lambda s: len(digits_only(s)), reverse=True)
            phone = re.sub(r'\D', '', phones_sorted[0])
        
        # Name guessing (first 5 lines)
        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        for ln in lines[:5]:
            if EMAIL_RE.search(ln) or PHONE_RE.search(ln):
                continue
            if len(ln.split()) <= 4 and ln.replace(" ", "").isalpha():
                name = ln
                break
        
        return name, email, phone
    
    def process_resume_extraction(self):
        """Extract data from all downloaded resumes with INTERACTIVE VERIFICATION"""
        print(f"\n{'='*60}")
        print("PHASE 4: EXTRACTING RESUME DATA (INTERACTIVE)")
        print(f"{'='*60}\n")
        
        if not os.path.exists(RESUMES_FOLDER):
            print(f"❌ Error: Resumes folder not found: {RESUMES_FOLDER}")
            return False
            
        # Setup driver for viewing PDFs
        print("Opening browser for resume verification...")
        self.setup_driver(download_enabled=False)
        
        results = []
        
        pdf_files = [f for f in os.listdir(RESUMES_FOLDER) if f.lower().endswith(".pdf")]
        total_files = len(pdf_files)
        
        print(f"Found {total_files} PDF files to process\n")
        print("INSTRUCTIONS:")
        print("1. The resume will open in the browser window.")
        print("2. Extracted details will be shown below.")
        print("3. Type 'y' to confirm, or 'n' to edit Mobile/Email.")
        print("-" * 60)
        
        try:
            for idx, filename in enumerate(pdf_files, 1):
                pdf_path = os.path.join(RESUMES_FOLDER, filename)
                abs_path = os.path.abspath(pdf_path)
                
                print(f"\n[{idx}/{total_files}] 📄 Processing: {filename}")
                
                # Open PDF in browser
                file_url = f"file:///{abs_path.replace(os.sep, '/')}"
                self.driver.get(file_url)
                
                # Extract initial data
                text = self.extract_text_from_pdf(pdf_path)
                name, email, phone = self.extract_fields(text)
                
                # Interactive Verification
                verified_email = email
                verified_phone = phone
                
                while True:
                    print(f"\nExtracted Data:")
                    print(f"  Name:   {name}")
                    print(f"  Mobile: {verified_phone}")
                    print(f"  Email:  {verified_email}")
                    
                    choice = input("\nIs this info correct? (y/n or Enter for yes): ").strip().lower()
                    
                    if choice in ['y', '']:
                        break
                    elif choice == 'n':
                        print("\n--- Edit Details ---")
                        new_phone = input(f"Enter Mobile (Press Enter to keep '{verified_phone}'): ").strip()
                        if new_phone:
                            verified_phone = new_phone
                            
                        new_email = input(f"Enter Email (Press Enter to keep '{verified_email}'): ").strip()
                        if new_email:
                            verified_email = new_email
                            
                        print("\nUPDATED!")
                    else:
                        print("Invalid input. Please enter 'y' or 'n'.")
                
                results.append({
                    "File": filename,
                    "Name": name,
                    "Email": verified_email,
                    "Phone": verified_phone
                })
                
                # Save incrementally
                df = pd.DataFrame(results)
                df.to_excel(EXCEL_OUTPUT, index=False)
                print(f"  ✓ Saved")

        except KeyboardInterrupt:
            print("\n\n⚠ Operation cancelled by user. Saving progress...")
        except Exception as e:
            print(f"\n❌ Error during interactive session: {e}")
        finally:
            if self.driver:
                self.driver.quit()
        
        print(f"\n{'='*60}")
        print("RESUME EXTRACTION COMPLETE!")
        print(f"{'='*60}")
        print(f"Total resumes processed: {len(results)}")
        print(f"Excel saved at: {os.path.abspath(EXCEL_OUTPUT)}")
        print(f"{'='*60}\n")
        
        return True
    
    # ========================================
    # PHASE 5: MERGE ALL DATA
    # ========================================
    
    def process_final_merge(self):
        """Merge Phase 2 (CSV) and Phase 4 (Excel) data"""
        print(f"\n{'='*60}")
        print("PHASE 5: MERGING FINAL DATA")
        print(f"{'='*60}\n")
        
        if not os.path.exists(CSV_SEPARATED_LINKS):
            print(f"❌ Error: Phase 2 CSV not found: {CSV_SEPARATED_LINKS}")
            return False
            
        if not os.path.exists(EXCEL_OUTPUT):
            print(f"❌ Error: Phase 4 Excel not found: {EXCEL_OUTPUT}")
            return False
            
        print("Reading source files...")
        
        # Read Phase 2 Data
        with open(CSV_SEPARATED_LINKS, 'r', encoding='utf-8') as f:
            reader = csv.DictReader(f)
            candidates = list(reader)
        print(f"  ✓ Loaded {len(candidates)} candidates from CSV")
        
        # Read Phase 4 Data
        try:
            resume_df = pd.read_excel(EXCEL_OUTPUT)
            # Create a lookup dictionary by filename: {filename: {email: ..., phone: ..., extracted_name: ...}}
            resume_data = {}
            for _, row in resume_df.iterrows():
                if pd.notna(row['File']):
                    resume_data[row['File']] = {
                        'extracted_name': row['Name'] if pd.notna(row['Name']) else '',
                        'extracted_email': row['Email'] if pd.notna(row['Email']) else '',
                        'extracted_phone': row['Phone'] if pd.notna(row['Phone']) else ''
                    }
            print(f"  ✓ Loaded {len(resume_data)} extracted resume records")
        except Exception as e:
            print(f"❌ Error reading Excel file: {e}")
            return False
            
        # Merge Data
        merged_records = []
        matched_count = 0
        
        for candidate in candidates:
            # Reconstruct the expected filename using the same logic as download phase
            safe_name = self.sanitize_filename(candidate['name'])
            if not safe_name:
                safe_name = f"candidate_{candidate['student_uid']}"
            expected_filename = f"{safe_name}.pdf"
            
            # Create base record from CSV data
            record = candidate.copy()
            
            # Lookup in resume data
            if expected_filename in resume_data:
                extra_info = resume_data[expected_filename]
                record.update(extra_info)
                matched_count += 1
            else:
                # Add empty fields if not found
                record.update({
                    'extracted_name': '',
                    'extracted_email': '',
                    'extracted_phone': ''
                })
            
            merged_records.append(record)
            
        # Save Final Excel
        try:
            final_df = pd.DataFrame(merged_records)
            
            # Reorder columns to put contact info near the name
            cols = list(final_df.columns)
            # Define priority columns
            priority_cols = ['name', 'extracted_email', 'extracted_phone', 'extracted_name', 'location', 'date']
            
            # Create new column order
            new_order = [c for c in priority_cols if c in cols] + [c for c in cols if c not in priority_cols]
            final_df = final_df[new_order]
            
            final_df.to_excel(FINAL_MATCHED_EXCEL, index=False)
            
            print(f"\n✓ Successfully merged {len(merged_records)} records")
            print(f"✓ Matched {matched_count} resumes with CSV data")
            print(f"✓ Final extracted data saved to: {os.path.abspath(FINAL_MATCHED_EXCEL)}")
            print(f"{'='*60}\n")
            return True
            
        except Exception as e:
            print(f"❌ Error saving final Excel: {e}")
            return False

    # ========================================
    # MAIN EXECUTION
    # ========================================
    
    def run(self):
        """Main execution flow for the complete pipeline"""
        try:
            print("""
    ╔═══════════════════════════════════════════════════════════╗
    ║   AICTE COMPLETE RESUME PROCESSING PIPELINE              ║
    ║                                                           ║
    ║   Phase 1: Scrape Interactive - Extract document links   ║
    ║   Phase 2: Separate Links - Categorize by type           ║
    ║   Phase 3: Download Resumes - Download PDF files         ║
    ║   Phase 4: Extract Data - Extract contact information    ║
    ║   Phase 5: Final Merge - Create comprehensive Excel file ║
    ╚═══════════════════════════════════════════════════════════╝
            """)
            
            # ========================
            # PHASE 1: SCRAPING
            # ========================
            print("\n" + "="*60)
            print("PHASE 1: SCRAPING DOCUMENT LINKS")
            print("="*60 + "\n")
            
            self.setup_driver(download_enabled=False)
            self.login()
            
            candidates = self.get_all_candidates()
            
            if not candidates:
                print("❌ No candidates found!")
                return
            
            start_index, end_index = self.get_processing_range(candidates)
            
            if start_index is None:
                return
            
            for idx in range(start_index, end_index):
                self.process_candidate(idx, candidates[idx].copy())
                time.sleep(2)
            
            self.save_data_to_csv()
            
            print(f"\n✓ Phase 1 Complete: Processed {len(self.extracted_data)} candidates")
            
            # Close browser after scraping
            self.driver.quit()
            
            # ========================
            # PHASE 2: SEPARATION
            # ========================
            if not self.process_csv_separation():
                print("❌ Failed to separate document links")
                return
            
            # ========================
            # PHASE 3: DOWNLOADS
            # ========================
            # Setup driver again with download enabled
            print("\nReopening browser for downloads...")
            self.setup_driver(download_enabled=True)
            
            if not self.process_downloads():
                print("❌ Failed to download resumes")
                return
            
            # Close browser after downloading
            self.driver.quit()
            
            # ========================
            # PHASE 4: EXTRACTION
            # ========================
            if not self.process_resume_extraction():
                print("❌ Failed to extract resume data")
                return
            
            # ========================
            # PHASE 5: FINAL MERGE
            # ========================
            if not self.process_final_merge():
                print("❌ Failed to merge final data")
                # Don't return here, still show final summary
            
            # ========================
            # FINAL SUMMARY
            # ========================
            print("\n" + "="*60)
            print("🎉 PIPELINE COMPLETE!")
            print("="*60)
            print(f"✓ Scraped {len(self.extracted_data)} candidates")
            print(f"✓ Separated document links by type")
            print(f"✓ Downloaded {self.total_downloaded} resumes")
            print(f"✓ Extracted data from {len(pd.read_excel(EXCEL_OUTPUT))} resumes")
            if os.path.exists(FINAL_MATCHED_EXCEL):
                print(f"✓ Created final merged file with {len(pd.read_excel(FINAL_MATCHED_EXCEL))} records")
            print(f"\n📁 All files saved in: {os.path.abspath(MASTER_FOLDER)}")
            print(f"📊 Final Merged Excel: {os.path.abspath(FINAL_MATCHED_EXCEL)}")
            print("="*60 + "\n")
            
        except Exception as e:
            print(f"\n✗ Error: {e}")
            import traceback
            traceback.print_exc()
        
        finally:
            if self.driver:
                input("\nPress ENTER to exit...")
                self.driver.quit()


if __name__ == "__main__":
    pipeline = AICTECompletePipeline()
    pipeline.run()

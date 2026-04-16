"""
AICTE Download Pipeline (Scrape, Separate, Download)


Phases:
1. Scrape Interactive - Extract document links from AICTE portal
2. Separate Document Links - Categorize documents by type
3. Download Resumes - Download all resume PDFs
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
from urllib.parse import urlparse

# ===========================
# CONFIGURATION
# ===========================

PORTAL_URL = "https://internship.aicte-india.org/module_corporate/interview_management.php"
MASTER_FOLDER = "candidate_documents"
RESUMES_FOLDER = os.path.join(MASTER_FOLDER, "resumes")
LOGIN_WAIT_TIME = 90
PAGE_LOAD_WAIT = 10
DOWNLOAD_WAIT_TIME = 5

# CSV Files
CSV_DOCUMENT_LINKS = os.path.join(
    MASTER_FOLDER, "candidates_with_document_links.csv")
CSV_SEPARATED_LINKS = os.path.join(
    MASTER_FOLDER, "candidates_with_separated_document_links.csv")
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

# ===========================
# AICTE DOWNLOAD PIPELINE
# ===========================


class AICTEDownloadPipeline:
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
            table = self.wait.until(
                EC.presence_of_element_located((By.ID, "example")))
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
                    view_cv_btn = cells[4].find_element(
                        By.CLASS_NAME, "studentProfileViewBtn")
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
                start_row = int(
                    input(f"\nEnter the row number to start from (1-{total_rows}): "))

                if start_row < 1 or start_row > total_rows:
                    print(
                        f"❌ Invalid row number! Please enter a number between 1 and {total_rows}")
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
                confirmation = input(
                    "\nStart extraction from this row? (yes/no): ").strip().lower()

                if confirmation in ['yes', 'y']:
                    # Get Stop Row
                    stop_input = input(
                        f"\nEnter the row number to stop at details (Start: {start_row}, Max: {total_rows}) [Press Enter for End]: ").strip()

                    if not stop_input:
                        end_row = total_rows
                    else:
                        end_row = int(stop_input)

                    if end_row < start_row or end_row > total_rows:
                        print(
                            f"❌ Invalid stop row! Must be between {start_row} and {total_rows}")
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

                    print(
                        f"\n✓ Starting extraction from row {start_row} to {end_row}...\n")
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
        print(
            f"\n--- Processing Candidate {row_index + 1}: {candidate_info['name']} ---")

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
            view_cv_btn = cells[4].find_element(
                By.CLASS_NAME, "studentProfileViewBtn")
            self.driver.execute_script(
                "arguments[0].scrollIntoView({block: 'center'});", view_cv_btn)
            time.sleep(0.5)
            self.driver.execute_script("arguments[0].click();", view_cv_btn)
            print("  Clicked 'View CV' button")
            time.sleep(2)

            # Wait for first modal
            self.wait.until(EC.presence_of_element_located(
                (By.CLASS_NAME, "modal")))
            print("  First popup opened")

            # Click "View uploaded documents"
            try:
                view_docs_btn = self.wait.until(
                    EC.element_to_be_clickable((By.XPATH,
                                                "//button[contains(text(), 'View uploaded documents') or contains(text(), 'View Uploaded Documents')]"))
                )
                self.driver.execute_script(
                    "arguments[0].click();", view_docs_btn)
                print("  Clicked 'View Uploaded Documents' button")
                time.sleep(2)

                # Extract document links
                doc_links = self.driver.find_elements(
                    By.XPATH, "//a[contains(@href, '.pdf')]")

                if not doc_links:
                    doc_links = self.driver.find_elements(
                        By.XPATH, "//div[contains(@class, 'modal')]//a[@href]")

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
            candidate_info['document_links'] = " | ".join(
                document_links) if document_links else "No documents"
            candidate_info['document_count'] = len(document_links)
            self.extracted_data.append(candidate_info)

            print(f"  ✓ Collected {len(document_links)} document links")

        except Exception as e:
            print(f"  ✗ Error: {e}")
            self.close_modals()
            candidate_info['document_links'] = " | ".join(
                document_links) if document_links else "Error"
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
                    close_btns = self.driver.find_elements(
                        By.CSS_SELECTOR, selector)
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
            fieldnames = ['name', 'location', 'date',
                          'student_uid', 'document_count', 'document_links']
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
            print(
                f"{doc_type.replace('_', ' ').title():20s}: {count:3d} ({percentage:5.1f}%)")
        print(f"{'='*60}\n")

        return True

    # ========================================
    # PHASE 3: DOWNLOAD RESUMES
    # ========================================

    def download_candidate_documents(self, candidate_row):
        """Download all documents for a single candidate into a unique folder"""
        try:
            # 1. Determine Unique ID
            student_uid = candidate_row.get('student_uid')
            if not student_uid:
                # Fallback if UID logic fails or is missing
                safe_name = re.sub(
                    r'[<>:"/\\|?*]', '', candidate_row.get('name', 'unknown')).replace(' ', '_')
                student_uid = f"{safe_name}_{int(time.time())}"

            # 2. Create Candidate Folder
            candidate_folder = os.path.join(MASTER_FOLDER, student_uid)
            abs_candidate_folder = os.path.abspath(candidate_folder)

            if not os.path.exists(abs_candidate_folder):
                os.makedirs(abs_candidate_folder, exist_ok=True)

            # 3. Set Download Behavior dynamically
            try:
                self.driver.execute_cdp_cmd("Page.setDownloadBehavior", {
                    "behavior": "allow",
                    "downloadPath": abs_candidate_folder
                })
            except Exception as e:
                print(f"  ⚠ Failed to set download path: {e}")
                return False

            # 4. Collect all links to download
            links_to_download = []

            # Standard columns
            doc_cols = ['resume_link', 'transcript_link', 'government_id_link', 'marksheet_link',
                        'certificate_link', 'photo_link', 'signature_link']

            for col in doc_cols:
                val = candidate_row.get(col)
                if val:
                    # Handle pipe-separated multiple files
                    urls = val.split('|')
                    for u in urls:
                        u = u.strip()
                        if u:
                            links_to_download.append(u)

            # Other documents
            other_val = candidate_row.get('other_documents')
            if other_val:
                urls = other_val.split('|')
                for u in urls:
                    u = u.strip()
                    if u:
                        links_to_download.append(u)

            # Deduplicate
            links_to_download = list(set(links_to_download))

            if not links_to_download:
                print(
                    f"  [SKIP] {candidate_row.get('name')} - No document links found")
                return True  # Not a failure, just empty

            print(
                f"  [PROCESSING] {candidate_row.get('name')} (ID: {student_uid})")
            print(f"  Target Folder: {abs_candidate_folder}")
            print(f"  Found {len(links_to_download)} files to download")

            success_count = 0

            # 5. Download Loop
            for url in links_to_download:
                try:
                    # Check if file already exists (heuristic based on filename in URL)
                    # Since we don't know the exact server filename, we skip this check or just overwrite
                    # For now, let's just download.

                    self.driver.get(url)
                    time.sleep(3)  # Wait for start

                    # Wait for download to finish (simple check: no .crdownload files)
                    start_time = time.time()
                    while time.time() - start_time < DOWNLOAD_WAIT_TIME:
                        if any(f.endswith('.crdownload') for f in os.listdir(abs_candidate_folder)):
                            time.sleep(1)
                        else:
                            break

                    success_count += 1

                except Exception as e:
                    print(f"    ✗ Failed to download {url}: {e}")

            # Verify results
            downloaded_files = os.listdir(abs_candidate_folder)
            if downloaded_files:
                print(f"  [OK] Downloaded {len(downloaded_files)} files")
                self.total_downloaded += len(downloaded_files)
                return True
            else:
                print(f"  [WARN] No files found in folder after attempts")
                return False

        except Exception as e:
            print(f"  [ERROR] {candidate_row.get('name')} - {str(e)}")
            self.failed_downloads.append({
                'name': candidate_row.get('name'),
                'reason': str(e),
                'uid': student_uid
            })
            return False

    def process_downloads(self):
        """Download all documents"""
        print(f"\n{'='*60}")
        print("PHASE 3: DOWNLOADING ALL DOCUMENTS")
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

            self.download_candidate_documents(candidate)

            time.sleep(0.5)

        print(f"\n{'='*60}")
        print(f"DOWNLOAD COMPLETE!")
        print(f"{'='*60}")
        print(f"Total candidates processed: {total_candidates}")
        print(f"Total files downloaded: {self.total_downloaded}")
        print(f"Failed candidates: {len(self.failed_downloads)}")
        print(f"{'='*60}")

        if self.failed_downloads:
            with open(FAILED_DOWNLOADS_LOG, 'w', newline='', encoding='utf-8') as f:
                if self.failed_downloads:
                    fieldnames = self.failed_downloads[0].keys()
                    writer = csv.DictWriter(f, fieldnames=fieldnames)
                    writer.writeheader()
                    writer.writerows(self.failed_downloads)
            print(f"\nFailed downloads log saved to: {FAILED_DOWNLOADS_LOG}")

        print(
            f"\nAll documents saved in subfolders of: {os.path.abspath(MASTER_FOLDER)}")
        return True

    # ========================================
    # MAIN EXECUTION
    # ========================================

    def run(self):
        """Main execution flow for the download pipeline"""
        try:
            print("""
    ╔═══════════════════════════════════════════════════════════╗
    ║   AICTE DOWNLOAD PIPELINE (Scrape, Separate, Download)    ║
    ║                                                           ║
    ║   Phase 1: Scrape Interactive - Extract document links    ║
    ║   Phase 2: Separate Links - Categorize by type            ║
    ║   Phase 3: Download Docs - Download all files to folders  ║
    ╚═══════════════════════════════════════════════════════════╝
            """)

            # Menu Selection
            print("\nSelect Starting Phase:")
            print("1. Phase 1: Scrape Interactive")
            print("2. Phase 2: Separate Document Links")
            print("3. Phase 3: Download Documents")

            choice = input("\nEnter start phase (1-3) [Default: 1]: ").strip()
            start_phase = 1
            if choice == '2':
                start_phase = 2
            elif choice == '3':
                start_phase = 3

            print(f"\nStarting from Phase {start_phase}...")

            # ========================
            # PHASE 1: SCRAPING
            # ========================
            if start_phase <= 1:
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

                    # Auto-save every 50 records
                    if len(self.extracted_data) > 0 and len(self.extracted_data) % 50 == 0:
                        print(
                            f"\n[AUTOSAVE] Saving progress ({len(self.extracted_data)} candidates)...")
                        self.save_data_to_csv()

                    time.sleep(2)

                self.save_data_to_csv()

                print(
                    f"\n✓ Phase 1 Complete: Processed {len(self.extracted_data)} candidates")

                # Close browser after scraping
                self.driver.quit()

            # ========================
            # PHASE 2: SEPARATION
            # ========================
            if start_phase <= 2:
                if not self.process_csv_separation():
                    print("❌ Failed to separate document links")
                    # If starting from phase 1 or 2 and formatting fails, we might want to stop.
                    # But if the user just wants to proceed or see errors, we can continue or return.
                    # Best to return on error.
                    return

            # ========================
            # PHASE 3: DOWNLOADS
            # ========================
            if start_phase <= 3:
                # Setup driver again with download enabled
                print("\nReopening browser for downloads...")
                # Note: We enable default download settings, but specific paths will be set dynamically per candidate
                self.setup_driver(download_enabled=True)

                if not self.process_downloads():
                    print("❌ Failed to download documents")
                    return

                # Close browser after downloading
                self.driver.quit()

            # ========================
            # FINAL SUMMARY
            # ========================
            print("\n" + "="*60)
            print("🎉 PIPELINE COMPLETE!")
            print("="*60)
            print(f"✓ Scraped {len(self.extracted_data)} candidates")
            print(f"✓ Separated document links by type")
            print(f"✓ Downloaded {self.total_downloaded} total files")
            print(f"\n📁 All files saved in: {os.path.abspath(MASTER_FOLDER)}")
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
    pipeline = AICTEDownloadPipeline()
    pipeline.run()

import requests
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.action_chains import ActionChains
from selenium_stealth import stealth
import time
import os
from datetime import datetime
import urllib.parse

class CoStarCCRSIScraper:
    def __init__(self):
        self.base_url = "https://www.costargroup.com/ccrsi?page=1"
        self.download_folder = "./downloads"
        
        # Create download folder if it doesn't exist
        os.makedirs(self.download_folder, exist_ok=True)
        print(f"Download folder: {os.path.abspath(self.download_folder)}")

    def setup_driver(self):
        """Setup Chrome driver with stealth mode to bypass anti-bot measures"""
        try:
            options = Options()
            
            # Basic options
            options.add_argument("--no-sandbox")
            options.add_argument("--disable-dev-shm-usage")
            options.add_argument("--disable-gpu")
            options.add_argument("--window-size=1920,1080")
            options.add_argument("--disable-blink-features=AutomationControlled")
            options.add_experimental_option("excludeSwitches", ["enable-automation"])
            options.add_experimental_option('useAutomationExtension', False)
            options.add_argument("--disable-extensions")
            options.add_argument("--disable-plugins")
            options.add_argument("--disable-images")  # Faster loading
            
            # For headless mode (comment out if you want to see the browser)
            options.add_argument("--headless")
            
            # Download preferences
            prefs = {
                "download.default_directory": os.path.abspath(self.download_folder),
                "download.prompt_for_download": False,
                "download.directory_upgrade": True,
                "safebrowsing.enabled": True,
                "profile.default_content_settings.popups": 0,
                "profile.default_content_setting_values.automatic_downloads": 1
            }
            options.add_experimental_option("prefs", prefs)
            
            # Create Chrome driver
            driver = webdriver.Chrome(options=options)
            
            # Apply stealth mode
            stealth(driver,
                languages=["en-US", "en"],
                vendor="Google Inc.",
                platform="Win32",
                webgl_vendor="Intel Inc.",
                renderer="Intel Iris OpenGL Engine",
                fix_hairline=True,
            )
            
            # Additional stealth measures
            driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
            
            print("✓ Stealth Chrome driver setup successful")
            return driver
            
        except Exception as e:
            print(f"Error setting up stealth Chrome driver: {e}")
            print("Make sure you have installed: pip install selenium-stealth")
            return None

    def download_file_direct(self, url):
        """Download file directly via HTTP request"""
        try:
            print(f"Downloading file directly from: {url}")
            
            # Add headers to mimic a browser request
            headers = {
                'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36',
                'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,image/webp,*/*;q=0.8',
                'Accept-Language': 'en-US,en;q=0.5',
                'Accept-Encoding': 'gzip, deflate',
                'Connection': 'keep-alive',
                'Upgrade-Insecure-Requests': '1',
            }
            
            response = requests.get(url, stream=True, headers=headers, timeout=60)
            response.raise_for_status()
            
            # Extract filename from URL or use default
            filename = url.split('/')[-1]
            # URL decode the filename
            filename = urllib.parse.unquote(filename)
            
            if not filename.endswith('.xlsx'):
                # Create filename with current date
                current_date = datetime.now().strftime("%Y%m%d")
                filename = f"CCRSI_Release_{current_date}.xlsx"
            
            filepath = os.path.join(self.download_folder, filename)
            
            # Download with progress
            total_size = int(response.headers.get('content-length', 0))
            downloaded_size = 0
            
            with open(filepath, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)
                        downloaded_size += len(chunk)
                        if total_size > 0:
                            progress = (downloaded_size / total_size) * 100
                            print(f"\rDownload progress: {progress:.1f}%", end='', flush=True)
            
            print(f"\n✓ File downloaded successfully: {filepath}")
            print(f"File size: {os.path.getsize(filepath):,} bytes")
            return filepath
            
        except Exception as e:
            print(f"✗ Error downloading file: {e}")
            return None

    def find_and_download_excel_file(self):
        """Navigate to CoStar website and download the latest CCRSI Excel file"""
        driver = self.setup_driver()
        if not driver:
            return None
            
        try:
            print(f"🌐 Navigating to {self.base_url}")
            driver.get(self.base_url)
            
            # Wait for page to load completely
            print("⏳ Waiting for page to load...")
            WebDriverWait(driver, 30).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            
            # Additional wait for dynamic content and JavaScript
            print("⏳ Waiting for dynamic content to load...")
            time.sleep(15)  # Longer wait for dynamic content
            
            # Try to trigger any lazy loading by scrolling
            print("📜 Scrolling to trigger content loading...")
            driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(5)
            driver.execute_script("window.scrollTo(0, 0);")
            time.sleep(5)
            
            # Check if page loaded properly
            page_title = driver.title
            current_url = driver.current_url
            print(f"📄 Page title: {page_title}")
            print(f"🔗 Current URL: {current_url}")
            
            # Check for any blocking messages
            page_source = driver.page_source
            if "cloudflare" in page_source.lower():
                print("⚠️ Detected Cloudflare protection - waiting longer...")
                time.sleep(10)
            
            print("🔍 Looking for Excel file link...")
            
            # Wait specifically for links to appear
            try:
                WebDriverWait(driver, 30).until(
                    EC.presence_of_element_located((By.TAG_NAME, "a"))
                )
                print("✓ Links detected on page")
            except:
                print("⚠️ No links found after waiting")
            
            # Find the Excel link using multiple strategies
            excel_link = None
            
            # Strategy 1: Wait for and find any xlsx links
            try:
                print("🎯 Strategy 1: Looking for .xlsx links...")
                excel_link = WebDriverWait(driver, 20).until(
                    EC.presence_of_element_located((By.XPATH, "//a[contains(@href, '.xlsx')]"))
                )
                print("✅ Found Excel link with Strategy 1")
            except Exception as e:
                print(f"❌ Strategy 1 failed: {e}")
            
            # Strategy 2: Look for CCRSI references
            if not excel_link:
                try:
                    print("🎯 Strategy 2: Looking for CCRSI references...")
                    ccrsi_links = driver.find_elements(By.XPATH, "//a[contains(@href, 'CCRSI') or contains(text(), 'CCRSI')]")
                    for link in ccrsi_links:
                        href = link.get_attribute("href")
                        if href and '.xlsx' in href:
                            excel_link = link
                            print("✅ Found CCRSI Excel link with Strategy 2")
                            break
                    if not excel_link:
                        print("❌ No Excel files found in CCRSI links")
                except Exception as e:
                    print(f"❌ Strategy 2 failed: {e}")
            
            # Strategy 3: JavaScript search
            if not excel_link:
                try:
                    print("🎯 Strategy 3: Using JavaScript to find links...")
                    js_script = """
                    var links = document.querySelectorAll('a[href*=".xlsx"]');
                    if (links.length > 0) {
                        return links[0];
                    }
                    return null;
                    """
                    excel_element = driver.execute_script(js_script)
                    if excel_element:
                        excel_link = excel_element
                        print("✅ Found Excel link with JavaScript")
                    else:
                        print("❌ No Excel links found with JavaScript")
                except Exception as e:
                    print(f"❌ Strategy 3 failed: {e}")
            
            if not excel_link:
                print("❌ Could not find Excel file link through web scraping")
                print("🔄 Trying direct download approach...")
                
                # Try direct download with common URL patterns
                direct_urls = [
                    "https://www.costargroup.com/sites/costargroup.com/files/2025-07-CCRSI/CCRSI%20Release%20-%20Jul2025.xlsx",
                    "https://www.costargroup.com/sites/costargroup.com/files/2025-08-CCRSI/CCRSI%20Release%20-%20Aug2025.xlsx",
                    "https://www.costargroup.com/sites/costargroup.com/files/2025-07-CCRSI/CCRSI_Jul2025.xlsx",
                ]
                
                for url in direct_urls:
                    print(f"🎯 Trying direct URL: {url}")
                    filename = self.download_file_direct(url)
                    if filename:
                        return filename
                
                print("❌ All download attempts failed")
                return None
            
            # Get information about the found link
            link_href = excel_link.get_attribute("href")
            link_text = excel_link.text.strip()
            print(f"🎯 Found Excel link: '{link_text}' -> {link_href}")
            
            # Check how many files are in download folder before action
            files_before = os.listdir(self.download_folder) if os.path.exists(self.download_folder) else []
            print(f"📁 Files in download folder before download: {len(files_before)}")
            
            # Try to download using multiple methods
            download_successful = False
            
            # Method 1: Try clicking the link
            if not download_successful:
                try:
                    print("🖱️ Method 1: Attempting to click the link...")
                    
                    # Human-like behavior: Move mouse around first
                    from selenium.webdriver.common.action_chains import ActionChains
                    actions = ActionChains(driver)
                    
                    # Close any overlays first
                    try:
                        # Try to close mobile menu if it exists
                        mobile_close_buttons = driver.find_elements(By.XPATH, "//button[contains(@class, 'close') or contains(@class, 'menu-close')]")
                        for button in mobile_close_buttons:
                            if button.is_displayed():
                                print("🔒 Closing mobile menu overlay...")
                                button.click()
                                time.sleep(2)
                                break
                    except:
                        pass
                    
                    # Scroll to element and click
                    driver.execute_script("arguments[0].scrollIntoView({behavior: 'smooth', block: 'center'});", excel_link)
                    time.sleep(3)
                    
                    # Try multiple click approaches
                    click_methods = [
                        ("Regular click", lambda: excel_link.click()),
                        ("JavaScript click", lambda: driver.execute_script("arguments[0].click();", excel_link)),
                        ("ActionChains click", lambda: ActionChains(driver).move_to_element(excel_link).click().perform()),
                    ]
                    
                    for method_name, click_func in click_methods:
                        try:
                            print(f"   🔄 Trying {method_name}...")
                            click_func()
                            print(f"   ✅ {method_name} successful")
                            download_successful = True
                            break
                        except Exception as e:
                            print(f"   ❌ {method_name} failed: {e}")
                            continue
                    
                except Exception as e:
                    print(f"❌ Clicking method failed: {e}")
            
            # Method 2: Direct download if clicking failed
            if not download_successful:
                print("🔄 Method 2: Attempting direct download...")
                full_url = link_href
                if not full_url.startswith('http'):
                    full_url = 'https://www.costargroup.com' + link_href
                
                filename = self.download_file_direct(full_url)
                if filename:
                    return filename
            
            # If we clicked successfully, wait for download
            if download_successful:
                print("⏳ Waiting for download to complete...")
                download_wait_time = 90  # Wait up to 90 seconds
                start_time = time.time()
                
                while time.time() - start_time < download_wait_time:
                    current_files = os.listdir(self.download_folder) if os.path.exists(self.download_folder) else []
                    
                    # Check for new files
                    new_files = [f for f in current_files if f not in files_before]
                    
                    # Check for completed downloads (not .crdownload files)
                    completed_downloads = [f for f in new_files if not f.endswith('.crdownload') and f.endswith('.xlsx')]
                    
                    if completed_downloads:
                        downloaded_file = os.path.join(self.download_folder, completed_downloads[0])
                        print(f"✅ Download completed: {downloaded_file}")
                        print(f"📊 File size: {os.path.getsize(downloaded_file):,} bytes")
                        return downloaded_file
                    
                    # Show progress
                    elapsed = int(time.time() - start_time)
                    if elapsed % 15 == 0 and elapsed > 0:
                        print(f"⏳ Still waiting... ({elapsed}s elapsed)")
                    
                    time.sleep(3)
                
                print("⏰ Download timeout reached")
            
            return None
            
        except Exception as e:
            print(f"❌ Error during web scraping: {e}")
            import traceback
            print(traceback.format_exc())
            return None
        finally:
            # Keep browser open a bit longer for download to complete
            time.sleep(5)
            try:
                driver.quit()
            except:
                pass  # Ignore quit errors

    def run(self):
        """Main execution method - download only"""
        print("🚀 Starting CoStar CCRSI Excel file download...")
        print("=" * 60)
        
        # Download the Excel file
        excel_file = self.find_and_download_excel_file()
        
        if excel_file:
            print("=" * 60)
            print("🎉 SUCCESS!")
            print(f"📁 Downloaded file: {excel_file}")
            print(f"📊 File size: {os.path.getsize(excel_file):,} bytes")
            print("=" * 60)
            print("📝 Next steps:")
            print("   1. Use the downloaded Excel file for data mapping")
            print("   2. Run your separate mapping script")
            print("=" * 60)
            return excel_file
        else:
            print("=" * 60)
            print("❌ FAILED!")
            print("Could not download the Excel file")
            print("=" * 60)
            return None

if __name__ == "__main__":
    scraper = CoStarCCRSIScraper()
    result = scraper.run()
    
    if result:
        print(f"\n✅ Script completed successfully!")
        print(f"📁 File ready for mapping: {result}")
    else:
        print(f"\n❌ Script failed to download file")
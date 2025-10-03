#!/usr/bin/env python3
"""
VFF Data Downloader - Automated download of Norwegian institutional customer data

USAGE:
    python main.py

CONFIGURATION:
    Edit the settings in the VFFDownloader class (lines 30-42):

    HEADLESS = False              # Set to True for headless mode (no browser window)
    DOWNLOAD_DIRECTORY = "downloads"
    TIMEOUT = 30                  # Seconds to wait for page load/download
    URL = "https://vff.no/siste-m%C3%A5ned"
    SECTION_FILTER = "Hovedtall"  # Only download from this section
    SEARCH_KEYWORDS = [...]       # Keywords to identify the file

REQUIREMENTS:
    pip install undetected-chromedriver selenium

FEATURES:
    - Universal search: Works even when website is updated
    - Multiple fallback methods for finding download links
    - Section filtering: Only downloads from specified section
    - Chrome version auto-detection
    - Configurable headless mode
"""

import os
import sys
import time
import json
import winreg
from pathlib import Path
from typing import Optional, Tuple

try:
    import undetected_chromedriver as uc
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.common.exceptions import TimeoutException, NoSuchElementException
    print("[OK] Selenium and undetected-chromedriver loaded successfully")
except ImportError as e:
    print("[ERROR] Required libraries not installed")
    print("Please run: pip install undetected-chromedriver selenium")
    sys.exit(1)


class VFFDownloader:
    """Automated downloader for VFF Norwegian institutional customer data"""

    # ========== CONFIGURATION SECTION ==========
    # Edit these settings to customize the downloader behavior

    HEADLESS = True  # Set to True to run browser in background (no window)
    DOWNLOAD_DIRECTORY = "downloads"  # Where to save downloaded files
    TIMEOUT = 30  # Timeout in seconds for page loading and downloads
    URL = "https://vff.no/siste-m%C3%A5ned"  # VFF latest month data URL
    SECTION_FILTER = "Hovedtall"  # Only download from this section (set to None to disable)
    SEARCH_KEYWORDS = [  # Keywords to identify the institutional customer file
        "institusjonskunder",
        "institutional customers",
        "norske institusjonskunder"
    ]

    # ===========================================

    def __init__(self):
        self.config = {
            "headless": self.HEADLESS,
            "download_directory": self.DOWNLOAD_DIRECTORY,
            "timeout": self.TIMEOUT,
            "url": self.URL,
            "section_filter": self.SECTION_FILTER,
            "search_keywords": self.SEARCH_KEYWORDS
        }
        self.driver = None
        self.download_dir = os.path.abspath(self.config.get('download_directory', 'downloads'))

        print("\n" + "=" * 70)
        print("CONFIGURATION")
        print("=" * 70)
        print(f"Headless mode: {self.config['headless']}")
        print(f"Download directory: {self.download_dir}")
        print(f"Timeout: {self.config['timeout']}s")
        print(f"URL: {self.config['url']}")
        print(f"Section filter: {self.config['section_filter']}")
        print(f"Search keywords: {', '.join(self.config['search_keywords'])}")
        print("=" * 70)

    def _detect_chrome_version(self) -> Optional[str]:
        """Detect installed Chrome version from Windows registry."""
        try:
            # Try multiple registry paths
            registry_paths = [
                r"SOFTWARE\Google\Chrome\BLBeacon",
                r"SOFTWARE\Wow6432Node\Google\Chrome\BLBeacon",
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe"
            ]

            for path in registry_paths:
                try:
                    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_READ)
                    version, _ = winreg.QueryValueEx(key, "version")
                    winreg.CloseKey(key)
                    print(f"[OK] Detected Chrome version: {version}")
                    return version
                except FileNotFoundError:
                    continue
                except Exception:
                    continue

            # Try HKEY_LOCAL_MACHINE if HKEY_CURRENT_USER failed
            for path in registry_paths:
                try:
                    key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, path, 0, winreg.KEY_READ)
                    version, _ = winreg.QueryValueEx(key, "version")
                    winreg.CloseKey(key)
                    print(f"[OK] Detected Chrome version: {version}")
                    return version
                except FileNotFoundError:
                    continue
                except Exception:
                    continue

            print("[WARNING] Could not detect Chrome version from registry")
            return None

        except Exception as e:
            print(f"[WARNING] Error detecting Chrome version: {e}")
            return None

    def _setup_driver(self) -> uc.Chrome:
        """Setup undetected Chrome driver with configuration."""
        print("\n[SETUP] Initializing Chrome driver...")

        # Detect Chrome version
        chrome_version = self._detect_chrome_version()

        # Create download directory if it doesn't exist
        os.makedirs(self.download_dir, exist_ok=True)
        print(f"[INFO] Download directory: {self.download_dir}")

        # Setup Chrome options
        options = uc.ChromeOptions()

        # Headless mode configuration
        if self.config.get('headless', False):
            print("[INFO] Running in headless mode")
            options.add_argument('--headless=new')
        else:
            print("[INFO] Running in visible mode")

        # Additional options
        options.add_argument('--disable-blink-features=AutomationControlled')
        options.add_argument('--disable-dev-shm-usage')
        options.add_argument('--no-sandbox')
        options.add_argument('--disable-gpu')

        # Download preferences
        prefs = {
            "download.default_directory": self.download_dir,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
            "profile.default_content_settings.popups": 0,
        }
        options.add_experimental_option("prefs", prefs)

        # Initialize driver
        try:
            if chrome_version:
                major_version = int(chrome_version.split('.')[0])
                driver = uc.Chrome(options=options, version_main=major_version)
            else:
                driver = uc.Chrome(options=options)

            print("[OK] Chrome driver initialized successfully")
            return driver

        except Exception as e:
            print(f"[ERROR] Failed to initialize Chrome driver: {e}")
            raise

    def _wait_for_download(self, timeout: int = 60) -> Optional[str]:
        """Wait for download to complete and return the downloaded file path."""
        print("[INFO] Waiting for download to complete...")

        # Get initial files in download directory
        initial_files = set(os.listdir(self.download_dir))

        # Wait for new file to appear
        start_time = time.time()
        while time.time() - start_time < timeout:
            current_files = set(os.listdir(self.download_dir))
            new_files = current_files - initial_files

            # Check for completed downloads (not .crdownload or .tmp)
            for file in new_files:
                if not file.endswith(('.crdownload', '.tmp', '.part')):
                    file_path = os.path.join(self.download_dir, file)
                    print(f"[OK] Download completed: {file}")
                    return file_path

            time.sleep(1)

        print("[WARNING] Download timeout - file may still be downloading")
        return None

    def download_institutional_data(self) -> Tuple[bool, Optional[str]]:
        """
        Navigate to VFF website and download Norwegian institutional customer data.

        Returns:
            Tuple of (success: bool, file_path: Optional[str])
        """
        try:
            # Setup driver
            self.driver = self._setup_driver()

            # Navigate to the URL
            url = self.config.get('url', 'https://vff.no/siste-m%C3%A5ned')
            print(f"\n[NAVIGATE] Opening URL: {url}")
            self.driver.get(url)

            # Wait for page to load
            wait = WebDriverWait(self.driver, self.config.get('timeout', 30))
            print("[INFO] Waiting for page to load...")

            # Wait for body to be present
            wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            print("[OK] Page loaded")

            # Give the page extra time to render
            time.sleep(3)

            # Find the institutional customers download link - universal search
            search_keywords = self.config.get('search_keywords', [
                'institusjonskunder',
                'institutional customers',
                'norske institusjonskunder'
            ])
            section_filter = self.config.get('section_filter', 'Hovedtall')

            print(f"\n[SEARCH] Looking for institutional customer data...")
            print(f"[INFO] Keywords: {search_keywords}")
            print(f"[INFO] Section filter: '{section_filter}'")

            download_link = None
            download_url = None

            # First, check if we need to filter by section
            section_element = None
            if section_filter:
                print(f"\n[SECTION] Looking for '{section_filter}' section...")
                try:
                    # Find section header
                    section_headers = self.driver.find_elements(By.XPATH, f"//*[contains(text(), '{section_filter}')]")
                    if section_headers:
                        section_element = section_headers[0]
                        print(f"[FOUND] Section '{section_filter}' located")
                except Exception as e:
                    print(f"[WARNING] Could not locate section: {e}")

            # Method 1: Search Excel files with keywords in the specified section
            print("[METHOD 1] Searching Excel files with keywords in section...")
            try:
                # If section filter exists, search within that section's context
                if section_element:
                    # Get parent container of the section
                    try:
                        section_parent = section_element.find_element(By.XPATH, "./following-sibling::*")
                        links_in_section = section_parent.find_elements(By.TAG_NAME, "a")
                    except:
                        # Fallback: get all links after the section header
                        links_in_section = self.driver.find_elements(By.XPATH, f"//*[contains(text(), '{section_filter}')]/following::a")
                else:
                    links_in_section = self.driver.find_elements(By.TAG_NAME, "a")

                for link in links_in_section:
                    try:
                        href = link.get_attribute('href')
                        link_text = link.text.strip().lower()

                        if href and (href.endswith('.xlsx') or href.endswith('.xls')):
                            if any(keyword.lower() in link_text for keyword in search_keywords):
                                # If section filter specified, verify link is in correct section
                                if section_filter:
                                    # Check if this link appears after the section header
                                    try:
                                        location = link.location
                                        section_location = section_element.location
                                        # Simple check: link should be below the section header
                                        if location['y'] < section_location['y']:
                                            continue
                                    except:
                                        pass  # If location check fails, accept the link anyway

                                download_link = link
                                download_url = href
                                print(f"[FOUND] '{link.text.strip()}' -> {href}")
                                break
                    except:
                        continue
            except Exception as e:
                print(f"[WARNING] Method 1 failed: {e}")

            # Method 2: Search by URL pattern
            if not download_link:
                print("[METHOD 2] Searching URLs with 'institusjon' pattern...")
                try:
                    all_links = self.driver.find_elements(By.TAG_NAME, "a")
                    for link in all_links:
                        try:
                            href = link.get_attribute('href')
                            if href and 'institusjon' in href.lower() and (href.endswith('.xlsx') or href.endswith('.xls')):
                                download_link = link
                                download_url = href
                                print(f"[FOUND] '{link.text.strip()}' -> {href}")
                                break
                        except:
                            continue
                except Exception as e:
                    print(f"[WARNING] Method 2 failed: {e}")

            # Method 3: XPath download attribute
            if not download_link:
                print("[METHOD 3] Using XPath for download links...")
                try:
                    xpath_queries = [
                        "//a[@download and contains(@href, '.xlsx')]",
                        "//a[contains(@href, 'institusjon') and contains(@href, '.xlsx')]"
                    ]
                    for xpath in xpath_queries:
                        try:
                            elements = self.driver.find_elements(By.XPATH, xpath)
                            for elem in elements:
                                text = elem.text.strip().lower()
                                href = elem.get_attribute('href')
                                if any(keyword.lower() in text for keyword in search_keywords) or 'institusjon' in href.lower():
                                    download_link = elem
                                    download_url = href
                                    print(f"[FOUND] '{elem.text.strip()}' -> {href}")
                                    break
                            if download_link:
                                break
                        except:
                            continue
                except Exception as e:
                    print(f"[WARNING] Method 3 failed: {e}")

            # Method 4: Partial text search
            if not download_link:
                print("[METHOD 4] Partial text matching...")
                for keyword in search_keywords:
                    try:
                        download_link = wait.until(
                            EC.element_to_be_clickable((By.PARTIAL_LINK_TEXT, keyword))
                        )
                        download_url = download_link.get_attribute('href')
                        print(f"[FOUND] Using keyword '{keyword}'")
                        break
                    except TimeoutException:
                        continue

            if not download_link:
                print("[ERROR] Could not find download link")
                screenshot_path = "error_screenshot.png"
                self.driver.save_screenshot(screenshot_path)
                print(f"[INFO] Screenshot saved: {screenshot_path}")
                print(f"[DEBUG] Page title: {self.driver.title}")
                print(f"[DEBUG] URL: {self.driver.current_url}")
                return False, None

            if not download_url:
                download_url = download_link.get_attribute('href')

            print(f"[INFO] Download URL: {download_url}")

            # Click the download link
            print("\n[DOWNLOAD] Clicking download link...")
            self.driver.execute_script("arguments[0].scrollIntoView(true);", download_link)
            time.sleep(1)
            download_link.click()

            # Wait for download to complete
            downloaded_file = self._wait_for_download(timeout=self.config.get('timeout', 30))

            if downloaded_file:
                print(f"\n[SUCCESS] File downloaded successfully: {downloaded_file}")
                return True, downloaded_file
            else:
                print("\n[WARNING] Download may not have completed")
                return False, None

        except Exception as e:
            print(f"\n[ERROR] Download failed: {e}")
            import traceback
            traceback.print_exc()
            return False, None

        finally:
            # Close the driver
            if self.driver:
                print("\n[CLEANUP] Closing browser...")
                time.sleep(2)  # Give time to see the result
                self.driver.quit()
                print("[OK] Browser closed")

    def run(self) -> bool:
        """Run the downloader."""
        print("=" * 70)
        print("VFF Norwegian Institutional Customer Data Downloader")
        print("=" * 70)

        success, file_path = self.download_institutional_data()

        if success and file_path:
            print("\n" + "=" * 70)
            print("DOWNLOAD COMPLETED SUCCESSFULLY")
            print("=" * 70)
            print(f"File location: {file_path}")
            return True
        else:
            print("\n" + "=" * 70)
            print("DOWNLOAD FAILED")
            print("=" * 70)
            return False


def main():
    """Main entry point."""
    downloader = VFFDownloader()
    success = downloader.run()
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()

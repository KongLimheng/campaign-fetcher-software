
import json
from pathlib import Path
import shutil
import sys
import subprocess
import importlib
import tempfile
import time
from datetime import datetime, timedelta
import threading
import json
from typing import Dict, List
import zipfile
import customtkinter as ctk
import os
import pystray
from PIL import Image, ImageDraw
import winshell
from win32com.client import Dispatch
import psutil
from packaging import version

# Global variable to control background state
BACKGROUND_MODE = False
TRAY_ICON = None
APP_INSTANCE = None
CURRENT_VERSION = "5.2.0"


def check_and_install_packages(package_list):
    """Check if packages are installed, install them if not"""
    for package in package_list:
        try:
            importlib.import_module(package)
            print(f"✓ '{package}' is already installed")
        except ImportError:
            print(f"✗ '{package}' not installed. Installing...")
            try:
                subprocess.check_call(
                    [sys.executable, "-m", "pip", "install", package])
                print(f"✓ Successfully installed '{package}'")
            except subprocess.CalledProcessError:
                print(f"✗ Failed to install '{package}'")


def create_tray_image():
    """Create a proper system tray icon"""
    try:
        # Create a 64x64 image with transparency
        image = Image.new('RGBA', (64, 64), (0, 0, 0, 0))
        dc = ImageDraw.Draw(image)

        # Draw a blue circle with a download icon
        dc.ellipse([8, 8, 56, 56], fill='#0078d7', outline='#005a9e', width=2)

        # Draw download arrow
        dc.polygon([(32, 20), (28, 28), (36, 28)], fill='white')  # Arrow head
        dc.rectangle([30, 28, 34, 44], fill='white')  # Arrow body

        return image
    except Exception as e:
        print(f"Error creating tray image: {e}")
        # Fallback: simple colored square
        image = Image.new('RGB', (64, 64), '#0078d7')
        return image


def show_window(icon, item):
    """Show the main application window"""
    global BACKGROUND_MODE, APP_INSTANCE
    BACKGROUND_MODE = False

    if APP_INSTANCE and APP_INSTANCE.app:
        APP_INSTANCE.app.deiconify()
        APP_INSTANCE.app.lift()
        APP_INSTANCE.app.focus_force()

    if icon:
        try:
            icon.visible = False
            icon.stop()
        except:
            pass


def run_now_tray(icon=None, item=None):
    """Run data fetch from system tray"""
    global APP_INSTANCE
    if APP_INSTANCE:
        APP_INSTANCE.log_message("⚡ Manual execution from system tray", "info")
        thread = threading.Thread(target=fetch_and_process_data,
                                  args=(APP_INSTANCE.get_schedule_config(),
                                        APP_INSTANCE.ui_callback),
                                  daemon=True)
        thread.start()


def exit_app(icon=None, item=None):
    """Exit the application"""
    global TRAY_ICON, APP_INSTANCE
    print("Exiting application...")

    if APP_INSTANCE:
        if APP_INSTANCE.is_running:
            APP_INSTANCE.stop_scheduler()
        if APP_INSTANCE.background_mode:
            APP_INSTANCE.stop_background_operation()
        APP_INSTANCE.save_config()
        if APP_INSTANCE.app:
            APP_INSTANCE.app.quit()
            APP_INSTANCE.app.destroy()

    if TRAY_ICON:
        TRAY_ICON.visible = False
        TRAY_ICON.stop()

    os._exit(0)


def run_in_background():
    """Run the application in background mode"""
    global BACKGROUND_MODE, TRAY_ICON, APP_INSTANCE

    BACKGROUND_MODE = True
    print("Running in background mode...")

    # Start background scheduler
    background_scheduler = BackgroundScheduler()
    background_scheduler.start()

    # Create system tray icon
    try:
        image = create_tray_image()

        # Create menu
        menu = pystray.Menu(
            pystray.MenuItem("Show Window", show_window),
            pystray.MenuItem("Run Now", run_now_tray),
            pystray.MenuItem("Exit", exit_app)
        )

        # Create and run tray icon
        TRAY_ICON = pystray.Icon(
            "campaign_fetcher", image, "Campaign Data Fetcher", menu)

        print("Application minimized to system tray")
        print("Right-click the tray icon to control the application")

        # Run the tray icon
        TRAY_ICON.run()

    except Exception as e:
        print(f"Failed to create system tray icon: {e}")
        print("Running in console background mode...")
        try:
            while BACKGROUND_MODE:
                time.sleep(60)
        except KeyboardInterrupt:
            print("Background operation stopped")


def create_startup_shortcut():
    """Create startup shortcut for the application"""
    try:
        startup_folder = winshell.startup()
        shortcut_path = os.path.join(startup_folder, "Campaign Fetcher.lnk")

        target_path = sys.executable
        if getattr(sys, 'frozen', False):
            # Running as compiled executable
            target_path = sys.executable
        else:
            # Running as script
            target_path = sys.executable
            script_path = os.path.abspath(__file__)

        shell = Dispatch('WScript.Shell')
        shortcut = shell.CreateShortCut(shortcut_path)
        shortcut.Targetpath = target_path
        if not getattr(sys, 'frozen', False):
            shortcut.Arguments = f'"{script_path}" --background'
        else:
            shortcut.Arguments = '--background'
        shortcut.WorkingDirectory = os.path.dirname(target_path)
        shortcut.IconLocation = target_path
        shortcut.Description = "Campaign Data Fetcher"
        shortcut.save()

        print("✓ Startup shortcut created")
        return True
    except Exception as e:
        print(f"✗ Failed to create startup shortcut: {e}")
        return False


def remove_startup_shortcut():
    """Remove startup shortcut"""
    try:
        startup_folder = winshell.startup()
        shortcut_path = os.path.join(startup_folder, "Campaign Fetcher.lnk")
        if os.path.exists(shortcut_path):
            os.remove(shortcut_path)
        print("✓ Startup shortcut removed")
        return True
    except Exception as e:
        print(f"✗ Failed to remove startup shortcut: {e}")
        return False


def is_already_running():
    """Check if another instance is already running"""
    current_pid = os.getpid()
    current_name = os.path.basename(sys.executable if getattr(
        sys, 'frozen', False) else sys.argv[0])

    print(current_pid)
    for process in psutil.process_iter(['pid', 'name', 'cmdline']):
        try:
            if process.info['pid'] == current_pid:
                continue

            # Check process name
            if (process.info['name'] and
                    current_name.lower() in process.info['name'].lower()):
                return process.info['pid']

            # Check command line for Python scripts
            if (process.info['cmdline'] and
                len(process.info['cmdline']) > 1 and
                'python' in process.info['cmdline'][0].lower() and
                    any('scheduler' in arg.lower() for arg in process.info['cmdline'])):
                return process.info['pid']

        except (psutil.NoSuchProcess, psutil.AccessDenied, AttributeError):
            continue

    return None


def bring_to_front():
    """Try to bring the existing application window to front"""
    try:
        # Try different methods to find and activate the existing window
        import win32gui
        import win32con

        def enum_windows_proc(hwnd, extra):
            if win32gui.IsWindowVisible(hwnd):
                window_text = win32gui.GetWindowText(hwnd)
                if "Campaign Data Fetcher" in window_text:
                    # Found the window, bring it to front
                    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
                    win32gui.SetForegroundWindow(hwnd)
                    win32gui.BringWindowToTop(hwnd)
                    return False  # Stop enumeration
            return True  # Continue enumeration

        # Enumerate all windows
        win32gui.EnumWindows(enum_windows_proc, None)
        return True

    except ImportError:
        # Fallback if win32gui is not available
        try:
            # Try using tasklist to find the process
            result = subprocess.run(
                ['tasklist', '/fi',
                    f'imagename eq {os.path.basename(sys.executable)}', '/fo', 'csv', '/nh'],
                capture_output=True, text=True
            )
            if result.returncode == 0 and len(result.stdout.strip()) > 0:
                print(
                    "⚠️ Another instance is running. Please switch to the existing window.")
                return True
        except:
            pass
    except Exception as e:
        print(f"Error bringing window to front: {e}")

    return False


class BackgroundScheduler:
    """Background scheduler that runs independently of the UI"""

    def __init__(self):
        self.is_running = False
        self.config = self.load_config()
        self.stats = {
            "total_runs": 0,
            "successful_runs": 0,
            "failed_runs": 0,
            "last_run": None
        }

        self._stop_event = threading.Event()
        self._scheduler_thread = None

    def load_config(self):
        """Load configuration from file"""
        try:
            with open("modern_scheduler_config.json", "r") as f:
                return json.load(f)
        except:
            # Return default config
            return {
                "schedule_type": "interval",
                "interval_seconds": 30,
                "api_url": "http://127.0.0.1:8000/api/v1/campaign/supabase",
                "api_token": "your-token-here"
            }

    def log_message(self, message):
        """Log message to file"""
        try:
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            log_entry = f"[{timestamp}] {message}\n"

            with open("background_scheduler.log", "a", encoding="utf-8") as f:
                f.write(log_entry)

            print(log_entry.strip())
        except Exception as e:
            print(f"Logging error: {e}")

    def start(self):
        """Start the background scheduler"""
        if self.is_running:
            return

        self.is_running = True
        self.log_message("🚀 Background scheduler started")

        # Start the scheduling thread
        self._scheduler_thread = threading.Thread(
            target=self._scheduler_loop, daemon=True)
        self._scheduler_thread.start()

    def stop(self):
        """Stop the background scheduler"""
        if not self.is_running:
            return

        self.is_running = False
        self._stop_event.set()
        self.log_message("🛑 Background scheduler stopped")

        # Wait for thread to finish (with timeout)
        if self._scheduler_thread and self._scheduler_thread.is_alive():
            self._scheduler_thread.join(timeout=5.0)

    def _scheduler_loop(self):
        """Main scheduler loop for background operation"""
        try:
            import schedule
        except ImportError:
            self.log_message("❌ Schedule package not available")
            return

        config = self.config
        schedule_type = config.get("schedule_type", "interval")

        # Clear existing schedule
        schedule.clear()

        # Configure based on schedule type
        if schedule_type == "interval":
            interval_seconds = config.get("interval_seconds", 30)

            def interval_task():
                if self.is_running:
                    self._execute_task()
                    # Reschedule for next interval
                    threading.Timer(interval_seconds, interval_task).start()

            # Start first execution
            if not self._stop_event.is_set():
                threading.Timer(0, interval_task).start()

        elif schedule_type == "daily":
            daily_time = config.get("daily_time", "09:00")
            schedule.every().day.at(daily_time).do(self._execute_task)

        elif schedule_type == "weekly":
            weekly_time = config.get("weekly_time", "09:00")
            weekly_days = config.get("weekly_days", [])

            day_mapping = {
                "Mon": schedule.every().monday,
                "Tue": schedule.every().tuesday,
                "Wed": schedule.every().wednesday,
                "Thu": schedule.every().thursday,
                "Fri": schedule.every().friday,
                "Sat": schedule.every().saturday,
                "Sun": schedule.every().sunday
            }

            for day in weekly_days:
                if day in day_mapping:
                    day_mapping[day].at(weekly_time).do(self._execute_task)

        elif schedule_type == "precision":
            precision_times = config.get("precision_times", ["09:00"])
            precision_days = config.get("precision_days", [])

            day_mapping = {
                "Mon": schedule.every().monday,
                "Tue": schedule.every().tuesday,
                "Wed": schedule.every().wednesday,
                "Thu": schedule.every().thursday,
                "Fri": schedule.every().friday,
                "Sat": schedule.every().saturday,
                "Sun": schedule.every().sunday
            }

            for day in precision_days:
                if day in day_mapping:
                    for time_str in precision_times:
                        try:
                            day_mapping[day].at(time_str).do(
                                self._execute_task)
                        except Exception as e:
                            self.log_message(
                                f"❌ Invalid time in precision scheduling: {time_str}")

        # Keep the scheduler running
        while self.is_running and schedule_type != "interval" and not self._stop_event.is_set():
            schedule.run_pending()
            time.sleep(1)

    def _execute_task(self):
        """Execute the data fetching task"""
        try:
            self.log_message("🔄 Background data fetch started")
            self.stats["total_runs"] += 1

            success = fetch_and_process_data(
                self.config, self._background_callback)

            if success:
                self.stats["successful_runs"] += 1
                self.log_message(
                    "✅ Background data fetch completed successfully")
            else:
                self.stats["failed_runs"] += 1
                self.log_message("❌ Background data fetch failed")

            self.stats["last_run"] = datetime.now()

        except Exception as e:
            self.stats["failed_runs"] += 1
            self.log_message(f"💥 Error in background task: {e}")

    def _background_callback(self, message, level="info"):
        """Callback for background task updates"""
        self.log_message(message)


def get_data(api_url, headers=None):
    """
    Fetch bot data from API
    """
    try:
        response = requests.get(
            f"{api_url}/campaign/supabase", headers=headers)
        response.raise_for_status()
        res = response.json()

        return res
    except requests.exceptions.RequestException as e:
        print(f"Error fetching data from API: {e}")
        return None


def update_campaign_status(api_url, cam_id, headers=None):
    try:
        response = requests.put(
            f"{api_url}/campaign/supabase/{cam_id}?status=in-progress", headers=headers)

        response.raise_for_status()
        return response.json()

    except requests.exceptions.RequestException as e:
        print(f"Error update data from API: {e}")
        return None


def create_folder_structure(bot_data: dict, ui_callback, apiurl, headers):
    """
    Create folder structure and JSON files based on bot data
    """

    if not bot_data:
        print("❌ No data to process")
        return False

    campaigns_data: List[Dict] = bot_data.get("data")

    if campaigns_data is None:
        print("📭 API returned no campaigns (data is null)")

        return False

    campaign_folder = Path(f"Campaign")
    campaign_folder.mkdir(exist_ok=True)

    campaigns_processed = 0
    accounts_processed = 0

    for cam in campaigns_data:
        bot_id = cam.get('id')
        bot_name = cam.get('name', 'Unnamed Bot')

        if not bot_id:
            continue

        res = update_campaign_status(
            api_url=apiurl, cam_id=bot_id, headers=headers)
        if not res:
            APP_INSTANCE.log_message(
                f"error update campaign {bot_id}", level='error')
            continue

        main_folder = campaign_folder / Path(f"{bot_id}")
        main_folder.mkdir(exist_ok=True)

        # bot_data_file = main_folder / "bot_data.json"
        # with open(bot_data_file, 'w', encoding='utf-8') as f:
        #     json.dump(cam, f, indent=2, ensure_ascii=False)

        accounts = cam.get('accounts', [])

        email_creative = cam.get("email_creative")
        if not accounts:
            campaigns_processed += 1
            continue

        for account in accounts:
            account_id = account.get('id')
            account_email = account.get('email', 'Unknown Email')

            if account_id:
                account_file = main_folder / f"{account_id}.json"

                if account_file.exists():
                    accounts_processed += 1
                    continue

                account_data = {
                    "account_id": account_id,
                    "email": account_email,
                    "status": account.get('status'),
                    "proxy": account.get('acc_proxy'),
                    "security_answer": account.get('security_answer'),
                    "id": bot_id,
                    "name": bot_name,
                    "scheduled_at": cam.get('scheduled_at'),
                    "subject": cam.get('subject'),
                    "content": email_creative.get("html_content", email_creative.get("text_content", "")),
                    "recipients": account.get('recipients', []),
                }

                with open(account_file, 'w', encoding='utf-8') as f:
                    json.dump(account_data, f, indent=2, ensure_ascii=False)
                accounts_processed += 1

        campaigns_processed += 1

    if ui_callback:
        ui_callback("=== Summary ===", "info")
        ui_callback(
            f"Completed at: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", "info")

    print("=" * 50)
    return True


def fetch_and_process_data(schedule_config=None, ui_callback=None):
    """
    Main function to fetch data and create folder structure
    """
    current_time = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    if ui_callback:
        ui_callback(f"🔄 Fetching data...", "info")

    API_URL = schedule_config.get(
        "api_url", "http://127.0.0.1:8000/api/v1")
    HEADERS = {
        "Authorization": f"Bearer {schedule_config.get('api_token', 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJzdWIiOiJhZG1pbkB6ZW5uby5jb20iLCJpYXQiOjE3NjAyNzgyMDMsInR5cGUiOiJhY2Nlc3NfdG9rZW4ifQ.hGKsH6xqMk7erEfgdGamJzd5H5X7vYzvb8xgkHE30JE')}",
        "Content-Type": "application/json"
    }

    data = get_data(API_URL, HEADERS)
    if data:
        if ui_callback:
            ui_callback("✅ Data fetched successfully", "success")

        if data.get('data') is None:
            message = "📭 No campaigns data available"
            if ui_callback:
                ui_callback(message, "warning")
        else:
            success = create_folder_structure(
                data, ui_callback, API_URL, HEADERS)
            if success:
                if ui_callback:
                    ui_callback("✅ Data processing completed", "success")
            else:
                if ui_callback:
                    ui_callback("⚠️ No data to process", "warning")
    else:
        if ui_callback:
            ui_callback("❌ Failed to fetch data", "error")

    return True


class UpdateManager:
    """Handles application updates and version management"""

    def __init__(self, app_instance):
        self.app = app_instance
        self.current_version = CURRENT_VERSION
        self.update_available = False
        self.latest_version = None
        self.release_notes = ""
        self.download_url = None
        self.release_assets = []

        # GitHub repository configuration
        self.repo_owner = "yourusername"  # Change to your GitHub username
        self.repo_name = "campaign-data-pro"  # Change to your repository name
        self.github_api_url = f"https://api.github.com/repos/{self.repo_owner}/{self.repo_name}/releases/latest"

    def check_for_updates(self, silent=False):
        """Check for available updates on GitHub Releases"""
        try:
            if not silent:
                self.app.log_message(
                    "🔍 Checking for updates on GitHub...", "info")

            # Make request to GitHub API
            headers = {
                "Accept": "application/vnd.github.v3+json",
                "User-Agent": "CampaignDataPro"
            }

            response = requests.get(
                self.github_api_url, headers=headers, timeout=15)

            if response.status_code == 200:
                release_data = response.json()
                self.latest_version = self.clean_version_tag(
                    release_data.get("tag_name", ""))
                self.release_notes = release_data.get(
                    "body", "No release notes available.")

                # Get download assets
                self.release_assets = release_data.get("assets", [])
                self.download_url = self.find_download_url()

                if self.is_newer_version(self.latest_version):
                    self.update_available = True
                    if not silent:
                        self.app.log_message(
                            f"🎉 New version {self.latest_version} available on GitHub!", "success")
                        self.app.show_update_dialog()
                    return True
                else:
                    if not silent:
                        self.app.log_message(
                            "✅ You have the latest version", "success")
                    return False

            elif response.status_code == 404:
                if not silent:
                    self.app.log_message(
                        "❌ Repository or release not found", "error")
                return False
            else:
                if not silent:
                    self.app.log_message(
                        f"❌ GitHub API error: {response.status_code}", "error")
                return False

        except requests.exceptions.Timeout:
            if not silent:
                self.app.log_message("❌ Update check timed out", "error")
            return False
        except Exception as e:
            if not silent:
                self.app.log_message(f"❌ Update check failed: {e}", "error")
            return False

    def clean_version_tag(self, tag):
        """Clean version tag from GitHub (remove 'v' prefix)"""
        if tag.startswith('v'):
            return tag[1:]
        return tag

    def find_download_url(self):
        """Find the appropriate download URL from release assets"""
        # Look for specific asset names
        preferred_patterns = [
            "CampaignDataPro",
            "campaign-data-pro",
            "windows",
            "setup",
            ".exe",
            ".zip"
        ]

        for asset in self.release_assets:
            asset_name = asset.get("name", "").lower()

            # Check if this is likely the main application file
            if any(pattern in asset_name for pattern in preferred_patterns):
                return asset.get("browser_download_url")

        # Fallback to first asset if no match found
        if self.release_assets:
            return self.release_assets[0].get("browser_download_url")

        return None

    def is_newer_version(self, version):
        """Compare version strings"""
        if not version:
            return False

        try:
            current_parts = list(map(int, self.current_version.split('.')))
            latest_parts = list(map(int, version.split('.')))

            # Compare major, minor, patch
            for i in range(max(len(current_parts), len(latest_parts))):
                current = current_parts[i] if i < len(current_parts) else 0
                latest = latest_parts[i] if i < len(latest_parts) else 0

                if latest > current:
                    return True
                elif latest < current:
                    return False

            return False
        except ValueError:
            # If version parsing fails, use string comparison
            return version > self.current_version

    def download_update(self):
        """Download the update package from GitHub"""
        try:
            if not self.download_url:
                self.app.log_message("❌ No download URL available", "error")
                return None

            self.app.log_message("📥 Downloading update from GitHub...", "info")

            # Create temp directory for download
            temp_dir = tempfile.mkdtemp()
            file_extension = ".zip" if ".zip" in self.download_url.lower() else ".exe"
            download_path = os.path.join(
                temp_dir, f"update_{self.latest_version}{file_extension}")

            # Download update package
            headers = {"User-Agent": "CampaignDataPro"}
            response = requests.get(
                self.download_url, headers=headers, stream=True, timeout=30)

            if response.status_code == 200:
                total_size = int(response.headers.get('content-length', 0))
                downloaded_size = 0

                with open(download_path, 'wb') as f:
                    for chunk in response.iter_content(chunk_size=8192):
                        if chunk:
                            f.write(chunk)
                            downloaded_size += len(chunk)

                            # Update progress if total size is known
                            if total_size > 0:
                                progress = (downloaded_size / total_size) * 100
                                self.app.update_download_progress(progress)

                self.app.log_message(
                    "✅ Update downloaded successfully", "success")
                return download_path
            else:
                self.app.log_message(
                    f"❌ Download failed: {response.status_code}", "error")
                return None

        except Exception as e:
            self.app.log_message(f"❌ Download failed: {e}", "error")
            return None

    def apply_update(self, update_path):
        """Apply the downloaded update"""
        try:
            self.app.log_message("🔄 Applying update...", "info")

            if update_path.endswith('.zip'):
                # Extract and apply ZIP update
                return self.apply_zip_update(update_path)
            else:
                # Assume it's an executable installer
                return self.run_installer(update_path)

        except Exception as e:
            self.app.log_message(f"❌ Update failed: {e}", "error")
            return False

    def apply_zip_update(self, update_path):
        """Apply update from ZIP file"""
        try:
            # Extract update package
            extract_dir = tempfile.mkdtemp()
            with zipfile.ZipFile(update_path, 'r') as zip_ref:
                zip_ref.extractall(extract_dir)

            # Get current executable path
            if getattr(sys, 'frozen', False):
                # Running as executable
                current_exe = sys.executable
                target_dir = os.path.dirname(current_exe)

                # Create update script
                update_script = self.create_update_script(
                    extract_dir, target_dir, current_exe)

                # Launch update script and exit
                subprocess.Popen([sys.executable, update_script])
                sys.exit(0)
            else:
                # Running as script - copy files
                script_dir = os.path.dirname(os.path.abspath(__file__))
                self.copy_update_files(extract_dir, script_dir)
                self.app.log_message(
                    "✅ Update applied successfully", "success")
                return True

        except Exception as e:
            self.app.log_message(f"❌ ZIP update failed: {e}", "error")
            return False

    def run_installer(self, installer_path):
        """Run executable installer"""
        try:
            self.app.log_message("🚀 Running installer...", "info")

            # Run the installer
            subprocess.Popen([installer_path], shell=True)

            # Close the application to allow installer to proceed
            self.app.log_message(
                "✅ Installer started. Application will close.", "success")
            time.sleep(2)
            sys.exit(0)

        except Exception as e:
            self.app.log_message(f"❌ Installer failed: {e}", "error")
            return False

    def create_update_script(self, extract_dir, target_dir, current_exe):
        """Create update script for executable updates"""
        update_script = os.path.join(tempfile.gettempdir(), "update_script.py")

        script_content = f'''
import os
import shutil
import time
import subprocess
import sys

def main():
    time.sleep(2)  # Wait for main app to close
    
    extract_dir = r"{extract_dir}"
    target_dir = r"{target_dir}"
    current_exe = r"{current_exe}"
    
    try:
        print("Starting update process...")
        
        # Copy all files from extract dir to target dir
        for root, dirs, files in os.walk(extract_dir):
            for file in files:
                src_path = os.path.join(root, file)
                rel_path = os.path.relpath(src_path, extract_dir)
                dst_path = os.path.join(target_dir, rel_path)
                
                # Create directory if needed
                os.makedirs(os.path.dirname(dst_path), exist_ok=True)
                
                # Copy file
                shutil.copy2(src_path, dst_path)
                print(f"Updated: {{rel_path}}")
        
        print("Update completed successfully!")
        
        # Cleanup
        shutil.rmtree(extract_dir)
        os.remove(r"{update_script}")
        
        # Restart application
        print("Restarting application...")
        subprocess.Popen([current_exe])
        
    except Exception as e:
        print(f"Update error: {{e}}")
        input("Press Enter to close...")

if __name__ == "__main__":
    main()
'''
        with open(update_script, 'w') as f:
            f.write(script_content)

        return update_script

    def copy_update_files(self, source_dir, target_dir):
        """Copy update files for script-based updates"""
        for root, dirs, files in os.walk(source_dir):
            for file in files:
                src_path = os.path.join(root, file)
                rel_path = os.path.relpath(src_path, source_dir)
                dst_path = os.path.join(target_dir, rel_path)

                # Create directory if needed
                os.makedirs(os.path.dirname(dst_path), exist_ok=True)

                # Copy file
                shutil.copy2(src_path, dst_path)


class ModernSchedulerUI:
    """Ultra-modern UI using CustomTkinter with background operation support"""

    def __init__(self):
        self.app = None
        self.scheduler_thread = None
        self.is_running = False
        self.background_mode = False
        self.stats = {
            "total_runs": 0,
            "successful_runs": 0,
            "failed_runs": 0,
            "start_time": None,
            "last_run": None
        }

        self.update_manager = UpdateManager(self)

        # Initialize UI element references to prevent AttributeError
        self.runs_label = None
        self.uptime_label = None
        self.success_label = None
        self.status_label = None
        self.total_runs_label = None
        self.successful_runs_label = None
        self.failed_runs_label = None
        self.success_rate_label = None
        self.last_run_label = None
        self.avg_duration_label = None
        self.next_execution_label = None

        global APP_INSTANCE
        APP_INSTANCE = self

    def create_modern_ui(self):
        """Create ultra-modern UI with CustomTkinter"""
        try:
            import customtkinter as ctk
        except ImportError:
            try:
                import customtkinter as ctk
            except ImportError:
                print("Failed to load CustomTkinter. Using console mode.")
                self.console_mode()
                return

        # Set appearance mode and color theme
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")

        # Create main window
        self.app = ctk.CTk()
        self.app.title("🚀 Campaign Data Pro")
        self.app.geometry("1000x800")
        self.app.minsize(900, 700)

        # Configure grid layout
        self.app.grid_rowconfigure(1, weight=1)
        self.app.grid_columnconfigure(0, weight=1)

        # Create header
        self.create_header()

        # Create main content area with tabs
        self.create_main_tabs()

        # Create status panel
        self.create_status_panel()

        # Load configuration
        self.load_config()

        # Start stats update
        self.update_stats_display()

        # Handle window close event
        self.app.protocol("WM_DELETE_WINDOW", self.on_closing)

        # Check if should start in background
        if self.background_mode:
            self.app.withdraw()  # Hide window
            self.start_background_operation()
        else:
            self.app.mainloop()

    def create_header(self):
        """Create modern header with stats and background controls"""
        header_frame = ctk.CTkFrame(self.app, corner_radius=0)
        header_frame.grid(row=0, column=0, sticky="ew", padx=0, pady=0)
        header_frame.grid_columnconfigure(1, weight=1)

        # App title and logo
        title_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        title_frame.grid(row=0, column=0, sticky="w", padx=20, pady=10)

        title_label = ctk.CTkLabel(
            title_frame,
            text=f"🎯 Campaign Data Pro v{CURRENT_VERSION}",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        title_label.pack(side="left", padx=(0, 10))

        # version_label = ctk.CTkLabel(
        #     title_frame,
        #     text=f"v{CURRENT_VERSION}",
        #     text_color="gray",
        #     font=ctk.CTkFont(size=12)
        # )
        # version_label.pack(side="left")

        # Update indicator
        self.update_indicator = ctk.CTkLabel(
            title_frame,
            text="",
            text_color="#27ae60",
            font=ctk.CTkFont(size=12, weight="bold")
        )
        self.update_indicator.pack(side="left", padx=(0, 10))

        # Live stats frame
        stats_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        stats_frame.grid(row=0, column=1, sticky="e", padx=20, pady=10)

        # Stats in a horizontal layout
        stats_data = [
            ("🕐 Uptime:", "uptime_label", "00:00:00"),
            ("📊 Total Runs:", "runs_label", "0"),
            ("✅ Success Rate:", "success_label", "100%"),
            ("⚡ Status:", "status_label", "Stopped")
        ]

        for i, (text, attr_name, default) in enumerate(stats_data):
            stat_frame = ctk.CTkFrame(stats_frame, fg_color="transparent")
            stat_frame.grid(row=0, column=i, padx=10)

            ctk.CTkLabel(
                stat_frame,
                text=text,
                text_color="gray",
                font=ctk.CTkFont(size=12)
            ).pack()

            label = ctk.CTkLabel(
                stat_frame,
                text=default,
                font=ctk.CTkFont(size=12, weight="bold")
            )
            label.pack()
            setattr(self, attr_name, label)

        # Background controls frame
        bg_frame = ctk.CTkFrame(header_frame, fg_color="transparent")
        bg_frame.grid(row=0, column=2, sticky="e", padx=20, pady=10)

        # Update check button
        self.update_btn = ctk.CTkButton(
            bg_frame,
            text="🔄 Check Updates",
            command=self.check_updates,
            width=120,
            height=30
        )
        self.update_btn.pack(side="right", padx=(10, 0))

        # Background mode button
        self.bg_button = ctk.CTkButton(
            bg_frame,
            text="🔄 Run in Background",
            command=self.toggle_background_mode,
            width=140,
            height=30
        )
        self.bg_button.pack(side="right", padx=(10, 0))

        # Startup checkbox
        self.startup_var = ctk.BooleanVar()
        self.startup_cb = ctk.CTkCheckBox(
            bg_frame,
            text="Start with Windows",
            variable=self.startup_var,
            command=self.toggle_startup
        )
        self.startup_cb.pack(side="right", padx=(10, 0))

        # Update startup checkbox state
        self.update_startup_checkbox()

    def create_main_tabs(self):
        """Create main tabview for different sections"""
        self.tabview = ctk.CTkTabview(self.app)
        self.tabview.grid(row=1, column=0, sticky="nsew", padx=20, pady=10)

        # Create tabs
        self.tabview.add("🎛️  Scheduler")
        self.tabview.add("⚙️  Settings")
        self.tabview.add("📊  Analytics")
        self.tabview.add("🔧  Background")
        self.tabview.add("🔄  Updates")  # New updates tab

        # Configure tab grids
        for tab_name in ["🎛️  Scheduler", "⚙️  Settings", "📊  Analytics", "🔧  Background", "🔄  Updates"]:
            self.tabview.tab(tab_name).grid_rowconfigure(0, weight=1)
            self.tabview.tab(tab_name).grid_columnconfigure(0, weight=1)

        # Create content for each tab
        self.create_scheduler_tab()
        self.create_settings_tab()
        self.create_analytics_tab()
        self.create_background_tab()
        self.create_updates_tab()

    def create_scheduler_tab(self):
        """Create scheduler tab with modern controls"""
        tab = self.tabview.tab("🎛️  Scheduler")

        # Main container with scrollbar
        main_frame = ctk.CTkScrollableFrame(tab)
        main_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        main_frame.grid_columnconfigure(0, weight=1)

        # Schedule Type Section
        type_section = ctk.CTkFrame(main_frame)
        type_section.grid(row=0, column=0, sticky="ew", pady=(0, 15))
        type_section.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            type_section,
            text="Schedule Type",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, sticky="w", padx=15, pady=(15, 10))

        self.schedule_type = ctk.StringVar(value="interval")

        schedule_types = [
            ("🕐 Interval-based", "interval"),
            ("📅 Daily", "daily"),
            ("📆 Weekly", "weekly"),
            ("🎯 Precision Timing", "precision")
        ]

        for i, (text, value) in enumerate(schedule_types):
            rb = ctk.CTkRadioButton(
                type_section,
                text=text,
                variable=self.schedule_type,
                value=value,
                command=self.on_schedule_type_change
            )
            rb.grid(row=1 + i//2, column=i % 2, sticky="w", padx=15, pady=5)

        # Interval Settings Section
        self.interval_section = ctk.CTkFrame(main_frame)
        self.interval_section.grid(row=1, column=0, sticky="ew", pady=(0, 15))
        self.interval_section.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            self.interval_section,
            text="Interval Settings",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=15, pady=(15, 10))

        # Quick interval buttons
        quick_intervals_frame = ctk.CTkFrame(
            self.interval_section, fg_color="transparent")
        quick_intervals_frame.grid(
            row=1, column=0, columnspan=3, sticky="ew", padx=15, pady=5)

        ctk.CTkLabel(quick_intervals_frame,
                     text="Quick intervals:").pack(side="left")

        quick_intervals = [
            ("5s", 5), ("10s", 10), ("30s", 30),
            ("1m", 60), ("5m", 300), ("15m", 900)
        ]

        for text, seconds in quick_intervals:
            btn = ctk.CTkButton(
                quick_intervals_frame,
                text=text,
                width=50,
                height=25,
                command=lambda s=seconds: self.set_interval_value(s)
            )
            btn.pack(side="left", padx=2)

        # Custom interval settings
        interval_config_frame = ctk.CTkFrame(
            self.interval_section, fg_color="transparent")
        interval_config_frame.grid(
            row=2, column=0, columnspan=3, sticky="ew", padx=15, pady=10)

        ctk.CTkLabel(interval_config_frame, text="Custom interval:").grid(
            row=0, column=0, sticky="w")

        self.interval_value = ctk.StringVar(value="30")
        self.interval_entry = ctk.CTkEntry(
            interval_config_frame,
            textvariable=self.interval_value,
            width=80
        )
        self.interval_entry.grid(row=0, column=1, padx=5)

        self.interval_unit = ctk.StringVar(value="seconds")
        unit_combo = ctk.CTkComboBox(
            interval_config_frame,
            values=["seconds", "minutes", "hours"],
            variable=self.interval_unit,
            width=100
        )
        unit_combo.grid(row=0, column=2, padx=5)

        # Daily Settings Section
        self.daily_section = ctk.CTkFrame(main_frame)
        self.daily_section.grid(row=2, column=0, sticky="ew", pady=(0, 15))
        self.daily_section.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            self.daily_section,
            text="Daily Schedule Settings",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=15, pady=(15, 10))

        ctk.CTkLabel(self.daily_section, text="Execution Time:").grid(
            row=1, column=0, sticky="w", padx=15, pady=5)

        self.daily_time_var = ctk.StringVar(value="09:00")
        self.daily_time_entry = ctk.CTkEntry(
            self.daily_section,
            textvariable=self.daily_time_var,
            width=80,
            placeholder_text="HH:MM"
        )
        self.daily_time_entry.grid(
            row=1, column=1, sticky="w", padx=15, pady=5)

        # Weekly Settings Section
        self.weekly_section = ctk.CTkFrame(main_frame)
        self.weekly_section.grid(row=3, column=0, sticky="ew", pady=(0, 15))
        self.weekly_section.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            self.weekly_section,
            text="Weekly Schedule Settings",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, columnspan=7, sticky="w", padx=15, pady=(15, 10))

        # Days of the week
        days_frame = ctk.CTkFrame(self.weekly_section, fg_color="transparent")
        days_frame.grid(row=1, column=0, columnspan=7,
                        sticky="ew", padx=15, pady=5)

        self.day_vars = {}
        days = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
        for i, day in enumerate(days):
            var = ctk.BooleanVar(value=True)
            self.day_vars[day] = var
            cb = ctk.CTkCheckBox(
                days_frame,
                text=day,
                variable=var
            )
            cb.grid(row=0, column=i, padx=5)

        # Time selection
        time_frame = ctk.CTkFrame(self.weekly_section, fg_color="transparent")
        time_frame.grid(row=2, column=0, columnspan=7,
                        sticky="w", padx=15, pady=10)

        ctk.CTkLabel(time_frame, text="Execution Time:").pack(
            side="left", padx=(0, 10))
        self.weekly_time_var = ctk.StringVar(value="09:00")
        self.weekly_time_entry = ctk.CTkEntry(
            time_frame,
            textvariable=self.weekly_time_var,
            width=80,
            placeholder_text="HH:MM"
        )
        self.weekly_time_entry.pack(side="left")

        # Precision Timing Section
        self.precision_section = ctk.CTkFrame(main_frame)
        self.precision_section.grid(row=4, column=0, sticky="ew", pady=(0, 15))
        self.precision_section.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            self.precision_section,
            text="Precision Timing Settings",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=15, pady=(15, 10))

        # Multiple times per day
        ctk.CTkLabel(self.precision_section, text="Execution Times:").grid(
            row=1, column=0, sticky="w", padx=15, pady=5)

        self.precision_times_var = ctk.StringVar(value="09:00, 14:00, 18:00")
        self.precision_times_entry = ctk.CTkEntry(
            self.precision_section,
            textvariable=self.precision_times_var,
            width=200,
            placeholder_text="HH:MM, HH:MM, ..."
        )
        self.precision_times_entry.grid(
            row=1, column=1, sticky="w", padx=15, pady=5)

        ctk.CTkLabel(self.precision_section, text="Days to run:").grid(
            row=2, column=0, sticky="w", padx=15, pady=5)

        precision_days_frame = ctk.CTkFrame(
            self.precision_section, fg_color="transparent")
        precision_days_frame.grid(row=2, column=1, sticky="w", padx=15, pady=5)

        self.precision_day_vars = {}
        precision_days = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
        for i, day in enumerate(precision_days):
            var = ctk.BooleanVar(value=True)
            self.precision_day_vars[day] = var
            cb = ctk.CTkCheckBox(
                precision_days_frame,
                text=day,
                variable=var
            )
            cb.grid(row=0, column=i, padx=2)

        # Control Buttons Section
        control_section = ctk.CTkFrame(main_frame)
        control_section.grid(row=5, column=0, sticky="ew", pady=(0, 15))
        control_section.grid_columnconfigure((0, 1, 2), weight=1)

        self.start_btn = ctk.CTkButton(
            control_section,
            text="🚀 Start Scheduler",
            command=self.start_scheduler,
            fg_color="#27ae60",
            hover_color="#219955",
            height=40,
            font=ctk.CTkFont(weight="bold")
        )
        self.start_btn.grid(row=0, column=0, padx=10, pady=15, sticky="ew")

        self.stop_btn = ctk.CTkButton(
            control_section,
            text="🛑 Stop Scheduler",
            command=self.stop_scheduler,
            fg_color="#e74c3c",
            hover_color="#c0392b",
            height=40,
            state="disabled",
            font=ctk.CTkFont(weight="bold")
        )
        self.stop_btn.grid(row=0, column=1, padx=10, pady=15, sticky="ew")

        self.run_once_btn = ctk.CTkButton(
            control_section,
            text="⚡ Run Now",
            command=self.run_once,
            height=40,
            font=ctk.CTkFont(weight="bold")
        )
        self.run_once_btn.grid(row=0, column=2, padx=10, pady=15, sticky="ew")

        # Initially show interval section
        self.on_schedule_type_change()

    def create_settings_tab(self):
        """Create settings tab"""
        tab = self.tabview.tab("⚙️  Settings")

        main_frame = ctk.CTkScrollableFrame(tab)
        main_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        main_frame.grid_columnconfigure(1, weight=1)

        # API Settings
        api_section = ctk.CTkFrame(main_frame)
        api_section.grid(row=0, column=0, sticky="ew", pady=(0, 15))
        api_section.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            api_section,
            text="API Configuration",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=15, pady=(15, 10))

        ctk.CTkLabel(api_section, text="API URL:").grid(
            row=1, column=0, sticky="w", padx=15, pady=5)
        self.api_url_var = ctk.StringVar(
            value="http://127.0.0.1:8000/api/v1/campaign/supabase")
        ctk.CTkEntry(api_section, textvariable=self.api_url_var).grid(
            row=1, column=1, sticky="ew", padx=15, pady=5)

        ctk.CTkLabel(api_section, text="Bearer Token:").grid(
            row=2, column=0, sticky="w", padx=15, pady=5)
        self.api_token_var = ctk.StringVar(value="your-token-here")
        ctk.CTkEntry(api_section, textvariable=self.api_token_var, show="•").grid(
            row=2, column=1, sticky="ew", padx=15, pady=5)

        # Test connection button
        ctk.CTkButton(
            api_section,
            text="🔍 Test Connection",
            command=self.test_api_connection
        ).grid(row=3, column=1, sticky="e", padx=15, pady=10)

        # Configuration Management
        config_section = ctk.CTkFrame(main_frame)
        config_section.grid(row=1, column=0, sticky="ew", pady=(0, 15))
        config_section.grid_columnconfigure((0, 1, 2), weight=1)

        ctk.CTkLabel(
            config_section,
            text="Configuration Management",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=15, pady=(15, 10))

        ctk.CTkButton(
            config_section,
            text="💾 Save Config",
            command=self.save_config
        ).grid(row=1, column=0, padx=10, pady=10, sticky="ew")

        ctk.CTkButton(
            config_section,
            text="📥 Load Config",
            command=self.load_config
        ).grid(row=1, column=1, padx=10, pady=10, sticky="ew")

        ctk.CTkButton(
            config_section,
            text="🔄 Reset Defaults",
            command=self.reset_config
        ).grid(row=1, column=2, padx=10, pady=10, sticky="ew")

    def create_analytics_tab(self):
        """Create analytics tab"""
        tab = self.tabview.tab("📊  Analytics")

        main_frame = ctk.CTkScrollableFrame(tab)
        main_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        main_frame.grid_columnconfigure(0, weight=1)

        # Performance Metrics
        metrics_section = ctk.CTkFrame(main_frame)
        metrics_section.grid(row=0, column=0, sticky="ew", pady=(0, 15))
        metrics_section.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            metrics_section,
            text="Performance Metrics",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=15, pady=(15, 10))

        metrics = [
            ("Total Runs:", "total_runs_label"),
            ("Successful Runs:", "successful_runs_label"),
            ("Failed Runs:", "failed_runs_label"),
            ("Success Rate:", "success_rate_label"),
            ("Last Run:", "last_run_label"),
            ("Average Duration:", "avg_duration_label")
        ]

        for i, (text, attr_name) in enumerate(metrics):
            ctk.CTkLabel(metrics_section, text=text, font=ctk.CTkFont(weight="bold")).grid(
                row=i+1, column=0, sticky="w", padx=15, pady=5
            )
            label = ctk.CTkLabel(metrics_section, text="0")
            label.grid(row=i+1, column=1, sticky="w", padx=15, pady=5)
            setattr(self, attr_name, label)

        # Next Scheduled Run
        next_run_section = ctk.CTkFrame(main_frame)
        next_run_section.grid(row=1, column=0, sticky="ew", pady=(0, 15))
        next_run_section.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            next_run_section,
            text="Next Scheduled Run",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, columnspan=2, sticky="w", padx=15, pady=(15, 10))

        ctk.CTkLabel(next_run_section, text="Next Execution:", font=ctk.CTkFont(weight="bold")).grid(
            row=1, column=0, sticky="w", padx=15, pady=5
        )
        self.next_execution_label = ctk.CTkLabel(
            next_run_section, text="Not scheduled")
        self.next_execution_label.grid(
            row=1, column=1, sticky="w", padx=15, pady=5)

    def create_background_tab(self):
        """Create background operations tab"""
        tab = self.tabview.tab("🔧  Background")

        main_frame = ctk.CTkScrollableFrame(tab)
        main_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        main_frame.grid_columnconfigure(0, weight=1)

        # Background Operations Section
        bg_ops_section = ctk.CTkFrame(main_frame)
        bg_ops_section.grid(row=0, column=0, sticky="ew", pady=(0, 15))
        bg_ops_section.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            bg_ops_section,
            text="Background Operations",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, sticky="w", padx=15, pady=(15, 10))

        # Background mode description
        desc_text = (
            "Background mode allows the application to run minimized in the system tray.\n"
            "The scheduler will continue to operate even when the main window is closed.\n\n"
            "Features:\n"
            "• System tray integration\n"
            "• Silent operation\n"
            "• Auto-start with Windows\n"
            "• Low resource usage"
        )

        desc_label = ctk.CTkLabel(
            bg_ops_section,
            text=desc_text,
            justify="left",
            font=ctk.CTkFont(size=12)
        )
        desc_label.grid(row=1, column=0, sticky="w", padx=15, pady=10)

        # Control buttons
        control_frame = ctk.CTkFrame(bg_ops_section, fg_color="transparent")
        control_frame.grid(row=2, column=0, sticky="ew", padx=15, pady=15)
        control_frame.grid_columnconfigure((0, 1), weight=1)

        self.start_bg_btn = ctk.CTkButton(
            control_frame,
            text="🚀 Start Background Mode",
            command=self.start_background_operation,
            fg_color="#27ae60",
            hover_color="#219955",
            height=40,
            font=ctk.CTkFont(weight="bold")
        )
        self.start_bg_btn.grid(row=0, column=0, padx=10, pady=5, sticky="ew")

        self.stop_bg_btn = ctk.CTkButton(
            control_frame,
            text="🛑 Stop Background Mode",
            command=self.stop_background_operation,
            fg_color="#e74c3c",
            hover_color="#c0392b",
            height=40,
            state="disabled",
            font=ctk.CTkFont(weight="bold")
        )
        self.stop_bg_btn.grid(row=0, column=1, padx=10, pady=5, sticky="ew")

        # Status information
        status_frame = ctk.CTkFrame(bg_ops_section)
        status_frame.grid(row=3, column=0, sticky="ew", padx=15, pady=10)

        ctk.CTkLabel(
            status_frame,
            text="Background Status:",
            font=ctk.CTkFont(weight="bold")
        ).grid(row=0, column=0, sticky="w", padx=15, pady=5)

        self.bg_status_label = ctk.CTkLabel(
            status_frame,
            text="Stopped",
            text_color="#e74c3c",
            font=ctk.CTkFont(weight="bold")
        )
        self.bg_status_label.grid(row=0, column=1, sticky="w", padx=15, pady=5)

        # Log file section
        log_section = ctk.CTkFrame(main_frame)
        log_section.grid(row=1, column=0, sticky="ew", pady=(0, 15))
        log_section.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            log_section,
            text="Background Log",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, sticky="w", padx=15, pady=(15, 10))

        log_controls = ctk.CTkFrame(log_section, fg_color="transparent")
        log_controls.grid(row=1, column=0, sticky="ew", padx=15, pady=10)

        ctk.CTkButton(
            log_controls,
            text="📁 View Log File",
            command=self.view_log_file,
            width=120
        ).pack(side="left", padx=(0, 10))

        ctk.CTkButton(
            log_controls,
            text="🔄 Refresh Log",
            command=self.refresh_log_display,
            width=120
        ).pack(side="left")

        # Log display
        self.log_text = ctk.CTkTextbox(
            log_section,
            height=150,
            font=ctk.CTkFont(family="Consolas", size=11)
        )
        self.log_text.grid(row=2, column=0, sticky="ew", padx=15, pady=(0, 15))

        # Load initial log content
        self.refresh_log_display()

    def create_updates_tab(self):
        """Create updates and maintenance tab"""
        tab = self.tabview.tab("🔄  Updates")

        main_frame = ctk.CTkScrollableFrame(tab)
        main_frame.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)
        main_frame.grid_columnconfigure(0, weight=1)

        # Update Section
        update_section = ctk.CTkFrame(main_frame)
        update_section.grid(row=0, column=0, sticky="ew", pady=(0, 15))
        update_section.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            update_section,
            text="GitHub Updates",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, sticky="w", padx=15, pady=(15, 10))

        # Repository info
        repo_frame = ctk.CTkFrame(update_section, fg_color="transparent")
        repo_frame.grid(row=1, column=0, sticky="ew", padx=15, pady=5)

        ctk.CTkLabel(repo_frame, text="Repository:",
                     font=ctk.CTkFont(weight="bold")).pack(side="left")
        repo_url = f"github.com/{self.update_manager.repo_owner}/{self.update_manager.repo_name}"
        ctk.CTkLabel(repo_frame, text=repo_url, text_color="#0078d7").pack(
            side="left", padx=(10, 0))

        # Version info
        version_frame = ctk.CTkFrame(update_section, fg_color="transparent")
        version_frame.grid(row=2, column=0, sticky="ew", padx=15, pady=5)

        ctk.CTkLabel(version_frame, text="Current Version:",
                     font=ctk.CTkFont(weight="bold")).pack(side="left")
        ctk.CTkLabel(version_frame, text=CURRENT_VERSION).pack(
            side="left", padx=(10, 0))

        ctk.CTkLabel(version_frame, text="Latest Version:", font=ctk.CTkFont(
            weight="bold")).pack(side="left", padx=(20, 0))
        self.latest_version_label = ctk.CTkLabel(
            version_frame, text="Checking...")
        self.latest_version_label.pack(side="left", padx=(10, 0))

        # Update status
        self.update_status_label = ctk.CTkLabel(
            update_section,
            text="Checking GitHub for updates...",
            font=ctk.CTkFont(size=12)
        )
        self.update_status_label.grid(
            row=3, column=0, sticky="w", padx=15, pady=5)

        # Download progress
        self.progress_frame = ctk.CTkFrame(update_section)
        self.progress_frame.grid(row=4, column=0, sticky="ew", padx=15, pady=5)
        self.progress_frame.grid_remove()

        self.progress_label = ctk.CTkLabel(
            self.progress_frame, text="Downloading: 0%")
        self.progress_label.pack(pady=5)

        self.progress_bar = ctk.CTkProgressBar(self.progress_frame)
        self.progress_bar.pack(fill="x", padx=10, pady=(0, 5))
        self.progress_bar.set(0)

        # Release notes
        ctk.CTkLabel(update_section, text="Release Notes:", font=ctk.CTkFont(
            weight="bold")).grid(row=5, column=0, sticky="w", padx=15, pady=(10, 5))

        self.release_notes_text = ctk.CTkTextbox(
            update_section,
            height=100,
            font=ctk.CTkFont(size=11)
        )
        self.release_notes_text.grid(
            row=6, column=0, sticky="ew", padx=15, pady=(0, 10))
        self.release_notes_text.insert(
            "1.0", "Release notes will appear here...")
        self.release_notes_text.configure(state="disabled")

        # Update controls
        update_controls = ctk.CTkFrame(update_section, fg_color="transparent")
        update_controls.grid(row=7, column=0, sticky="ew", padx=15, pady=10)

        self.check_update_btn = ctk.CTkButton(
            update_controls,
            text="🔍 Check for Updates",
            command=self.check_updates
        )
        self.check_update_btn.pack(side="left", padx=(0, 10))

        self.download_update_btn = ctk.CTkButton(
            update_controls,
            text="📥 Download Update",
            command=self.download_update,
            state="disabled"
        )
        self.download_update_btn.pack(side="left", padx=(0, 10))

        # Maintenance Section
        maintenance_section = ctk.CTkFrame(main_frame)
        maintenance_section.grid(row=1, column=0, sticky="ew", pady=(0, 15))
        maintenance_section.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            maintenance_section,
            text="Maintenance",
            font=ctk.CTkFont(size=16, weight="bold")
        ).grid(row=0, column=0, sticky="w", padx=15, pady=(15, 10))

        maintenance_controls = ctk.CTkFrame(
            maintenance_section, fg_color="transparent")
        maintenance_controls.grid(
            row=1, column=0, sticky="ew", padx=15, pady=10)

        # ctk.CTkButton(
        #     maintenance_controls,
        #     text="🧹 Cleanup Old Files",
        #     command=self.cleanup_files
        # ).pack(side="left", padx=(0, 10))

        # ctk.CTkButton(
        #     maintenance_controls,
        #     text="💾 Create Backup",
        #     command=self.create_backup
        # ).pack(side="left", padx=(0, 10))

        # ctk.CTkButton(
        #     maintenance_controls,
        #     text="📊 Show Folder Structure",
        #     command=self.show_folder_structure
        # ).pack(side="left")

    def create_status_panel(self):
        """Create bottom status panel"""
        status_frame = ctk.CTkFrame(self.app)
        status_frame.grid(row=2, column=0, sticky="ew", padx=20, pady=10)

        ctk.CTkLabel(
            status_frame,
            text="Live Console",
            font=ctk.CTkFont(size=14, weight="bold")
        ).pack(anchor="w", padx=10, pady=(10, 5))

        # Console text area
        console_frame = ctk.CTkFrame(status_frame)
        console_frame.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        self.console_text = ctk.CTkTextbox(
            console_frame,
            height=120,
            font=ctk.CTkFont(family="Consolas", size=12)
        )
        self.console_text.pack(fill="both", expand=True, padx=5, pady=5)

        # Console controls
        control_frame = ctk.CTkFrame(status_frame, fg_color="transparent")
        control_frame.pack(fill="x", padx=10, pady=(0, 10))

        ctk.CTkButton(
            control_frame,
            text="Clear Console",
            command=self.clear_console,
            width=100
        ).pack(side="right", padx=(5, 0))

        ctk.CTkButton(
            control_frame,
            text="Export Log",
            command=self.export_log,
            width=100
        ).pack(side="right")

    def check_updates(self):
        """Check for application updates"""
        self.check_update_btn.configure(state="disabled", text="Checking...")
        self.update_status_label.configure(
            text="Checking GitHub for updates...")

        thread = threading.Thread(
            target=self._check_updates_thread, daemon=True)
        thread.start()

    def _check_updates_thread(self):
        """Check updates in background thread"""
        try:
            update_available = self.update_manager.check_for_updates(
                silent=False)

            if self.app:
                self.app.after(0, self._update_check_complete,
                               update_available)
        except Exception as e:
            if self.app:
                self.app.after(0, lambda: self.log_message(
                    f"❌ Update check failed: {e}", "error"))

    def _update_check_complete(self, update_available):
        """Handle update check completion"""
        self.check_update_btn.configure(
            state="normal", text="🔍 Check for Updates")

        if update_available:
            self.update_status_label.configure(
                text=f"🎉 Update {self.update_manager.latest_version} available!",
                text_color="#27ae60"
            )
            self.latest_version_label.configure(
                text=self.update_manager.latest_version)
            self.download_update_btn.configure(state="normal")

            # Show release notes
            self.release_notes_text.configure(state="normal")
            self.release_notes_text.delete("1.0", "end")
            self.release_notes_text.insert(
                "1.0", self.update_manager.release_notes)
            self.release_notes_text.configure(state="disabled")

            # Update header indicator
            self.update_indicator.configure(text="🔄 Update Available!")
        else:
            self.update_status_label.configure(
                text="✅ You have the latest version",
                text_color="#27ae60"
            )
            self.latest_version_label.configure(text=CURRENT_VERSION)
            self.download_update_btn.configure(state="disabled")
            self.update_indicator.configure(text="")

    def download_update(self):
        """Download and apply update"""
        self.download_update_btn.configure(
            state="disabled", text="Downloading...")
        self.progress_frame.grid()
        self.progress_bar.set(0)
        self.progress_label.configure(text="Downloading: 0%")

        thread = threading.Thread(
            target=self._download_update_thread, daemon=True)
        thread.start()

    def _download_update_thread(self):
        """Download update in background thread"""
        try:
            update_path = self.update_manager.download_update()

            if update_path and self.app:
                self.app.after(0, self._apply_update, update_path)
            elif self.app:
                self.app.after(0, lambda: self.download_update_btn.configure(
                    state="normal", text="📥 Download Update"))
                self.progress_frame.grid_remove()

        except Exception as e:
            if self.app:
                self.app.after(0, lambda: self.log_message(
                    f"❌ Download failed: {e}", "error"))
                self.progress_frame.grid_remove()

    def _apply_update(self, update_path):
        """Apply the downloaded update"""
        try:
            self.progress_label.configure(text="Applying update...")
            success = self.update_manager.apply_update(update_path)
            if success:
                self.log_message(
                    "✅ Update applied successfully. Restarting...", "success")
                # Application will restart automatically
            else:
                self.download_update_btn.configure(
                    state="normal", text="📥 Download Update")
                self.progress_frame.grid_remove()
        except Exception as e:
            self.log_message(f"❌ Update application failed: {e}", "error")
            self.download_update_btn.configure(
                state="normal", text="📥 Download Update")
            self.progress_frame.grid_remove()

    def update_download_progress(self, progress):
        """Update download progress bar"""
        if self.app:
            self.app.after(0, lambda: self._update_progress_ui(progress))

    def _update_progress_ui(self, progress):
        """Update progress bar in UI thread"""
        self.progress_bar.set(progress / 100)
        self.progress_label.configure(text=f"Downloading: {progress:.1f}%")

    def show_update_dialog(self):
        """Show update available dialog"""
        if not self.update_manager.update_available:
            return

        dialog = ctk.CTkToplevel(self.app)
        dialog.title("Update Available")
        dialog.geometry("500x400")
        dialog.transient(self.app)
        dialog.grab_set()

        # Center dialog
        dialog.update_idletasks()
        x = self.app.winfo_x() + (self.app.winfo_width() - dialog.winfo_width()) // 2
        y = self.app.winfo_y() + (self.app.winfo_height() - dialog.winfo_height()) // 2
        dialog.geometry(f"+{x}+{y}")

        ctk.CTkLabel(
            dialog,
            text="🎉 Update Available!",
            font=ctk.CTkFont(size=18, weight="bold")
        ).pack(pady=20)

        ctk.CTkLabel(
            dialog,
            text=f"Version {self.update_manager.latest_version} is available on GitHub\n"
                 f"Your current version: {CURRENT_VERSION}",
            font=ctk.CTkFont(size=14)
        ).pack(pady=10)

        # Release notes
        ctk.CTkLabel(dialog, text="Release Notes:", font=ctk.CTkFont(
            weight="bold")).pack(anchor="w", pady=(20, 5))

        notes_text = ctk.CTkTextbox(dialog, height=150)
        notes_text.pack(fill="both", expand=True, padx=20, pady=5)
        notes_text.insert("1.0", self.update_manager.release_notes)
        notes_text.configure(state="disabled")

        # Buttons
        button_frame = ctk.CTkFrame(dialog, fg_color="transparent")
        button_frame.pack(pady=20)

        ctk.CTkButton(
            button_frame,
            text="📥 Download & Install",
            command=lambda: [self.download_update(), dialog.destroy()],
            fg_color="#27ae60"
        ).pack(side="left", padx=10)

        ctk.CTkButton(
            button_frame,
            text="⏰ Remind Me Later",
            command=dialog.destroy
        ).pack(side="left", padx=10)

    def on_schedule_type_change(self):
        """Handle schedule type changes"""
        schedule_type = self.schedule_type.get()

        # Hide all sections
        self.interval_section.grid_remove()
        self.daily_section.grid_remove()
        self.weekly_section.grid_remove()
        self.precision_section.grid_remove()

        # Show relevant section
        if schedule_type == "interval":
            self.interval_section.grid()
        elif schedule_type == "daily":
            self.daily_section.grid()
        elif schedule_type == "weekly":
            self.weekly_section.grid()
        elif schedule_type == "precision":
            self.precision_section.grid()

    def set_interval_value(self, seconds):
        """Set interval value from quick buttons"""
        self.interval_value.set(str(seconds))
        self.interval_unit.set("seconds")
        self.log_message(f"⚡ Interval set to {seconds} seconds")

    def log_message(self, message, level="info"):
        """Add message to console with color coding"""
        colors = {
            "info": "gray",
            "success": "#27ae60",
            "warning": "#e67e22",
            "error": "#e74c3c"
        }

        timestamp = datetime.now().strftime("%H:%M:%S")
        formatted_message = f"[{timestamp}] {message}\n"

        # Insert message with appropriate color
        self.console_text.insert("end", formatted_message)

        # Apply color to the line
        if level in colors:
            start_index = f"{int(self.console_text.index('end-1c').split('.')[0]) - 1}.0"
            end_index = "end-1c"
            self.console_text.tag_add(level, start_index, end_index)
            self.console_text.tag_config(level, foreground=colors[level])

        self.console_text.see("end")

    def clear_console(self):
        """Clear the console"""
        self.console_text.delete("1.0", "end")

    def export_log(self):
        """Export log to file"""
        try:
            filename = f"fetcher_log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
            with open(filename, 'w', encoding='utf-8') as f:
                f.write(self.console_text.get("1.0", "end"))
            self.log_message(f"📁 Log exported to {filename}", "success")
        except Exception as e:
            self.log_message(f"❌ Failed to export log: {e}", "error")

    def test_api_connection(self):
        """Test API connection"""
        self.log_message("🔍 Testing API connection...")
        thread = threading.Thread(
            target=self._test_api_connection_thread, daemon=True)
        thread.start()

    def _test_api_connection_thread(self):
        """Test API connection in thread"""
        try:
            API_URL = self.api_url_var.get()
            HEADERS = {
                "Authorization": f"Bearer {self.api_token_var.get()}",
                "Content-Type": "application/json"
            }

            response = requests.get(API_URL, headers=HEADERS, timeout=10)
            if response.status_code == 200:
                self.log_message("✅ API connection successful", "success")
            else:
                self.log_message(
                    f"❌ API connection failed: {response.status_code}", "error")
        except Exception as e:
            self.log_message(f"❌ API connection error: {e}", "error")

    def update_stats_display(self):
        """Update live statistics display"""
        # Safely update stats only if labels exist
        if hasattr(self, 'uptime_label') and self.uptime_label:
            if self.stats["start_time"] and self.is_running:
                uptime = datetime.now() - self.stats["start_time"]
                uptime_str = str(uptime).split('.')[0]
                self.uptime_label.configure(text=uptime_str)

        if hasattr(self, 'runs_label') and self.runs_label:
            self.runs_label.configure(text=str(self.stats["total_runs"]))

        if hasattr(self, 'success_label') and self.success_label:
            if self.stats["total_runs"] > 0:
                success_rate = (
                    self.stats["successful_runs"] / self.stats["total_runs"]) * 100
                self.success_label.configure(text=f"{success_rate:.1f}%")

        # Update status indicator
        if hasattr(self, 'status_label') and self.status_label:
            status_text = "Running" if self.is_running else "Stopped"
            status_color = "#27ae60" if self.is_running else "#e74c3c"
            self.status_label.configure(
                text=status_text, text_color=status_color)

        # Update analytics tab safely
        if hasattr(self, 'total_runs_label') and self.total_runs_label:
            self.total_runs_label.configure(text=str(self.stats["total_runs"]))

        if hasattr(self, 'successful_runs_label') and self.successful_runs_label:
            self.successful_runs_label.configure(
                text=str(self.stats["successful_runs"]))

        if hasattr(self, 'failed_runs_label') and self.failed_runs_label:
            self.failed_runs_label.configure(
                text=str(self.stats["failed_runs"]))

        if hasattr(self, 'success_rate_label') and self.success_rate_label:
            if self.stats["total_runs"] > 0:
                success_rate = (
                    self.stats["successful_runs"] / self.stats["total_runs"]) * 100
                self.success_rate_label.configure(text=f"{success_rate:.1f}%")

        # Update next execution time
        if hasattr(self, 'next_execution_label') and self.next_execution_label:
            if self.is_running:
                next_run = self.calculate_next_execution()
                if next_run:
                    self.next_execution_label.configure(
                        text=next_run.strftime("%Y-%m-%d %H:%M:%S"))
                else:
                    self.next_execution_label.configure(text="Not scheduled")
            else:
                self.next_execution_label.configure(text="Scheduler stopped")

        # Update every second
        if self.app:
            self.app.after(1000, self.update_stats_display)

    def calculate_next_execution(self):
        """Calculate next execution time based on schedule type"""
        if not self.is_running:
            return None

        now = datetime.now()
        schedule_type = self.schedule_type.get()

        if schedule_type == "interval":
            interval_seconds = self.get_schedule_config().get("interval_seconds", 30)
            return now + timedelta(seconds=interval_seconds)

        elif schedule_type == "daily":
            try:
                time_str = self.daily_time_var.get()
                target_time = datetime.strptime(time_str, "%H:%M").time()
                target_datetime = datetime.combine(now.date(), target_time)

                if target_datetime <= now:
                    target_datetime += timedelta(days=1)

                return target_datetime
            except ValueError:
                return None

        elif schedule_type == "weekly":
            try:
                time_str = self.weekly_time_var.get()
                target_time = datetime.strptime(time_str, "%H:%M").time()

                # Get selected days
                selected_days = [day for day,
                                 var in self.day_vars.items() if var.get()]
                if not selected_days:
                    return None

                # Find next occurrence
                current_weekday = now.strftime("%a")
                days_ahead = None

                for i in range(7):
                    check_day = (now + timedelta(days=i)).strftime("%a")
                    if check_day in selected_days:
                        days_ahead = i
                        break

                if days_ahead is not None:
                    target_date = now.date() + timedelta(days=days_ahead)
                    target_datetime = datetime.combine(
                        target_date, target_time)

                    if target_datetime <= now and days_ahead == 0:
                        # If time passed today, move to next week
                        target_datetime += timedelta(days=7)

                    return target_datetime
            except ValueError:
                return None

        elif schedule_type == "precision":
            try:
                times_str = self.precision_times_var.get()
                time_strings = [t.strip() for t in times_str.split(",")]
                times = []

                for time_str in time_strings:
                    try:
                        times.append(datetime.strptime(
                            time_str, "%H:%M").time())
                    except ValueError:
                        continue

                if not times:
                    return None

                # Get selected days
                selected_days = [
                    day for day, var in self.precision_day_vars.items() if var.get()]
                if not selected_days:
                    return None

                # Find next occurrence
                for i in range(7):
                    check_date = now.date() + timedelta(days=i)
                    check_day = check_date.strftime("%a")

                    if check_day in selected_days:
                        for target_time in sorted(times):
                            target_datetime = datetime.combine(
                                check_date, target_time)
                            if target_datetime > now:
                                return target_datetime

                return None
            except ValueError:
                return None

        return None

    def start_scheduler(self):
        """Start the scheduler"""
        if self.is_running:
            return

        # Validate inputs based on schedule type
        schedule_type = self.schedule_type.get()

        if schedule_type == "interval":
            try:
                interval = int(self.interval_value.get())
                if interval <= 0:
                    self.log_message(
                        "❌ Interval must be greater than 0", "error")
                    return
            except ValueError:
                self.log_message(
                    "❌ Please enter a valid number for interval", "error")
                return

        elif schedule_type == "daily":
            try:
                datetime.strptime(self.daily_time_var.get(), "%H:%M")
            except ValueError:
                self.log_message(
                    "❌ Please enter a valid time format (HH:MM)", "error")
                return

        elif schedule_type == "weekly":
            try:
                datetime.strptime(self.weekly_time_var.get(), "%H:%M")
                if not any(var.get() for var in self.day_vars.values()):
                    self.log_message(
                        "❌ Please select at least one day", "error")
                    return
            except ValueError:
                self.log_message(
                    "❌ Please enter a valid time format (HH:MM)", "error")
                return

        elif schedule_type == "precision":
            try:
                times_str = self.precision_times_var.get()
                time_strings = [t.strip() for t in times_str.split(",")]
                if not time_strings:
                    self.log_message(
                        "❌ Please enter at least one time", "error")
                    return

                for time_str in time_strings:
                    datetime.strptime(time_str, "%H:%M")

                if not any(var.get() for var in self.precision_day_vars.values()):
                    self.log_message(
                        "❌ Please select at least one day", "error")
                    return
            except ValueError:
                self.log_message(
                    "❌ Please enter valid time formats (HH:MM)", "error")
                return

        self.is_running = True
        self.stats["start_time"] = datetime.now()
        self.stats["total_runs"] = 0
        self.stats["successful_runs"] = 0
        self.stats["failed_runs"] = 0

        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.run_once_btn.configure(state="disabled")

        self.log_message("🚀 Scheduler started", "success")

        # Start scheduler in separate thread
        self.scheduler_thread = threading.Thread(
            target=self.run_scheduler, daemon=True)
        self.scheduler_thread.start()

    def stop_scheduler(self):
        """Stop the scheduler"""
        if not self.is_running:
            return

        self.is_running = False
        self.start_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.run_once_btn.configure(state="normal")

        self.log_message("🛑 Scheduler stopped", "warning")

    def run_once(self):
        """Run the data fetch once"""
        self.log_message("⚡ Manual execution started", "info")
        thread = threading.Thread(target=fetch_and_process_data,
                                  args=(self.get_schedule_config(),
                                        self.ui_callback),
                                  daemon=True)
        thread.start()

    def get_schedule_config(self):
        """Get current schedule configuration"""
        config = {
            "schedule_type": self.schedule_type.get(),
            "api_url": self.api_url_var.get(),
            "api_token": self.api_token_var.get()
        }

        if config["schedule_type"] == "interval":
            try:
                value = int(self.interval_value.get())
                unit = self.interval_unit.get()

                if unit == "seconds":
                    config["interval_seconds"] = value
                elif unit == "minutes":
                    config["interval_seconds"] = value * 60
                elif unit == "hours":
                    config["interval_seconds"] = value * 3600

            except ValueError:
                config["interval_seconds"] = 30  # Default fallback

        elif config["schedule_type"] == "daily":
            config["daily_time"] = self.daily_time_var.get()

        elif config["schedule_type"] == "weekly":
            config["weekly_time"] = self.weekly_time_var.get()
            config["weekly_days"] = [day for day,
                                     var in self.day_vars.items() if var.get()]

        elif config["schedule_type"] == "precision":
            config["precision_times"] = [t.strip()
                                         for t in self.precision_times_var.get().split(",")]
            config["precision_days"] = [day for day,
                                        var in self.precision_day_vars.items() if var.get()]

        return config

    def ui_callback(self, message, level="info"):
        """Callback for status updates from scheduler"""
        if self.app:
            self.app.after(0, lambda: self.log_message(message, level))

            # Update stats
            if level == "success" and "completed" in message.lower():
                self.stats["total_runs"] += 1
                self.stats["successful_runs"] += 1
                self.stats["last_run"] = datetime.now()
            elif level == "error":
                self.stats["total_runs"] += 1
                self.stats["failed_runs"] += 1

    def run_scheduler(self):
        """Main scheduler loop"""
        import schedule
        import time

        config = self.get_schedule_config()
        schedule_type = config["schedule_type"]

        # Clear existing schedule
        schedule.clear()

        # Configure schedule based on type
        if schedule_type == "interval":
            interval_seconds = config.get("interval_seconds", 30)

            def scheduled_task():
                if self.is_running:
                    fetch_and_process_data(config, self.ui_callback)
                    # Reschedule for precise timing
                    threading.Timer(interval_seconds, scheduled_task).start()

            # Start the first execution
            threading.Timer(0, scheduled_task).start()

        elif schedule_type == "daily":
            daily_time = config.get("daily_time", "09:00")

            def daily_task():
                if self.is_running:
                    fetch_and_process_data(config, self.ui_callback)

            schedule.every().day.at(daily_time).do(daily_task)

        elif schedule_type == "weekly":
            weekly_time = config.get("weekly_time", "09:00")
            weekly_days = config.get("weekly_days", [])

            def weekly_task():
                if self.is_running:
                    fetch_and_process_data(config, self.ui_callback)

            day_mapping = {
                "Mon": schedule.every().monday,
                "Tue": schedule.every().tuesday,
                "Wed": schedule.every().wednesday,
                "Thu": schedule.every().thursday,
                "Fri": schedule.every().friday,
                "Sat": schedule.every().saturday,
                "Sun": schedule.every().sunday
            }

            for day in weekly_days:
                if day in day_mapping:
                    day_mapping[day].at(weekly_time).do(weekly_task)

        elif schedule_type == "precision":
            precision_times = config.get("precision_times", [])
            precision_days = config.get("precision_days", [])

            def precision_task():
                if self.is_running:
                    fetch_and_process_data(config, self.ui_callback)

            day_mapping = {
                "Mon": schedule.every().monday,
                "Tue": schedule.every().tuesday,
                "Wed": schedule.every().wednesday,
                "Thu": schedule.every().thursday,
                "Fri": schedule.every().friday,
                "Sat": schedule.every().saturday,
                "Sun": schedule.every().sunday
            }

            for day in precision_days:
                if day in day_mapping:
                    for time_str in precision_times:
                        try:
                            day_mapping[day].at(time_str).do(precision_task)
                        except Exception as e:
                            self.log_message(
                                f"❌ Invalid time format: {time_str}", "error")

        # Keep the thread alive for schedule-based tasks
        while self.is_running and schedule_type != "interval":
            schedule.run_pending()
            time.sleep(1)

    def save_config(self):
        """Save configuration to file"""
        config = self.get_schedule_config()
        try:
            with open("modern_scheduler_config.json", "w") as f:
                json.dump(config, f, indent=2)
            self.log_message("💾 Configuration saved", "success")
        except Exception as e:
            self.log_message(f"❌ Failed to save config: {e}", "error")

    def load_config(self):
        """Load configuration from file"""
        try:
            with open("modern_scheduler_config.json", "r") as f:
                config = json.load(f)

            # Load basic configuration
            self.schedule_type.set(config.get("schedule_type", "interval"))
            self.api_url_var.set(config.get(
                "api_url", "http://127.0.0.1:8000/api/v1/campaign/supabase"))
            self.api_token_var.set(config.get("api_token", "your-token-here"))

            # Load schedule-specific configurations
            if config.get("schedule_type") == "interval":
                interval_seconds = config.get("interval_seconds", 30)
                if interval_seconds < 60:
                    self.interval_value.set(str(interval_seconds))
                    self.interval_unit.set("seconds")
                elif interval_seconds < 3600:
                    self.interval_value.set(str(interval_seconds // 60))
                    self.interval_unit.set("minutes")
                else:
                    self.interval_value.set(str(interval_seconds // 3600))
                    self.interval_unit.set("hours")

            elif config.get("schedule_type") == "daily":
                self.daily_time_var.set(config.get("daily_time", "09:00"))

            elif config.get("schedule_type") == "weekly":
                self.weekly_time_var.set(config.get("weekly_time", "09:00"))
                weekly_days = config.get("weekly_days", [])
                for day, var in self.day_vars.items():
                    var.set(day in weekly_days)

            elif config.get("schedule_type") == "precision":
                precision_times = config.get("precision_times", ["09:00"])
                self.precision_times_var.set(", ".join(precision_times))
                precision_days = config.get("precision_days", [])
                for day, var in self.precision_day_vars.items():
                    var.set(day in precision_days)

            self.on_schedule_type_change()
            self.log_message("📥 Configuration loaded", "success")
        except FileNotFoundError:
            self.log_message("ℹ️ No saved configuration found", "info")
        except Exception as e:
            self.log_message(f"❌ Failed to load config: {e}", "error")

    def reset_config(self):
        """Reset configuration to defaults"""
        self.schedule_type.set("interval")
        self.interval_value.set("30")
        self.interval_unit.set("seconds")
        self.daily_time_var.set("09:00")
        self.weekly_time_var.set("09:00")
        self.precision_times_var.set("09:00, 14:00, 18:00")

        # Reset all day checkboxes to checked
        for var in self.day_vars.values():
            var.set(True)
        for var in self.precision_day_vars.values():
            var.set(True)

        self.api_url_var.set("http://127.0.0.1:8000/api/v1/campaign/supabase")
        self.api_token_var.set("your-token-here")

        self.on_schedule_type_change()
        self.log_message("🔄 Configuration reset to defaults", "info")

    def toggle_background_mode(self):
        """Toggle background mode"""
        if self.background_mode:
            self.stop_background_operation()
        else:
            self.start_background_operation()

    def start_background_operation(self):
        """Start background operation"""
        if self.background_mode:
            return

        self.background_mode = True
        self.bg_status_label.configure(text="Running", text_color="#27ae60")
        self.start_bg_btn.configure(state="disabled")
        self.stop_bg_btn.configure(state="normal")
        self.bg_button.configure(text="🔄 Background Running")

        self.log_message("🚀 Background mode started")

        # Save configuration before going to background
        self.save_config()

        # Hide the main window
        if self.app:
            self.app.withdraw()

        # Start background scheduler in a separate thread
        bg_thread = threading.Thread(
            target=self._run_background_scheduler, daemon=True)
        bg_thread.start()

    def stop_background_operation(self):
        """Stop background operation"""
        global BACKGROUND_MODE, TRAY_ICON

        if not self.background_mode:
            return

        self.background_mode = False

        BACKGROUND_MODE = False

        # Stop the background scheduler
        if hasattr(self, 'background_scheduler') and self.background_scheduler:
            self.background_scheduler.stop()
            self.background_scheduler = None

        self.bg_status_label.configure(text="Stopped", text_color="#e74c3c")
        self.start_bg_btn.configure(state="normal")
        self.stop_bg_btn.configure(state="disabled")
        self.bg_button.configure(text="🔄 Run in Background")

        self.log_message("🛑 Background mode stopped")

        # Stop tray icon
        if TRAY_ICON:
            TRAY_ICON.visible = False
            TRAY_ICON.stop()
            TRAY_ICON = None

        # Show the main window
        if self.app:
            self.app.deiconify()

    def _run_background_scheduler(self):
        """Run the background operation"""
        global BACKGROUND_MODE
        BACKGROUND_MODE = True

        try:
            # Start background scheduler
            self.background_scheduler = BackgroundScheduler()
            self.background_scheduler.start()

            # Create system tray icon
            image = create_tray_image()

            # Create menu
            menu = pystray.Menu(
                pystray.MenuItem("Show Window", show_window),
                pystray.MenuItem("Run Now", run_now_tray),
                pystray.MenuItem("---", None),
                pystray.MenuItem("Exit", exit_app)
            )

            # Create and run tray icon
            global TRAY_ICON
            TRAY_ICON = pystray.Icon(
                "campaign_fetcher", image, "Campaign Data Fetcher", menu)

            print("Application running in background with system tray icon")
            TRAY_ICON.run()

        except Exception as e:
            self.log_message(f"❌ Background operation error: {e}", "error")
            # Fallback: simple background operation without tray
            try:
                while self.background_mode:
                    time.sleep(60)
            except KeyboardInterrupt:
                pass

    def toggle_startup(self):
        """Toggle startup with Windows"""
        if self.startup_var.get():
            if create_startup_shortcut():
                self.log_message("✅ Added to Windows startup", "success")
            else:
                self.log_message("❌ Failed to add to startup", "error")
                self.startup_var.set(False)
        else:
            if remove_startup_shortcut():
                self.log_message("✅ Removed from Windows startup", "success")
            else:
                self.log_message("❌ Failed to remove from startup", "error")
                self.startup_var.set(True)

    def update_startup_checkbox(self):
        """Update startup checkbox state"""
        try:
            startup_folder = winshell.startup()
            shortcut_path = os.path.join(
                startup_folder, "Campaign Fetcher.lnk")
            self.startup_var.set(os.path.exists(shortcut_path))
        except:
            self.startup_var.set(False)

    def view_log_file(self):
        """Open the log file in default editor"""
        try:
            log_path = "background_scheduler.log"
            if os.path.exists(log_path):
                os.startfile(log_path)
            else:
                self.log_message("📭 No log file found yet", "info")
        except Exception as e:
            self.log_message(f"❌ Failed to open log file: {e}", "error")

    def refresh_log_display(self):
        """Refresh the log display in the UI"""
        try:
            log_path = "background_scheduler.log"
            if os.path.exists(log_path):
                with open(log_path, "r", encoding="utf-8") as f:
                    content = f.read()
                self.log_text.delete("1.0", "end")
                self.log_text.insert("1.0", content)
                self.log_text.see("end")
            else:
                self.log_text.delete("1.0", "end")
                self.log_text.insert("1.0", "No log entries yet...")
        except Exception as e:
            self.log_text.delete("1.0", "end")
            self.log_text.insert("1.0", f"Error reading log: {e}")

    def on_closing(self):
        """Handle application closing"""
        if self.background_mode:
            # If in background mode, just hide the window
            self.app.withdraw()
            return

        # Otherwise, properly close the application
        if self.is_running:
            self.stop_scheduler()
        if self.background_mode:
            self.stop_background_operation()
        self.save_config()
        self.app.destroy()

    def console_mode(self):
        """Fallback to console mode"""
        print("Modern UI requires customtkinter. Using console mode...")
        # Console implementation would go here


def main():
    """Main entry point"""
    global requests

    # Check command line arguments
    background_mode = "--background" in sys.argv or "-b" in sys.argv

    # Import after installation
    import requests

    if background_mode:
        # Run in background mode directly
        run_in_background()
    else:
        # Start with UI
        app = ModernSchedulerUI()
        app.background_mode = background_mode
        app.create_modern_ui()


if __name__ == "__main__":
    main()

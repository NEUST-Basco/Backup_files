import os
import zipfile
from datetime import datetime
from plyer import notification
import schedule
import time
import sys
from win32com.client import Dispatch
import winshell

BACKUP_DIR = "D:/Backups"
SOURCE_FOLDER = os.path.expanduser("~/Documents/system")

BACKUP_TIME = "12:00"   # 12:00 AM
LOG_FILE = os.path.join(BACKUP_DIR, "backup_log.txt")
SHORTCUT_NAME = "DailyBackup.lnk"

if not os.path.exists(BACKUP_DIR):
    os.makedirs(BACKUP_DIR)


def add_to_startup():
    startup = winshell.startup()
    shortcut_path = os.path.join(startup, SHORTCUT_NAME)
    target = sys.executable
    script_path = os.path.abspath(sys.argv[0])

    if getattr(sys, 'frozen', False):
        target = script_path

    if not os.path.exists(shortcut_path):
        shell = Dispatch('WScript.Shell')
        shortcut = shell.CreateShortCut(shortcut_path)
        shortcut.Targetpath = target
        shortcut.WorkingDirectory = os.path.dirname(script_path)
        shortcut.Arguments = "" if getattr(sys, 'frozen', False) else f'"{script_path}"'
        shortcut.save()

add_to_startup()


def auto_backup():
    if not os.path.exists(SOURCE_FOLDER):
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(f"{datetime.now()}: Source folder not found: {SOURCE_FOLDER}\n")
        return

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    zip_name = f"backup_{timestamp}.zip"
    zip_path = os.path.join(BACKUP_DIR, zip_name)

    with zipfile.ZipFile(zip_path, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for root_dir, dirs, files in os.walk(SOURCE_FOLDER):
            for file in files:
                full_path = os.path.join(root_dir, file)
                arcname = os.path.relpath(full_path, SOURCE_FOLDER)
                zipf.write(full_path, arcname)


    try:
        notification.notify(
            title="Backup Complete",
            message=f"Backup saved to:\n{zip_path}",
            timeout=5
        )
    except:
        pass

    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(f"{datetime.now()}: Backup completed -> {zip_path}\n")

try:
    schedule.every().day.at(BACKUP_TIME).do(auto_backup)
except schedule.ScheduleValueError as e:
    print(f"Error: Invalid BACKUP_TIME format ({BACKUP_TIME}) → {e}")
    sys.exit(1)

print(f"Daily backup scheduled at {BACKUP_TIME}. Script is running...")

while True:
    schedule.run_pending()
    time.sleep(30)
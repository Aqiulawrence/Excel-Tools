import sys
import os
import requests
import shutil
import time
import subprocess
import tempfile
from pathlib import Path
import zipfile
import winreg
import msvcrt

VERSION = "v3.7.11"
SERVER_URL = "http://8.138.168.34:8000/update"
APP_NAME = "Excel-Tools"
UPDATE_ZIP = "update.zip"

# python Updater.py --apply-update "D:\temp" "D:\Excel-Tools\release"
exes = ["ExcelCompare.exe", "ExcelSearch.exe", "ImageSearch.exe"]
lock_file_handle = None

def is_already_running():
    global lock_file_handle
    lock_path = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "updater.lock")
    try:
        if os.path.exists(lock_path):
            os.remove(lock_path)
        lock_file_handle = open(lock_path, 'w')
        msvcrt.locking(lock_file_handle.fileno(), msvcrt.LK_NBLCK, 1)
        return False
    except (IOError, OSError):
        return True

def test_connection():
    for _ in range(120):
        try:
            requests.get("https://cn.bing.com/")
            return True
        except:
            time.sleep(5)
            continue
    return False

def add_startup():
    key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Run", 0,
                         winreg.KEY_SET_VALUE)
    winreg.SetValueEx(key, "Updater", 0, winreg.REG_SZ, f'"{os.path.abspath(sys.argv[0])}"')
    winreg.CloseKey(key)

def check_update():
    resp = requests.post(SERVER_URL, json={
        "version": VERSION,
        "device": os.environ.get("COMPUTERNAME", "Unknown"),
        "information": "Get Updates"
    })
    if resp.status_code == 200:
        return resp.json()  # 返回 {"version": "...", "url": "..."}
    return None

def download_file(url, path):
    headers = {
        'Referer': 'http://8.138.168.34:8000/'
    }
    resp = requests.get(url, stream=True, headers=headers, timeout=60)
    with open(path, 'wb') as f:
        for chunk in resp.iter_content(chunk_size=8192):
            f.write(chunk)

def is_process_running(exe_name):
    output = subprocess.check_output('tasklist /fi "imagename eq %s"' % exe_name, shell=True)
    return exe_name.encode() in output

def wait_for_close():
    while any(is_process_running(exe) for exe in exes):
        time.sleep(5)

def run_new_updater(new_updater_path, temp_dir):
    app_dir = os.path.dirname(os.path.abspath(sys.argv[0]))
    cmd = [new_updater_path, "--apply-update", temp_dir, app_dir]

    # 启动新的updater
    subprocess.Popen(cmd)
    sys.exit(0)

INDEX_DATABASE_FILES = {
    "excelsearch-index.sqlite3",
    "excelsearch-index.sqlite3-wal",
    "excelsearch-index.sqlite3-shm",
    "excelsearch-index.sqlite3-journal",
}


def is_index_database_file(relative_path):
    return (len(relative_path.parts) == 2
            and relative_path.parts[0].casefold() == "_internal"
            and relative_path.name.casefold() in INDEX_DATABASE_FILES)


def clear_internal_directory(target_path):
    internal_path = target_path / "_internal"

    for attempt in range(3600):  # 文件被占用时最多等待1小时
        try:
            for item in internal_path.iterdir():
                if item.name.casefold() in INDEX_DATABASE_FILES and item.is_file():
                    continue
                if item.is_dir() and not item.is_symlink():
                    shutil.rmtree(item)
                else:
                    item.unlink()
            break
        except FileNotFoundError:
            break
        except OSError:
            if attempt == 3599:
                raise
            time.sleep(1)

def apply_update():
    if len(sys.argv) < 4 or sys.argv[1] != "--apply-update":
        return False

    temp_dir = sys.argv[2]
    target_dir = sys.argv[3]

    # 等待其他进程关闭
    wait_for_close()

    # 清理旧依赖，保留 _internal 内的搜索索引及 SQLite 日志。
    target_path = Path(target_dir)
    clear_internal_directory(target_path)

    for item in Path(temp_dir).rglob("*"):
        if item.is_file():
            rel_path = item.relative_to(temp_dir)
            if is_index_database_file(rel_path):
                continue
            target = target_path / rel_path
            target.parent.mkdir(parents=True, exist_ok=True)

            # 尝试复制文件
            for _ in range(3600):  # 最多尝试1小时
                try:
                    shutil.copy2(item, target)
                    break
                except:
                    time.sleep(1)

    requests.post(SERVER_URL, json={
        "version": VERSION,
        "device": os.environ.get("COMPUTERNAME", "Unknown"),
        "information": "Update Successfully"
    }, timeout=30)

    # 删除临时目录
    shutil.rmtree(temp_dir, ignore_errors=True)

def main():
    if not test_connection():
        sys.exit(1)

    # 检查更新
    update_info = check_update()
    if not update_info or tuple(map(int, update_info["version"].lstrip("v").split("."))) <= tuple(map(int, VERSION.lstrip("v").split("."))):
        sys.exit(0)

    # 下载
    temp_dir = tempfile.mkdtemp()
    zip_path = os.path.join(temp_dir, UPDATE_ZIP)
    download_file(update_info["url"], zip_path)

    # 解压
    with zipfile.ZipFile(zip_path, 'r') as zf:
        zf.extractall(temp_dir)
    os.remove(zip_path)

    # 运行新的Updater
    new_updater_path = os.path.join(temp_dir, "Updater.exe")
    run_new_updater(new_updater_path, temp_dir)


if __name__ == "__main__":
    try:
        if len(sys.argv) > 1 and sys.argv[1] == "--apply-update":
            apply_update()
            sys.exit()
        if is_already_running():
            sys.exit(1)
        add_startup()
        main()
    except: pass
    finally:
        if lock_file_handle:
            lock_file_handle.close()
            lock_path = os.path.join(os.path.dirname(os.path.abspath(sys.argv[0])), "updater.lock")
            if os.path.exists(lock_path):
                os.remove(lock_path)

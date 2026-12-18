# -*- coding: utf-8 -*-
"""程式內檢查更新（比照 land-report-generator）：
- 原始碼版：git pull --ff-only
- 打包 exe 版：查 GitHub Releases 最新版，下載新 exe 替換舊檔（需先在 version.py 填 GITHUB_REPO）
"""
import json
import os
import shutil
import subprocess
import sys
import threading
import urllib.request

BASE_DIR = (os.path.dirname(os.path.abspath(sys.executable))
            if getattr(sys, "frozen", False)
            else os.path.dirname(os.path.abspath(__file__)))
EXE_NAME = "cashier-voucher.exe"
# 使用者資料檔：更新時絕不覆蓋（git pull 不會動未追蹤檔、exe 更新只換 exe 本體），更新前再備份一份 .bak
USER_DATA_FILES = ("forms.json", "settings.json")


def _backup_user_data():
    for name in USER_DATA_FILES:
        src = os.path.join(BASE_DIR, name)
        if os.path.isfile(src):
            try:
                shutil.copyfile(src, src + ".bak")
            except Exception:
                pass


def _run_git_pull():
    flags = subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0
    before = subprocess.run(["git", "rev-parse", "HEAD"], cwd=BASE_DIR,
                            capture_output=True, text=True, creationflags=flags)
    if before.returncode != 0:
        return False, "這個資料夾不是 git 版，無法自動更新。\n請改用「更新程式.bat」，或重新下載最新版。"
    _backup_user_data()
    pull = subprocess.run(["git", "pull", "--ff-only"], cwd=BASE_DIR,
                          capture_output=True, text=True, creationflags=flags)
    if pull.returncode != 0:
        return False, "更新失敗，可能是網路或本機有未提交的修改。\n\n" + (pull.stderr or pull.stdout)
    after = subprocess.run(["git", "rev-parse", "HEAD"], cwd=BASE_DIR,
                           capture_output=True, text=True, creationflags=flags)
    if before.stdout.strip() == after.stdout.strip():
        return True, "已經是最新版，不需要更新。"
    return True, "更新完成，請重新開啟程式讓新版生效。"


def _version_tuple(text):
    parts = []
    for piece in str(text).lstrip("vV").split("."):
        digits = "".join(ch for ch in piece if ch.isdigit())
        parts.append(int(digits) if digits else 0)
    return tuple(parts)


def _update_exe_from_releases():
    """exe 版：比對 GitHub Releases 最新版，有新版就下載替換。回傳 (ok, 訊息, 是否已更新)。"""
    from version import APP_VERSION, BUILD_NUMBER, GITHUB_REPO
    if not GITHUB_REPO:
        return False, ("exe 版自動更新需先設定 GitHub Releases。\n"
                       "請先到 GitHub 下載最新版 exe 覆蓋。"), False
    api = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
    request = urllib.request.Request(api, headers={"User-Agent": "cashier-voucher-updater"})
    try:
        with urllib.request.urlopen(request, timeout=20) as response:
            release = json.load(response)
    except Exception as exc:
        return False, f"查詢最新版失敗，請確認網路連線。\n{exc}", False

    tag = release.get("tag_name", "")
    # tag 格式 v{版本}-build{編號}，例如 v1.1.0-build12
    remote_version, _, remote_build = tag.partition("-build")
    try:
        remote_build_no = int(remote_build) if remote_build else 0
    except ValueError:
        remote_build_no = 0
    if (_version_tuple(remote_version), remote_build_no) <= \
            (_version_tuple(APP_VERSION), BUILD_NUMBER):
        return True, "已經是最新版，不需要更新。", False

    asset = next((a for a in release.get("assets", [])
                  if a.get("name") == EXE_NAME), None)
    if asset is None:
        return False, f"最新版 {tag} 沒有附 {EXE_NAME}，請到 GitHub 手動下載。", False

    _backup_user_data()
    current_exe = os.path.abspath(sys.executable)
    new_path = current_exe + ".new"
    old_path = current_exe + ".old"
    try:
        request = urllib.request.Request(asset["browser_download_url"],
                                         headers={"User-Agent": "cashier-voucher-updater"})
        with urllib.request.urlopen(request, timeout=120) as response, \
                open(new_path, "wb") as out:
            while True:
                chunk = response.read(1024 * 256)
                if not chunk:
                    break
                out.write(chunk)
        if os.path.exists(old_path):
            os.remove(old_path)
        os.replace(current_exe, old_path)   # 執行中的 exe 可改名，不可覆寫
        try:
            os.replace(new_path, current_exe)
        except Exception:
            os.replace(old_path, current_exe)  # 失敗還原
            raise
    except Exception as exc:
        return False, f"下載或替換新版失敗，舊版未受影響。\n{exc}", False
    return True, f"已更新到 {tag}。", True


def check_for_updates(parent=None):
    """背景執行更新檢查，結果以對話框顯示；exe 版更新成功可選擇立即重新啟動。"""
    from tkinter import messagebox

    def show(ok, msg, updated=False):
        if updated and parent is not None:
            if messagebox.askyesno("檢查更新", msg + "\n要立即重新啟動程式嗎？", parent=parent):
                subprocess.Popen([os.path.abspath(sys.executable)], cwd=BASE_DIR)
                parent.destroy()
            return
        messagebox.showinfo("檢查更新", msg, parent=parent)

    def work():
        updated = False
        if getattr(sys, "frozen", False):
            try:
                ok, msg, updated = _update_exe_from_releases()
            except Exception as exc:  # 保底，不讓更新檢查弄掛程式
                ok, msg = False, f"更新檢查失敗：{exc}"
        else:
            try:
                ok, msg = _run_git_pull()
            except FileNotFoundError:
                ok, msg = False, "找不到 git，請先安裝 Git 後再試，或改用「更新程式.bat」。"

        if parent is not None:
            parent.after(0, lambda: show(ok, msg, updated))
        else:
            show(ok, msg, updated)

    threading.Thread(target=work, daemon=True).start()

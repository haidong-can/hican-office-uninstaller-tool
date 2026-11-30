# -*- coding: utf-8 -*-
"""
Office 彻底卸载工具
=========================================
基于 Microsoft 官方「获取帮助命令行版本（原 SaRA 企业版）」的 OfficeScrubScenario 方案：
  GetHelpCmd.exe / SaRAcmd.exe -S OfficeScrubScenario -AcceptEula [-OfficeVersion <版本>]

参考文档：
  https://learn.microsoft.com/zh-cn/troubleshoot/microsoft-365/admin/miscellaneous/assistant-office-uninstall
  https://learn.microsoft.com/zh-cn/troubleshoot/microsoft-365/miscellaneous/sara-command-line-version

功能：
  1. 自动下载/更新官方命令行引擎（支持手动指定本地解压目录）
  2. 自动检测本机已安装的 Office 版本
  3. 一键卸载全部版本，或按 M365/2021/2019/2016/2013/2010/2007 定向卸载
  4. 实时日志、官方退出码解读、完成后提醒重启
"""

import ctypes
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import time
import tkinter as tk
import webbrowser
import winreg
import zipfile
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

APP_AUTHOR = "小张同学"
APP_VERSION = "1.0.0"
APP_TITLE = "Office 彻底卸载工具（基于 Microsoft SaRA）"
SARA_URL = "https://aka.ms/SaRA_EnterpriseVersionFiles"
DOC_URL = "https://learn.microsoft.com/zh-cn/troubleshoot/microsoft-365/admin/miscellaneous/assistant-office-uninstall"
SUPPORTED_VERSIONS = ["All", "M365", "2024", "2021", "2019", "2016", "2013", "2010", "2007"]
ENGINE_NAMES = ("gethelpcmd.exe", "saracmd.exe")
STALE_DAYS = 30  # 官方工具每个版本自生成之日起 90 天失效，30 天起提示更新

# 微软文档中列出的、会阻止卸载方案运行的 Office 进程
OFFICE_PROCESSES = [
    "lync.exe", "winword.exe", "excel.exe", "msaccess.exe", "mstore.exe",
    "infopath.exe", "setlang.exe", "msouc.exe", "ois.exe", "onenote.exe",
    "outlook.exe", "powerpnt.exe", "mspub.exe", "groove.exe", "visio.exe",
    "winproj.exe", "graph.exe", "teams.exe",
]

if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent
SARA_DIR = APP_DIR / "SaRA"
SARA_ZIP = SARA_DIR / "SaRA_Enterprise.zip"
META_FILE = SARA_DIR / "download_info.json"
LOG_DIR = APP_DIR / "logs"

EXIT_HELP = {
    "00": ("卸载成功完成。建议立即重启电脑以完成剩余清理任务。", "ok"),
    "0": ("卸载成功完成。建议立即重启电脑以完成剩余清理任务。", "ok"),
    "06": ("检测到 Office 程序正在运行，方案已退出。请关闭全部 Office 程序后重试。", "err"),
    "68": ("未找到 Office 产品，或未指定 -OfficeVersion。请确认版本选择后重试。", "err"),
    "-07": ("未找到已安装的 Office 版本。请改用完整版 SaRA 或在下拉框中选择正确版本。", "err"),
    "08": ("检测到多个 Office 版本但未指定版本。请选择“全部版本”或指定单一版本。", "err"),
    "09": ("卸载失败。建议使用完整版 SaRA（aka.ms/SaRA_Home）并查看日志排查。", "err"),
    "10": ("SaRA 需要管理员权限。请右键本工具选择“以管理员身份运行”。", "err"),
    "66": ("指定的 Office 版本与检测到的版本不匹配。请重新选择版本。", "err"),
    "67": ("指定的 Office 版本无效。请选择下拉框中的有效版本。", "err"),
}


def is_admin():
    try:
        return ctypes.windll.shell32.IsUserAnAdmin() != 0
    except Exception:
        return False


def elevate():
    """非管理员运行时，通过 UAC 重新以管理员身份启动自身。"""
    exe = sys.executable
    args = " ".join('"' + a + '"' for a in sys.argv)
    try:
        rc = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, args, None, 1)
        return rc > 32
    except Exception:
        return False


def find_sara_cmd(folder=None):
    """兼容新版 GetHelpCmd.exe 与旧版 SaRAcmd.exe，优先使用新版。"""
    base = Path(folder) if folder else SARA_DIR
    if not base.exists():
        return None
    files = [p for p in base.rglob("*") if p.is_file() and p.name.lower() in ENGINE_NAMES]
    for name in ENGINE_NAMES:
        for p in files:
            if p.name.lower() == name:
                return p
    return None


def sara_meta():
    try:
        return json.loads(META_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def sara_age_days():
    meta = sara_meta()
    ts = meta.get("downloaded_at")
    if not ts:
        return None
    return (time.time() - float(ts)) / 86400.0


def safe_extract(zip_path, dest):
    """解压时阻止 zip-slip 路径穿越。"""
    dest = dest.resolve()
    with zipfile.ZipFile(zip_path) as zf:
        for member in zf.infolist():
            target = (dest / member.filename).resolve()
            if os.path.commonpath([str(dest), str(target)]) != str(dest):
                raise RuntimeError("压缩包包含非法路径，已拒绝解压：" + member.filename)
        zf.extractall(dest)


def download_sara(log):
    """下载并解压微软官方命令行引擎，返回 GetHelpCmd.exe / SaRAcmd.exe 路径。"""
    SARA_DIR.mkdir(parents=True, exist_ok=True)
    tmp = SARA_DIR / "SaRA_Enterprise.zip.part"
    log("正在从微软官方地址下载 SaRA 企业版…", "info")
    log(SARA_URL, "info")
    req = Request(SARA_URL, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"})
    try:
        with urlopen(req, timeout=60) as resp, open(tmp, "wb") as f:
            total = int(resp.headers.get("Content-Length") or 0)
            done = 0
            last_report = 0
            while True:
                chunk = resp.read(1024 * 512)
                if not chunk:
                    break
                f.write(chunk)
                done += len(chunk)
                if total and done - last_report > 5 * 1024 * 1024:
                    last_report = done
                    log("  已下载 %.1f / %.1f MB" % (done / 1048576, total / 1048576), "info")
            if total and done < total * 0.5:
                raise RuntimeError("下载内容不完整（%.1f / %.1f MB）" % (done / 1048576, total / 1048576))
    except (HTTPError, URLError, TimeoutError, OSError) as e:
        try:
            tmp.unlink(missing_ok=True)
        except Exception:
            pass
        raise RuntimeError(
            "下载失败：%s。请在浏览器打开 %s 手动下载 zip 并解压，"
            "然后点击“选择本地 SaRA 目录”指定解压文件夹。" % (e, SARA_URL)
        )

    try:
        SARA_ZIP.unlink(missing_ok=True)
    except Exception:
        pass
    shutil.move(str(tmp), str(SARA_ZIP))
    log("下载完成（%.1f MB），正在解压…" % (SARA_ZIP.stat().st_size / 1048576), "info")
    try:
        safe_extract(SARA_ZIP, SARA_DIR)
    except (zipfile.BadZipFile, RuntimeError, OSError) as e:
        raise RuntimeError("解压失败：%s。请手动下载解压后使用“选择本地 SaRA 目录”。" % e)

    cmd = find_sara_cmd()
    if not cmd:
        raise RuntimeError("压缩包内未找到 GetHelpCmd.exe / SaRAcmd.exe，请手动下载解压后指定目录。")
    META_FILE.write_text(
        json.dumps({"downloaded_at": time.time(), "source": SARA_URL, "exe": cmd.name},
                   ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    log("SaRA 引擎已就绪：%s" % cmd, "ok")
    return cmd


def detect_office_versions():
    """从注册表检测已安装的 Office 版本，返回 SaRA 可识别的版本标签列表。"""
    found = set()

    def from_name(name):
        n = str(name).lower()
        if "microsoft 365" in n or "office 365" in n or "o365" in n:
            found.add("M365")
        for year in ("2024", "2021", "2019", "2016", "2013", "2010", "2007"):
            if year in n:
                found.add(year)

    try:
        key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE,
                             r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration")
        val, _ = winreg.QueryValueEx(key, "ProductReleaseIds")
        s = str(val).lower()
        if "o365" in s or "office365" in s or "microsoft365" in s:
            found.add("M365")
        if "office2021" in s or "office16" in s and "2021" in s:
            found.add("2021")
        for token, ver in (("office2024", "2024"), ("office2019", "2019"), ("office2016", "2016"),
                           ("office15", "2013"), ("office14", "2010"), ("office12", "2007")):
            if token in s:
                found.add(ver)
        winreg.CloseKey(key)
    except (OSError, FileNotFoundError):
        pass

    locations = [
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"),
        (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall"),
    ]
    for hive, path in locations:
        try:
            key = winreg.OpenKey(hive, path)
        except OSError:
            continue
        i = 0
        while True:
            try:
                sub = winreg.EnumKey(key, i)
                i += 1
            except OSError:
                break
            try:
                sk = winreg.OpenKey(key, sub)
                name, _ = winreg.QueryValueEx(sk, "DisplayName")
                lower = str(name).lower()
                if ("office" in lower or "microsoft 365" in lower or
                        "visio" in lower or "project" in lower or "sharepoint" in lower):
                    from_name(name)
                winreg.CloseKey(sk)
            except OSError:
                continue
        winreg.CloseKey(key)

    order = ["M365", "2024", "2021", "2019", "2016", "2013", "2010", "2007"]
    return [v for v in order if v in found]


def running_office_processes():
    """用 tasklist 获取正在运行的 Office 进程名。"""
    try:
        out = subprocess.run(
            ["tasklist", "/FO", "CSV", "/NH"],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            creationflags=subprocess.CREATE_NO_WINDOW, timeout=20,
        ).stdout.lower()
        return [p for p in OFFICE_PROCESSES if p in out]
    except Exception:
        return []


def interpret_exit(returncode, output):
    """根据官方退出码表给出可读结论。"""
    codes = []
    if returncode is not None:
        codes.append(str(returncode))
    for code in EXIT_HELP:
        if re.search(r"(?<!\d)" + re.escape(code) + r"\s*[：:]\s*(?:成功|Office|找不到|发现|无法|SaRA|指定|需要|请)", output):
            codes.append(code)
    for code in codes:
        if code in EXIT_HELP:
            return EXIT_HELP[code]
    if returncode == 0:
        return ("方案执行结束（未返回明确代码）。请检查日志并重启电脑。", "warn")
    return ("方案以退出码 %s 结束，详情请查看日志。" % returncode, "err")


class App:
    def __init__(self, root):
        self.root = root
        self.q = queue.Queue()
        self.prep_lock = threading.Lock()
        self.manual_sara = None
        self.busy = False
        self.stop_flag = threading.Event()
        self.log_path = None
        root.title(APP_TITLE)
        root.geometry("920x720")
        root.minsize(820, 640)

        LOG_DIR.mkdir(parents=True, exist_ok=True)
        self.log_path = LOG_DIR / ("tool_%s.log" % datetime.now().strftime("%Y%m%d_%H%M%S"))
        self._log_fh = open(self.log_path, "a", encoding="utf-8")

        self.aborted = False
        self.detected_versions = []
        self._build_ui()
        self.root.after(100, self._drain)
        self.root.after(200, lambda: self._redetect())
        self.log("工具启动。卸载引擎：Microsoft 获取帮助命令行版（OfficeScrubScenario）。")
        self.log("日志文件：%s" % self.log_path)
        if not is_admin():
            self.log("当前不是管理员权限，正在尝试提权…", "warn")
            if elevate():
                self.aborted = True
                return
            self.log("提权失败。请关闭本工具后右键选择“以管理员身份运行”。", "err")
        self._refresh_status()
        threading.Thread(target=self._prepare, daemon=True).start()

    # ---------------- UI ----------------
    def _build_ui(self):
        style = ttk.Style()
        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 15, "bold"))
        style.configure("Sub.TLabel", font=("Microsoft YaHei UI", 9), foreground="#555555")
        style.configure("Warn.TLabel", font=("Microsoft YaHei UI", 9), foreground="#b00020")
        style.configure("Big.TButton", font=("Microsoft YaHei UI", 10), padding=8, relief="flat")

        main = ttk.Frame(self.root, padding=14)
        main.pack(fill=tk.BOTH, expand=True)

        ttk.Label(main, text="Office 彻底卸载工具", style="Title.TLabel").pack(anchor=tk.W)
        ttk.Label(main, text="调用微软官方 SaRA 引擎清理任意版本 Office（控制面板卸载残留也可处理）",
                  style="Sub.TLabel").pack(anchor=tk.W, pady=(2, 10))

        f1 = ttk.LabelFrame(main, text="第 1 步：准备官方卸载引擎", padding=10)
        f1.pack(fill=tk.X)
        self.sara_status = ttk.Label(f1, text="正在检查 SaRA 引擎…", wraplength=860)
        self.sara_status.pack(anchor=tk.W)
        row = ttk.Frame(f1)
        row.pack(anchor=tk.W, pady=(8, 0))
        ttk.Button(row, text="下载 / 更新 SaRA 引擎", command=self.on_update_sara).pack(side=tk.LEFT)
        ttk.Button(row, text="选择本地 SaRA 目录…", command=self.on_choose_folder).pack(side=tk.LEFT, padx=8)
        ttk.Button(row, text="打开官方说明", command=lambda: webbrowser.open(DOC_URL)).pack(side=tk.LEFT)

        f2 = ttk.LabelFrame(main, text="第 2 步：选择要卸载的 Office 版本", padding=10)
        f2.pack(fill=tk.X, pady=(10, 0))
        self.detect_label = ttk.Label(f2, text="正在检测已安装的 Office…", wraplength=860)
        self.detect_label.pack(anchor=tk.W)
        row2 = ttk.Frame(f2)
        row2.pack(anchor=tk.W, pady=(8, 0))
        ttk.Label(row2, text="卸载范围：").pack(side=tk.LEFT)
        self.version_var = tk.StringVar()
        self.version_cb = ttk.Combobox(row2, textvariable=self.version_var, state="readonly", width=38)
        self.version_cb["values"] = self._version_options([])
        self.version_cb.current(0)
        self.version_cb.pack(side=tk.LEFT)
        ttk.Button(row2, text="重新检测", command=self.on_redetect).pack(side=tk.LEFT, padx=8)
        ttk.Label(f2, text="提示：带 [已安装] 的选项为启动时检测到的版本；不确定时直接选“全部版本”。",
                  style="Sub.TLabel").pack(anchor=tk.W, pady=(6, 0))

        warn = ttk.Label(main, text="⚠ 警告：卸载不可撤销，将清除 Office 程序、许可与相关设置。请先保存文件，关闭所有 Office 程序。",
                         style="Warn.TLabel", wraplength=860)
        warn.pack(anchor=tk.W, pady=(10, 6))

        f3 = ttk.Frame(main)
        f3.pack(fill=tk.X)
        self.uninstall_btn = ttk.Button(f3, text="一键彻底卸载", style="Big.TButton",
                                        width=24, command=self.on_uninstall)
        self.uninstall_btn.pack(side=tk.LEFT, padx=(0, 10))
        self.close_btn = ttk.Button(f3, text="关闭正在运行的 Office 进程", style="Big.TButton",
                                    width=24, command=self.on_close_office)
        self.close_btn.pack(side=tk.LEFT, padx=(0, 10))
        self.logs_btn = ttk.Button(f3, text="打开日志目录", style="Big.TButton",
                                   width=24, command=self.on_open_logs)
        self.logs_btn.pack(side=tk.LEFT)

        self.log_box = scrolledtext.ScrolledText(main, height=16, wrap=tk.WORD,
                                                 font=("Consolas", 10), state=tk.DISABLED)
        self.log_box.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        self.log_box.tag_config("ok", foreground="#137333")
        self.log_box.tag_config("err", foreground="#c5221f")
        self.log_box.tag_config("warn", foreground="#b06000")
        self.log_box.tag_config("cmd", foreground="#1a73e8")

        self.status_var = tk.StringVar(value="就绪")
        footer = ttk.Frame(main)
        footer.pack(fill=tk.X, pady=(6, 0))
        ttk.Label(footer, textvariable=self.status_var, style="Sub.TLabel",
                  anchor=tk.W).pack(side=tk.LEFT)
        ttk.Label(footer, text="© %s %s" % (APP_AUTHOR, APP_VERSION),
                  style="Sub.TLabel", anchor=tk.E).pack(side=tk.RIGHT)

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------------- 日志队列 ----------------
    def log(self, msg, tag="info"):
        stamp = datetime.now().strftime("%H:%M:%S")
        self.q.put(("LOG", "[%s] %s" % (stamp, msg), tag))

    def status(self, text):
        self.q.put(("STATUS", text))

    def _drain(self):
        try:
            while True:
                item = self.q.get_nowait()
                kind = item[0]
                if kind == "LOG":
                    _, text, tag = item
                    self.log_box.configure(state=tk.NORMAL)
                    self.log_box.insert(tk.END, text + "\n", tag if tag in ("ok", "err", "warn", "cmd") else None)
                    self.log_box.see(tk.END)
                    self.log_box.configure(state=tk.DISABLED)
                    try:
                        self._log_fh.write(text + "\n")
                        self._log_fh.flush()
                    except Exception:
                        pass
                elif kind == "STATUS":
                    self.status_var.set(item[1])
                elif kind == "ENABLE":
                    self.busy = item[1]
                    state = tk.DISABLED if item[1] else tk.NORMAL
                    self.uninstall_btn.configure(state=state)
                    self.close_btn.configure(state=state)
                elif kind == "SARA_TEXT":
                    self.sara_status.configure(text=item[1])
                elif kind == "RESULT":
                    self._show_result(item[1])
        except queue.Empty:
            pass
        self.root.after(120, self._drain)

    def _show_result(self, result):
        success, text = result
        if success:
            reboot = messagebox.askyesno(
                "卸载完成",
                text + "\n\n建议立即重启以完成清理。是否现在重启？（30 秒后自动重启，可用 shutdown /a 取消）",
            )
            if reboot:
                try:
                    subprocess.run(["shutdown", "/r", "/t", "30", "/c", "Office 卸载完成，30 秒后重启。"],
                                   creationflags=subprocess.CREATE_NO_WINDOW, check=False)
                except Exception as e:
                    self.log("触发重启失败：%s" % e, "err")
        else:
            messagebox.showwarning("卸载未完成", text)

    # ---------------- 状态 ----------------
    def _current_cmd(self):
        if self.manual_sara:
            return self.manual_sara
        return find_sara_cmd()

    def _refresh_status(self):
        cmd = self._current_cmd()
        if not cmd:
            self.q.put(("SARA_TEXT", "状态：未找到 SaRA 引擎，正在准备或请手动下载/指定目录。"))
            self.status("等待 SaRA 引擎")
            return
        age = sara_age_days()
        age_text = ("（下载于 %.0f 天前）" % age) if age is not None else ""
        warn_text = "，建议更新（官方工具 90 天后会失效）" if age is not None and age >= STALE_DAYS else ""
        text = "状态：引擎已就绪 — %s%s%s" % (cmd, age_text, warn_text)
        self.q.put(("SARA_TEXT", text))
        self.status("SaRA 引擎就绪")

    def _prepare(self, force=False):
        with self.prep_lock:
            cmd = self._current_cmd()
            age = sara_age_days()
            need = force or not cmd or (age is not None and age >= STALE_DAYS and not self.manual_sara)
            if not need:
                self.log("SaRA 引擎已是最新可用状态。")
                self.root.after(0, self._refresh_status)
                return
            self.status("正在下载/更新 SaRA 引擎…")
            try:
                self.manual_sara = None
                download_sara(self.log)
                self.root.after(0, self._refresh_status)
            except Exception as e:
                self.log(str(e), "err")
                self.status("SaRA 引擎不可用 — 请手动下载或指定目录")
                self.root.after(0, self._refresh_status)

    @staticmethod
    def _version_option(v):
        return "仅卸载 Microsoft 365 / Office 365" if v == "M365" else "仅卸载 Office " + v

    def _version_options(self, detected):
        options = ["全部版本（All，一键彻底卸载）"]
        for v in SUPPORTED_VERSIONS[1:]:
            option = self._version_option(v)
            options.append(option + " [已安装]" if v in detected else option)
        return options

    def _refresh_version_options(self):
        current = self.version_var.get().replace(" [已安装]", "")
        options = self._version_options(self.detected_versions)
        self.version_cb["values"] = options
        for i, option in enumerate(options):
            if option.replace(" [已安装]", "") == current:
                self.version_cb.current(i)
                return
        if not current:
            self.version_cb.current(0)

    def _redetect(self):
        versions = detect_office_versions()
        self.detected_versions = versions
        if versions:
            text = "检测到已安装版本：" + "、".join(versions) + "（下拉列表中已标注 [已安装]；检测仅供参考，最终以实际选择为准）"
        else:
            text = "未在注册表中明确检测到 Office 版本（可能未安装，或为免注册表版本）。可直接选择“全部版本”。"
        self.detect_label.configure(text=text)
        self._refresh_version_options()
        return versions

    # ---------------- 事件 ----------------
    def on_redetect(self):
        self._redetect()

    def on_update_sara(self):
        if self.busy:
            return
        threading.Thread(target=self._prepare, args=(True,), daemon=True).start()

    def on_choose_folder(self):
        folder = filedialog.askdirectory(title="选择包含 GetHelpCmd.exe 或 SaRAcmd.exe 的文件夹")
        if not folder:
            return
        cmd = find_sara_cmd(folder)
        if not cmd:
            messagebox.showerror("未找到引擎", "所选文件夹中未找到 GetHelpCmd.exe / SaRAcmd.exe，请解压官方 zip 后选择解压目录。")
            return
        self.manual_sara = cmd
        self.log("已手动指定引擎：%s" % cmd, "ok")
        self._refresh_status()

    def on_open_logs(self):
        try:
            os.startfile(str(LOG_DIR))
        except Exception:
            messagebox.showinfo("日志目录", str(LOG_DIR))

    def on_close_office(self):
        procs = running_office_processes()
        if not procs:
            messagebox.showinfo("无需关闭", "未检测到正在运行的 Office 程序。")
            return
        if not messagebox.askyesno(
                "关闭 Office 进程",
                "检测到以下进程正在运行：\n" + "、".join(procs) +
                "\n\n强制关闭可能导致未保存的内容丢失。确认关闭？"):
            return
        killed = []
        for p in procs:
            r = subprocess.run(["taskkill", "/F", "/IM", p], capture_output=True,
                               creationflags=subprocess.CREATE_NO_WINDOW, check=False)
            if r.returncode == 0:
                killed.append(p)
        self.log("已关闭进程：" + ("、".join(killed) if killed else "无"), "warn")

    def on_uninstall(self):
        if self.busy:
            return
        if not is_admin():
            messagebox.showerror("权限不足", "请以管理员身份运行本工具（右键 → 以管理员身份运行）。")
            return
        cmd = self._current_cmd()
        if not cmd or not cmd.exists():
            messagebox.showerror("引擎缺失", "尚未找到 GetHelpCmd.exe / SaRAcmd.exe，请先下载更新或选择本地目录。")
            return

        selection = self.version_var.get()
        if selection.startswith("全部"):
            version = "All"
        else:
            m = re.search(r"(M365|20\d{2})", selection)
            if not m:
                messagebox.showerror("版本无效", "请从下拉列表中选择有效的卸载范围。")
                return
            version = m.group(1)

        if not messagebox.askyesno(
                "确认卸载",
                "即将执行操作：\n\n  %s -S OfficeScrubScenario -AcceptEula -OfficeVersion %s\n\n"
                "此操作不可撤销，将彻底删除 Office 及其配置。确认继续？" % (cmd.name, version)):
            return

        procs = running_office_processes()
        if procs and messagebox.askyesno(
                "Office 正在运行",
                "检测到 Office 进程：%s\n不关闭会导致卸载失败（退出码 06）。是否先强制关闭？" % "、".join(procs)):
            for p in procs:
                subprocess.run(["taskkill", "/F", "/IM", p], capture_output=True,
                               creationflags=subprocess.CREATE_NO_WINDOW, check=False)
            self.log("已强制关闭 Office 进程。", "warn")

        self.q.put(("ENABLE", True))
        self.status("正在卸载，请耐心等待…")
        self.stop_flag.clear()
        threading.Thread(target=self._run_uninstall, args=(cmd, version), daemon=True).start()

    def _run_uninstall(self, cmd, version):
        argv = [str(cmd), "-S", "OfficeScrubScenario", "-AcceptEula", "-OfficeVersion", version]
        self.log("执行命令：" + " ".join(argv), "cmd")
        output_lines = []
        try:
            proc = subprocess.Popen(
                argv, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                text=True, encoding="utf-8", errors="replace", bufsize=1,
                cwd=str(cmd.parent), creationflags=subprocess.CREATE_NO_WINDOW,
            )
            assert proc.stdout is not None
            for line in proc.stdout:
                line = line.rstrip("\r\n")
                if line:
                    output_lines.append(line)
                    self.log(line)
                    if self.stop_flag.is_set():
                        proc.terminate()
                        break
            rc = proc.wait(timeout=120)
        except Exception as e:
            self.log("调用卸载引擎时出错：%s" % e, "err")
            self.q.put(("RESULT", (False, "调用卸载引擎失败：%s" % e)))
            self.q.put(("ENABLE", False))
            self.status("卸载失败")
            return

        output = "\n".join(output_lines)
        message, tag = interpret_exit(rc, output)
        success = tag == "ok"
        self.log("卸载引擎退出码：%s" % rc, "ok" if success else "err")
        self.log(message, tag)
        self.q.put(("RESULT", (success, message)))
        self.q.put(("ENABLE", False))
        self.status("卸载完成" if success else "卸载未完成，请查看日志")

    def on_close(self):
        if self.busy and not messagebox.askokcancel("退出", "卸载正在进行中，确定要退出吗？"):
            return
        self.stop_flag.set()
        try:
            self._log_fh.close()
        except Exception:
            pass
        self.root.destroy()


def main():
    root = tk.Tk()
    app = App(root)
    if app.aborted:
        return
    root.mainloop()


if __name__ == "__main__":
    main()

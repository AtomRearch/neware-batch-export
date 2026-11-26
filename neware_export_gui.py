"""
Neware Batch Export Tool
Kami-style UI: warm parchment + ink-blue, serif hierarchy, EN/ZH toggle
"""

# ── Python 3.14 tkinter __repr__ recursion fix ───────────────────────
import tkinter as _tk
if hasattr(_tk.Misc, "__repr__") and _tk.Misc.__repr__ is not object.__repr__:
    _tk.Misc.__repr__ = lambda self: f"<{type(self).__name__}>"
del _tk

import customtkinter as ctk
from tkinter import filedialog, messagebox
import re, os, subprocess, threading, json, time, csv, zipfile
import logging
import queue
import sys
from email.message import EmailMessage
from html import escape

import export_settings as settings
from concurrent.futures import ThreadPoolExecutor, as_completed

# ── Appearance ───────────────────────────────────────────────────────
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

# Kami palette: warm parchment + ink-blue
C_BG      = "#F5F0E8"   # warm parchment
C_CARD    = "#FDFAF4"   # lighter parchment
C_BORDER  = "#D8D0BC"   # warm border
C_ACCENT  = "#4E80C0"   # light blue
C_ACCENT2 = "#EAF1FB"   # light blue tint
C_TEXT    = "#1A1A1A"
C_MUTED   = "#7A7060"   # warm gray
C_OK      = "#2D6A4F"
C_FAIL    = "#A53030"
C_SKIP    = "#8B6914"
C_INFO    = "#4E80C0"
C_LOG_BG  = "#EDE8DC"

# Fonts: serif-led (kami style), CN fallback
FONT_SERIF = ["Georgia", "Times New Roman", "serif"]
FONT_CN    = ["TsangerJinKai02", "STSong", "SimSun", "Microsoft YaHei"]
FONT_MONO  = ["Consolas", "Courier New", "monospace"]

def serif(size, weight="normal"):
    return ctk.CTkFont(family="Georgia", size=size,
                       weight="bold" if weight == "bold" else "normal")

def mono(size):
    return ctk.CTkFont(family="Consolas", size=size)

# ── i18n ─────────────────────────────────────────────────────────────
LANG = "en"

STRINGS = {
    "en": {
        "title":        "Neware Export",
        "cycle_mode":   "CYCLE MODE",
        "seg_labels":   ["Step Default", "Chg→Dchg", "Dchg→Chg", "Custom Step"],
        "input_paths":  "INPUT PATHS",
        "scan_folder":  "Scan Folder",
        "clear":        "Clear",
        "files_none":   "0 files",
        "files_n":      "{n} file",
        "files_n_pl":   "{n} files",
        "output_dir":   "OUTPUT",
        "same_folder":  "Same folder as source",
        "custom_dir":   "Custom:",
        "options":      "OPTIONS",
        "skip_existing":"Skip existing .xlsx",
        "workers":      "Workers:",
        "email_report": "Email report on finish",
        "export_btn":   "Export",
        "exporting":    "Exporting…",
        "clear_log":    "Clear",
        "log_title":    "LOG",
        "cycle_mode_current":   "Current BTS setting: {name}  (CycleMode = {val})",
        "sel_count":    "{n} selected",
        "add_selected": "Add selected",
        "cancel":       "Cancel",
        "path_hint":    'Tip: select files in Explorer → right-click → "Copy as path" → paste here\n"C:\\data\\experiment_01.ndax"\n"C:\\data\\experiment_02.ndax"',
        "no_files_warn":"No .ndax paths detected.",
        "missing_title":"Missing files",
        "missing_msg":  "{n} file(s) not found. Continue with the rest?",
        "btsda_title":  "BTSDA Running",
        "btsda_msg":    "BTSDA.exe is running, which may interfere with the export. Continue?",
        "no_outdir":    "Enter a custom output directory.",
        "log_start":    "▸  {n} files   mode: {mode}   workers: {w}",
        "log_ok":       "   ✓  {name}   {kb} KB  {cyc} cycles  ({s}s)",
        "log_ok_nokb":  "   ✓  {name}   {kb} KB  ({s}s)",
        "log_skip":     "   –  {name}  skipped",
        "log_fail":     "   ✗  {name}  FAILED",
        "log_done":     "\n   Done  {ok} exported  {fail} failed  {skip} skipped  {t}s",
        "log_csv":      "   Summary → {path}",
        "log_csv_err":  "   CSV failed: {e}",
        "log_email":    "   Sending email…",
        "log_email_ok": "   ✓ Email → {addr}",
        "log_email_err":"   ✗ Email failed: {e}",
        "progress":     "{done}/{total}   {t}s",
    },
    "zh": {
        "title":        "新威批量导出",
        "cycle_mode":   "循环统计方式",
        "seg_labels":   ["工步默认", "先充后放", "先放后充", "起始工步"],
        "input_paths":  "输入路径",
        "scan_folder":  "扫描文件夹",
        "clear":        "清空",
        "files_none":   "0 个文件",
        "files_n":      "{n} 个文件",
        "files_n_pl":   "{n} 个文件",
        "output_dir":   "输出目录",
        "same_folder":  "原文件同目录",
        "custom_dir":   "指定目录：",
        "options":      "选项",
        "skip_existing":"跳过已存在的 .xlsx",
        "workers":      "并行数：",
        "email_report": "完成后发邮件简报",
        "export_btn":   "开始导出",
        "exporting":    "导出中…",
        "clear_log":    "清空",
        "log_title":    "日志",
        "cycle_mode_current":   "当前 BTS 设置：{name}（CycleMode = {val}）",
        "sel_count":    "已选 {n} 个",
        "add_selected": "添加选中",
        "cancel":       "取消",
        "path_hint":    '提示：文件管理器多选文件 → 右击 → "复制为路径" → 粘贴到此处\n"C:\\data\\experiment_01.ndax"\n"C:\\data\\experiment_02.ndax"',
        "no_files_warn":"未识别到任何 .ndax 路径。",
        "missing_title":"部分文件缺失",
        "missing_msg":  "{n} 个文件不存在，继续导出其余文件？",
        "btsda_title":  "BTSDA 正在运行",
        "btsda_msg":    "检测到 BTSDA.exe 正在运行，可能影响导出。是否继续？",
        "no_outdir":    "请输入自定义输出目录。",
        "log_start":    "▸  {n} 个文件   方式：{mode}   并行：{w}",
        "log_ok":       "   ✓  {name}   {kb} KB  {cyc} 个循环  ({s}s)",
        "log_ok_nokb":  "   ✓  {name}   {kb} KB  ({s}s)",
        "log_skip":     "   –  {name}  已跳过",
        "log_fail":     "   ✗  {name}  失败",
        "log_done":     "\n   完成  {ok} 成功  {fail} 失败  {skip} 跳过  {t}s",
        "log_csv":      "   汇总 CSV → {path}",
        "log_csv_err":  "   CSV 写入失败：{e}",
        "log_email":    "   发送邮件中…",
        "log_email_ok": "   ✓ 邮件已发送 → {addr}",
        "log_email_err":"   ✗ 邮件发送失败：{e}",
        "progress":     "{done}/{total}   {t}s",
    },
}

SETTINGS_STRINGS = {'iconf_browse': ('Choose .iconf', '选择配置文件'),
 'iconf_default': ('Use default', '恢复默认'),
 'mail_setup': ('Email settings', '邮件设置'),
 'mail_host': ('SMTP server', 'SMTP 服务器'),
 'mail_port': ('SMTP port', 'SMTP 端口'),
 'mail_security': ('Encryption', '加密方式'),
 'mail_sender': ('Sender email', '发件人邮箱'),
 'mail_receiver': ('Recipient email', '收件人邮箱'),
 'mail_password': ('App password / SMTP code', '应用密码 / SMTP 授权码'),
 'mail_guide': ("1. Enable SMTP or create an app password in your mail provider's web settings. For QQ Mail, "
                'open Settings → Accounts / POP3/IMAP/SMTP and generate an authorization code.\n'
                "2. Enter your provider's SMTP settings and your own sender, recipient and authorization "
                'code. QQ Mail example: smtp.qq.com · 465 · SSL/TLS. Select STARTTLS if your provider '
                'specifies it (commonly port 587).\n'
                '3. Send a test email, then save and enable the email report. The code is encrypted for this '
                'Windows user. The report includes the export summary and CSV when available.',
                '1. 在发件邮箱的网页版设置中开启 SMTP 或生成应用密码。QQ 邮箱可在设置 → 账户 / POP3/IMAP/SMTP 中开启服务并生成授权码。\n'
                '2. 按邮箱服务商的要求填写服务器、端口和加密方式，再填自己的发件人、收件人及授权码。QQ 邮箱示例为 smtp.qq.com、465、SSL/TLS。服务商要求 STARTTLS '
                '时请选择该模式（常用端口 587）。\n'
                '3. 先发送测试邮件，再保存并勾选完成后发送简报。授权码按当前 Windows 用户加密保存。简报包含导出汇总，有 CSV 时会添加附件。'),
 'mail_save': ('Save', '保存'),
 'mail_test': ('Send test email', '发送测试邮件'),
 'mail_testing': ('Sending test email…', '正在发送测试邮件…'),
 'mail_test_ok': ('SMTP server accepted the test email. Check your inbox and spam folder.',
                  'SMTP 服务器已接受测试邮件，请查看收件箱和垃圾邮件。'),
 'mail_test_subject': ('NewareBatchExport SMTP test', 'NewareBatchExport 邮件测试'),
 'mail_invalid_host': ('Enter the SMTP server hostname, such as smtp.qq.com.',
                       '请填写 SMTP 服务器主机名，例如 smtp.qq.com。'),
 'mail_invalid_port': ('Enter a port between 1 and 65535.', '请输入 1–65535 之间的端口。'),
 'mail_invalid_address': ('Enter one valid sender and one valid recipient address.', '请分别填写一个有效的发件人和收件人邮箱。'),
 'mail_missing_password': ('Enter the SMTP authorization code or app password.', '请填写 SMTP 授权码或应用密码。'),
 'mail_auth_failed': ('Authentication failed. Check the sender address, app password and SMTP permissions.',
                      'SMTP 验证失败，请检查发件邮箱、授权码和 SMTP 开通状态。'),
 'mail_tls_failed': ('TLS negotiation failed. Check the port, encryption setting and server certificate.',
                     'TLS 握手失败，请检查端口、加密方式及服务器证书。'),
 'mail_server_rejected': ('The SMTP server rejected the request. Check recipient and provider policy.',
                          'SMTP 服务器拒绝请求，请检查收件人地址和服务商策略。'),
 'mail_connection_failed': ('Cannot reach the SMTP server. Check host, port and whether the network allows '
                            'SMTP.',
                            '无法连接 SMTP 服务器，请检查服务器、端口和现场网络是否允许 SMTP。'),
 'mail_other_error': ('Email operation failed. Check local settings and retry.', '邮件操作失败，请检查本机配置后重试。'),
 'mail_skip_prompt': ('Email settings are incomplete. Continue exporting without email? Choose No to open '
                      'settings.',
                      '邮件配置不完整。是否继续导出并跳过邮件？选择“否”可打开邮件设置。'),
 'settings_save_failed': ('Could not save settings to your Windows profile.', '无法将设置保存到当前 Windows 用户目录。'),
 'exporter_missing': ('Select BTSDAExReport.exe in your Neware BTS installation.',
                      '请在新威 BTS 安装目录中选择 BTSDAExReport.exe。'),
 'cycle_mode_hint': ('The selected file is read for display. Set the mode in BTSDA before exporting.',
                     '所选文件用于只读显示。更改统计方式请在 BTSDA 中设置。'),
 'cycle_mode_unavailable': ('Could not read CycleMode. Select a valid BTS configuration file.',
                            '无法读取 CycleMode，请选择有效的 BTS 配置文件。')}

for key, (en, zh) in SETTINGS_STRINGS.items():
    STRINGS["en"][key] = en
    STRINGS["zh"][key] = zh


def T(key, **kw):
    s = STRINGS[LANG].get(key, key)
    return s.format(**kw) if kw else s

# ── Constants ────────────────────────────────────────────────────────
SCRIPT_DIR = os.path.dirname(sys.executable if getattr(sys, "frozen", False)
                             else os.path.abspath(__file__))
HISTORY_FILE = os.path.join(SCRIPT_DIR, "neware_export_history.json")
_log = logging.getLogger("neware_export")
try:
    logging.basicConfig(filename=os.path.join(SCRIPT_DIR, "neware_export_debug.log"),
                        encoding="utf-8", level=logging.INFO,
                        format="%(asctime)s  %(levelname)s  %(message)s")
except OSError:
    pass

def find_exporter():
    locations = ("software/BTSClient80", "NEWARE/BTSClient80",
                 "Program Files/NEWARE/BTSClient80", "Program Files (x86)/NEWARE/BTSClient80",
                 "software/BTSClient", "NEWARE/BTSClient", "Program Files/BTSClient80",
                 "Program Files (x86)/BTSClient80", "BTSClient80", "BTSClient",
                 "NEWARE/BTS/BTSClient80", "Program Files/NEWARE/BTS/BTSClient80")
    for drive in "CDEFGHIJ":
        for folder in locations:
            path = os.path.normpath(os.path.join(drive + ":/", folder, "BTSDAExReport.exe"))
            if os.path.isfile(path):
                return path
    return ""

def run_hidden(args, **kwargs):
    startup = subprocess.STARTUPINFO()
    startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    return subprocess.run(args, stdin=subprocess.DEVNULL, capture_output=True,
                          creationflags=subprocess.CREATE_NO_WINDOW, startupinfo=startup,
                          **kwargs)

# ── Helpers ──────────────────────────────────────────────────────────
def parse_paths(text):
    paths = []
    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("#"): continue
        for p in re.findall(r'r?"([^"]+\.ndax)"', s, re.IGNORECASE):
            if p and p not in paths: paths.append(p)
    return paths

def is_btsda_running():
    try:
        r = run_hidden(["tasklist", "/FI", "IMAGENAME eq BTSDA.exe"], timeout=5)
        return b"BTSDA.exe" in r.stdout
    except (OSError, subprocess.SubprocessError):
        return False

def get_cycle_count(xlsx):
    try:
        with zipfile.ZipFile(xlsx) as z:
            wb   = z.read("xl/workbook.xml").decode("utf-8", errors="replace")
            shs  = re.findall(r'<sheet[^>]+name="([^"]+)"[^>]+r:id="([^"]+)"', wb)
            rid  = next((r for n, r in shs if n == "cycle"), None)
            if not rid: return None
            rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8", errors="replace")
            tgt  = re.search(rf'Id="{re.escape(rid)}"[^>]+Target="([^"]+)"', rels)
            if not tgt: return None
            xml  = z.read("xl/"+tgt.group(1)).decode("utf-8", errors="replace")
            return max(0, len(re.findall(r"<row ", xml))-1)
    except Exception: return None

def export_one(ndax, output_dir, skip_existing, exporter):
    ndax = os.path.abspath(ndax)
    base = os.path.splitext(os.path.basename(ndax))[0]
    xlsx = os.path.abspath(os.path.join(output_dir, base+".xlsx")) if output_dir \
           else os.path.splitext(ndax)[0]+".xlsx"
    if skip_existing and os.path.isfile(xlsx):
        return {"ndax": ndax, "xlsx": xlsx, "status": "skipped",
                "cycles": None, "size_kb": None, "elapsed": 0,
                "ts": time.strftime("%H:%M:%S")}
    t0   = time.time()
    _log.info("Export %s -> %s with %s", ndax, xlsx, exporter)
    try:
        proc = run_hidden([exporter, "export", "custom", ndax, xlsx],
                          cwd=os.path.dirname(exporter))
        error = (proc.stderr or proc.stdout).decode("utf-8", errors="replace").strip()[:500]
        error = f"exit={proc.returncode}; xlsx_exists={os.path.isfile(xlsx)} {error}"
    except OSError as exc:
        proc = None
        error = str(exc)
    elapsed = round(time.time()-t0, 1)
    if proc is not None and proc.returncode == 0 and os.path.isfile(xlsx):
        return {"ndax": ndax, "xlsx": xlsx, "status": "ok",
                "cycles": get_cycle_count(xlsx),
                "size_kb": round(os.path.getsize(xlsx)/1024, 1),
                "elapsed": elapsed, "ts": time.strftime("%H:%M:%S")}
    _log.warning("Export failed: %s", error)
    return {"ndax": ndax, "xlsx": xlsx, "status": "fail", "error": error,
            "cycles": None, "size_kb": None,
            "elapsed": elapsed, "ts": time.strftime("%H:%M:%S")}

def write_csv(results, path):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["Filename","Input","Output","Cycles","Size_KB","Elapsed_s","Time","Status"])
        for r in results:
            w.writerow([os.path.basename(r["ndax"]), r["ndax"], r["xlsx"],
                        r.get("cycles",""), r.get("size_kb",""),
                        r.get("elapsed",""), r.get("ts",""), r["status"]])

def send_email(results, mode_name, csv_path, mail):
    ok   = sum(1 for r in results if r["status"]=="ok")
    fail = sum(1 for r in results if r["status"]=="fail")
    skip = sum(1 for r in results if r["status"]=="skipped")
    rows = "".join(
        f'<tr style="background:{"#d4edda" if r["status"]=="ok" else "#f8d7da" if r["status"]=="fail" else "#fff3cd"}">'
        f'<td>{escape(os.path.basename(r["ndax"]))}</td><td>{r["status"]}</td>'
        f'<td>{r.get("cycles","")}</td><td>{r.get("size_kb","")}</td>'
        f'<td>{r.get("elapsed","")}</td></tr>' for r in results)
    html = (f"<h3>Neware Batch Export Complete</h3>"
            f"<p>Mode: <b>{mode_name}</b> | "
            f"OK <b style='color:green'>{ok}</b>  "
            f"Fail <b style='color:red'>{fail}</b>  Skip {skip}</p>"
            f"<table border='1' cellspacing='0' cellpadding='4' "
            f"style='border-collapse:collapse;font-size:12px'>"
            f"<tr style='background:#eee'><th>File</th><th>Status</th>"
            f"<th>Cycles</th><th>KB</th><th>s</th></tr>{rows}</table>")
    msg = EmailMessage()
    msg["Subject"] = f"Neware Export — {ok} OK / {fail} failed"
    msg.set_content(f"Mode: {mode_name}. OK: {ok}, failed: {fail}, skipped: {skip}.")
    msg.add_alternative(html, subtype="html")
    if csv_path and os.path.isfile(csv_path):
        with open(csv_path, "rb") as file:
            msg.add_attachment(file.read(), maintype="text", subtype="csv",
                               filename=os.path.basename(csv_path))
    settings.deliver_mail(mail, msg)


# ── Folder Scan Dialog ───────────────────────────────────────────────
class FolderScanDialog(ctk.CTkToplevel):
    def __init__(self, parent, on_add):
        super().__init__(parent)
        self.title(T("scan_folder"))
        self.geometry("700x480")
        self.resizable(True, True)
        self.grab_set()
        self.configure(fg_color=C_BG)
        self.on_add  = on_add
        self._checks = []
        self._build()

    def _build(self):
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", padx=16, pady=(14,6))
        self._btn_browse = ctk.CTkButton(
            top, text=T("scan_folder"), width=110, height=30,
            font=serif(12), fg_color=C_ACCENT, hover_color="#3A6BAF",
            text_color="white", corner_radius=4, command=self._browse)
        self._btn_browse.pack(side="left")
        ctk.CTkButton(top, text="✓ All", width=56, height=30,
                      font=serif(11), corner_radius=4,
                      fg_color=C_ACCENT2, hover_color=C_BORDER,
                      text_color=C_ACCENT, command=self._all).pack(side="left", padx=6)
        ctk.CTkButton(top, text="✗ None", width=64, height=30,
                      font=serif(11), corner_radius=4,
                      fg_color=C_ACCENT2, hover_color=C_BORDER,
                      text_color=C_MUTED, command=self._none).pack(side="left")
        self.lbl_dir = ctk.CTkLabel(top, text="", text_color=C_MUTED,
                                    font=mono(10), anchor="w")
        self.lbl_dir.pack(side="left", padx=10, fill="x", expand=True)

        self.scroll = ctk.CTkScrollableFrame(self, fg_color=C_CARD,
                                              border_width=1,
                                              border_color=C_BORDER,
                                              corner_radius=6)
        self.scroll.pack(fill="both", expand=True, padx=16, pady=4)

        bot = ctk.CTkFrame(self, fg_color="transparent")
        bot.pack(fill="x", padx=16, pady=(6,14))
        self.lbl_sel = ctk.CTkLabel(bot, text=T("sel_count", n=0),
                                    text_color=C_MUTED, font=serif(11))
        self.lbl_sel.pack(side="left")
        ctk.CTkButton(bot, text=T("cancel"), width=72, height=30,
                      font=serif(12), corner_radius=4,
                      fg_color=C_ACCENT2, hover_color=C_BORDER,
                      text_color=C_MUTED, command=self.destroy).pack(side="right", padx=6)
        ctk.CTkButton(bot, text=T("add_selected"), width=110, height=30,
                      font=serif(12), corner_radius=4,
                      fg_color=C_ACCENT, hover_color="#3A6BAF",
                      text_color="white", command=self._confirm).pack(side="right")

    def _browse(self):
        folder = filedialog.askdirectory(parent=self)
        if not folder: return
        self.lbl_dir.configure(text=folder)
        files = sorted(
            os.path.join(root, f)
            for root, _, fnames in os.walk(folder)
            for f in fnames if f.lower().endswith(".ndax"))
        for w in self.scroll.winfo_children(): w.destroy()
        self._checks.clear()
        for p in files:
            var = ctk.BooleanVar(value=True)
            cb  = ctk.CTkCheckBox(self.scroll, text=p, variable=var,
                                  font=mono(10), text_color=C_TEXT,
                                  fg_color=C_ACCENT,
                                  command=self._update_count)
            cb.pack(anchor="w", padx=4, pady=1)
            self._checks.append((var, p))
        self._update_count()

    def _all(self):  [v.set(True)  for v,_ in self._checks]; self._update_count()
    def _none(self): [v.set(False) for v,_ in self._checks]; self._update_count()
    def _update_count(self):
        n = sum(1 for v,_ in self._checks if v.get())
        self.lbl_sel.configure(text=T("sel_count", n=n))
    def _confirm(self):
        sel = [p for v,p in self._checks if v.get()]
        if sel: self.on_add(sel)
        self.destroy()

class MailSettingsDialog(ctk.CTkToplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title(T("mail_setup"))
        self.geometry("620x600")
        self.minsize(560, 440)
        self.configure(fg_color=C_BG)
        self.transient(parent)

        form = ctk.CTkScrollableFrame(self, fg_color=C_CARD)
        form.pack(fill="both", expand=True, padx=16, pady=(14, 6))
        form.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(form, text=T("mail_guide"), justify="left", anchor="w",
                     wraplength=490, text_color=C_TEXT).grid(
                         row=0, column=0, columnspan=2, sticky="ew", padx=10, pady=(8, 12))
        mail = dict(parent.prefs.get("mail", {}))
        try:
            mail["password"] = settings.load_password(mail)
        except Exception:
            mail["password"] = ""
        self.fields = {}
        for row, key in enumerate(("host", "port", "security", "sender", "receiver", "password"), 1):
            ctk.CTkLabel(form, text=T("mail_" + key), anchor="w").grid(
                row=row, column=0, sticky="w", padx=10, pady=5)
            if key == "security":
                field = ctk.CTkOptionMenu(form, values=["SSL/TLS", "STARTTLS"], fg_color=C_ACCENT)
                field.set(mail.get(key, "SSL/TLS"))
                field.configure(command=self._update_port)
            else:
                field = ctk.CTkEntry(form, show="*" if key == "password" else "")
                field.insert(0, str(mail.get(key, "465" if key == "port" else "")))
            field.grid(row=row, column=1, sticky="ew", padx=(0, 10), pady=5)
            self.fields[key] = field

        self.status = ctk.CTkLabel(self, text="", wraplength=520, justify="left")
        self.status.pack(fill="x", padx=16, pady=4)
        buttons = ctk.CTkFrame(self, fg_color="transparent")
        buttons.pack(fill="x", padx=16, pady=(0, 14))
        self.test_button = ctk.CTkButton(buttons, text=T("mail_test"), command=self._test,
                                         fg_color=C_ACCENT)
        self.test_button.pack(side="left")
        ctk.CTkButton(buttons, text=T("mail_save"), command=self._save,
                      fg_color=C_ACCENT).pack(side="right", padx=(8, 0))
        ctk.CTkButton(buttons, text=T("cancel"), command=self.destroy,
                      fg_color=C_ACCENT2, text_color=C_ACCENT).pack(side="right")
        self.grab_set()

    def _update_port(self, security):
        port = self.fields["port"]
        if port.get() in ("", "465", "587"):
            port.delete(0, "end")
            port.insert(0, "587" if security == "STARTTLS" else "465")

    def _values(self):
        mail = {key: widget.get().strip() for key, widget in self.fields.items()}
        error = settings.validate_mail(mail)
        if error:
            self.status.configure(text=T(error), text_color=C_FAIL)
            return None
        return mail

    def _save(self):
        mail = self._values()
        if not mail:
            return
        try:
            mail["protected_password"] = settings.protect_password(mail.pop("password"))
        except Exception:
            self.status.configure(text=T("settings_save_failed"), text_color=C_FAIL)
            return
        if self.parent._store_prefs(mail=mail):
            self.destroy()

    def _test(self):
        mail = self._values()
        if not mail:
            return
        self.test_button.configure(state="disabled")
        self.status.configure(text=T("mail_testing"), text_color=C_MUTED)
        subject = T("mail_test_subject")
        result = queue.Queue()

        def deliver():
            message = EmailMessage()
            message["Subject"] = subject
            message.set_content(subject)
            try:
                settings.deliver_mail(mail, message)
            except Exception as error:
                result.put(settings.mail_error_key(error))
            else:
                result.put("mail_test_ok")

        def poll():
            try:
                key = result.get_nowait()
            except queue.Empty:
                self.after(100, poll)
                return
            self.test_button.configure(state="normal")
            self.status.configure(text=T(key), text_color=C_OK if key == "mail_test_ok" else C_FAIL)

        threading.Thread(target=deliver, daemon=True).start()
        self.after(100, poll)


# ── Main App ─────────────────────────────────────────────────────────
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.geometry("840x760")
        self.minsize(720, 640)
        self.configure(fg_color=C_BG)
        self._results   = []
        self._t_start   = None
        self._exporting = False
        self._lang      = "en"
        self._widgets   = {}   # key → widget (for lang refresh)
        self.prefs = settings.load_settings()
        self._build()
        self._load_history()

    # ── Build ────────────────────────────────────────────────────────
    def _build(self):
        global LANG
        LANG = self._lang
        self.title(T("title"))
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(12, weight=1)

        # Header
        hdr = ctk.CTkFrame(self, fg_color=C_CARD, corner_radius=0, height=58)
        hdr.grid(row=0, column=0, sticky="ew")
        hdr.grid_propagate(False)
        hdr.grid_columnconfigure(1, weight=1)

        self._reg("lbl_title", ctk.CTkLabel(
            hdr, text=T("title"),
            font=serif(18, "bold"), text_color=C_TEXT, anchor="w"))
        self._reg("lbl_title").grid(row=0, column=0, padx=22, pady=14, sticky="w")

        # Language toggle
        self.lang_btn = ctk.CTkButton(
            hdr, text="中文", width=52, height=28,
            font=serif(11), corner_radius=4,
            fg_color=C_ACCENT2, hover_color=C_BORDER,
            text_color=C_ACCENT, command=self._toggle_lang)
        self.lang_btn.grid(row=0, column=1, padx=(0,10), sticky="e")

        # Divider
        ctk.CTkFrame(self, height=1, fg_color=C_BORDER,
                     corner_radius=0).grid(row=1, column=0, sticky="ew")

        # Cycle mode (read-only — reflects BTS's own setting, never written)
        c1 = self._card(2, "cycle_mode")
        cycle_row = ctk.CTkFrame(c1, fg_color="transparent")
        cycle_row.pack(fill="x", padx=16, pady=(8, 2))
        self._reg("lbl_cycle_current", ctk.CTkLabel(
            cycle_row, text="", font=serif(12, "bold"),
            text_color=C_TEXT, anchor="w")).pack(side="left", fill="x", expand=True)
        for key, action in (("iconf_default", self._reset_iconf), ("iconf_browse", self._select_iconf)):
            button = self._reg("tr_" + key, ctk.CTkButton(
                cycle_row, text=T(key), width=96, height=25, command=action,
                fg_color=C_ACCENT2, text_color=C_ACCENT, hover_color=C_BORDER))
            button.pack(side="right", padx=(4, 0))
        self.iconf_entry = ctk.CTkEntry(c1, height=24, font=mono(10))
        self.iconf_entry.pack(fill="x", padx=16, pady=(0, 4))
        self._reg("lbl_cycle_hint", ctk.CTkLabel(
            c1, text=T("cycle_mode_hint"), font=serif(10),
            text_color=C_MUTED, anchor="w", justify="left",
            wraplength=760))
        self._reg("lbl_cycle_hint").pack(padx=16, pady=(0,12), anchor="w")
        self._refresh_cycle_mode_display()

        # Input paths
        c2 = self._card(4, "input_paths")
        tb_top = ctk.CTkFrame(c2, fg_color="transparent")
        tb_top.pack(fill="x", padx=14, pady=(8,4))
        self._reg("btn_scan", ctk.CTkButton(
            tb_top, text=T("scan_folder"), width=120, height=28,
            font=serif(11), corner_radius=4,
            fg_color=C_ACCENT2, hover_color=C_BORDER,
            text_color=C_ACCENT, command=self._open_scan))
        self._reg("btn_scan").pack(side="left")
        self._reg("btn_clear_paths", ctk.CTkButton(
            tb_top, text=T("clear"), width=56, height=28,
            font=serif(11), corner_radius=4,
            fg_color=C_ACCENT2, hover_color=C_BORDER,
            text_color=C_MUTED, command=self._clear_paths))
        self._reg("btn_clear_paths").pack(side="left", padx=6)
        self._reg("lbl_count", ctk.CTkLabel(
            tb_top, text=T("files_none"),
            font=serif(11, "bold"), text_color=C_MUTED))
        self._reg("lbl_count").pack(side="right")

        self.txt_paths = ctk.CTkTextbox(
            c2, height=130, font=mono(11),
            fg_color=C_LOG_BG, border_color=C_BORDER, border_width=1,
            corner_radius=4, text_color=C_TEXT, wrap="none")
        self.txt_paths.pack(fill="x", padx=14, pady=(0,4))
        self.txt_paths.bind("<KeyRelease>", self._on_paths_change)

        self._reg("lbl_path_hint", ctk.CTkLabel(
            c2, text=T("path_hint"),
            font=mono(10), text_color=C_MUTED,
            justify="left", anchor="w"))
        self._reg("lbl_path_hint").pack(fill="x", padx=16, pady=(0,10))

        # Output dir
        c3 = self._card(6, "output_dir")
        out_row = ctk.CTkFrame(c3, fg_color="transparent")
        out_row.pack(fill="x", padx=14, pady=10)
        self.out_mode = ctk.StringVar(value="same")
        self._reg("rb_same", ctk.CTkRadioButton(
            out_row, text=T("same_folder"),
            variable=self.out_mode, value="same",
            font=serif(12), fg_color=C_ACCENT, text_color=C_TEXT,
            command=self._toggle_out))
        self._reg("rb_same").pack(side="left")
        self._reg("rb_custom", ctk.CTkRadioButton(
            out_row, text=T("custom_dir"),
            variable=self.out_mode, value="custom",
            font=serif(12), fg_color=C_ACCENT, text_color=C_TEXT,
            command=self._toggle_out))
        self._reg("rb_custom").pack(side="left", padx=20)
        self.ent_outdir = ctk.CTkEntry(
            out_row, width=240, height=28,
            font=mono(11), fg_color=C_LOG_BG,
            border_color=C_BORDER, text_color=C_TEXT)
        self.ent_outdir.pack(side="left")
        self.btn_browse = ctk.CTkButton(
            out_row, text="…", width=30, height=28,
            font=serif(12), corner_radius=4,
            fg_color=C_ACCENT2, hover_color=C_BORDER,
            text_color=C_ACCENT, command=self._browse_out)
        self.btn_browse.pack(side="left", padx=4)
        self._toggle_out()

        # Options
        c4 = self._card(8, "options")
        opt = ctk.CTkFrame(c4, fg_color="transparent")
        opt.pack(fill="x", padx=14, pady=10)
        self.chk_skip = ctk.CTkCheckBox(
            opt, text=T("skip_existing"),
            font=serif(12), fg_color=C_ACCENT,
            text_color=C_TEXT, hover_color=C_ACCENT2)
        self.chk_skip.select()
        self.chk_skip.pack(side="left")
        self._reg("lbl_workers", ctk.CTkLabel(
            opt, text=T("workers"), font=serif(12), text_color=C_TEXT))
        self._reg("lbl_workers").pack(side="left", padx=(22,4))
        self.opt_workers = ctk.CTkOptionMenu(
            opt, values=["1","2","3","4","5","6","8"],
            width=68, height=28, font=serif(12),
            fg_color=C_CARD, button_color=C_ACCENT,
            button_hover_color="#3A6BAF", text_color=C_TEXT,
            dropdown_fg_color=C_CARD, dropdown_text_color=C_TEXT)
        self.opt_workers.set("3")
        self.opt_workers.pack(side="left")
        self.chk_email = ctk.CTkCheckBox(
            opt, text=T("email_report"),
            font=serif(12), fg_color=C_ACCENT,
            text_color=C_TEXT, hover_color=C_ACCENT2)
        self.chk_email.pack(side="left", padx=(16, 8))
        self._reg("tr_mail_setup", ctk.CTkButton(
            opt, text=T("mail_setup"), width=115, height=28, command=self._mail_setup,
            fg_color=C_ACCENT2, text_color=C_ACCENT, hover_color=C_BORDER)).pack(side="left")

        # Action row
        act = ctk.CTkFrame(self, fg_color="transparent")
        act.grid(row=10, column=0, sticky="ew", padx=16, pady=(6,4))
        act.grid_columnconfigure(1, weight=1)
        self._reg("btn_export", ctk.CTkButton(
            act, text=T("export_btn"), width=120, height=38,
            font=serif(14, "bold"), corner_radius=6,
            fg_color=C_ACCENT, hover_color="#3A6BAF",
            text_color="white", command=self._start_export))
        self._reg("btn_export").grid(row=0, column=0, padx=(0,12))
        self.progress = ctk.CTkProgressBar(
            act, height=8, mode="determinate",
            fg_color=C_BORDER, progress_color=C_ACCENT, corner_radius=4)
        self.progress.set(0)
        self.progress.grid(row=0, column=1, sticky="ew", padx=(0,12))
        self._reg("lbl_status", ctk.CTkLabel(
            act, text="", width=130, font=serif(11), text_color=C_MUTED))
        self._reg("lbl_status").grid(row=0, column=2)

        # Log
        log_bar = ctk.CTkFrame(self, fg_color="transparent")
        log_bar.grid(row=11, column=0, sticky="ew", padx=20, pady=(4,0))
        self._reg("lbl_log_title", ctk.CTkLabel(
            log_bar, text=T("log_title"),
            font=serif(11, "bold"), text_color=C_MUTED))
        self._reg("lbl_log_title").pack(side="left")
        self._reg("btn_clear_log", ctk.CTkButton(
            log_bar, text=T("clear_log"), width=52, height=22,
            font=serif(10), corner_radius=4,
            fg_color=C_ACCENT2, hover_color=C_BORDER,
            text_color=C_MUTED, command=self._clear_log))
        self._reg("btn_clear_log").pack(side="right")

        self.txt_log = ctk.CTkTextbox(
            self, height=160, font=mono(11),
            fg_color=C_LOG_BG, border_color=C_BORDER, border_width=1,
            corner_radius=6, state="disabled", text_color=C_TEXT, wrap="none")
        self.txt_log.grid(row=12, column=0, sticky="nsew", padx=16, pady=(4,16))

    def _card(self, row, label_key):
        lbl = ctk.CTkLabel(self, text=T(label_key),
                           font=serif(10, "bold"),
                           text_color=C_MUTED, anchor="w")
        lbl.grid(row=row-1, column=0, sticky="w", padx=22, pady=(8,1))
        self._reg(f"sec_{label_key}", lbl)
        card = ctk.CTkFrame(self, fg_color=C_CARD,
                            border_color=C_BORDER, border_width=1,
                            corner_radius=8)
        card.grid(row=row, column=0, sticky="ew", padx=16, pady=(0,2))
        return card

    def _reg(self, key, widget=None):
        if widget is not None:
            self._widgets[key] = widget
        return self._widgets.get(key)

    # ── Language toggle ──────────────────────────────────────────────
    def _toggle_lang(self):
        global LANG
        self._lang = "zh" if self._lang == "en" else "en"
        LANG = self._lang
        self.lang_btn.configure(text="English" if LANG == "zh" else "中文")
        self._refresh_all_strings()

    def _refresh_all_strings(self):
        self.title(T("title"))
        for key, w in self._widgets.items():
            if key == "lbl_title":       w.configure(text=T("title"))
            elif key == "lbl_log_title": w.configure(text=T("log_title"))
            elif key == "btn_scan":      w.configure(text=T("scan_folder"))
            elif key == "btn_clear_paths": w.configure(text=T("clear"))
            elif key == "btn_clear_log": w.configure(text=T("clear_log"))
            elif key == "rb_same":       w.configure(text=T("same_folder"))
            elif key == "rb_custom":     w.configure(text=T("custom_dir"))
            elif key == "lbl_workers":   w.configure(text=T("workers"))
            elif key.startswith("tr_"): w.configure(text=T(key[3:]))
            elif key.startswith("sec_"): w.configure(text=T(key[4:]))
            elif key == "lbl_path_hint": w.configure(text=T("path_hint"))
            elif key == "btn_export" and not self._exporting:
                w.configure(text=T("export_btn"))
        self.chk_skip.configure(text=T("skip_existing"))
        self.chk_email.configure(text=T("email_report"))
        self._refresh_cycle_mode_display()
        self._on_paths_change()

    # ── UI helpers ───────────────────────────────────────────────────
    def _toggle_out(self):
        custom = self.out_mode.get() == "custom"
        self.ent_outdir.configure(state="normal" if custom else "disabled")
        self.btn_browse.configure(state="normal" if custom else "disabled")

    def _browse_out(self):
        d = filedialog.askdirectory(parent=self)
        if d:
            self.ent_outdir.delete(0, "end")
            self.ent_outdir.insert(0, d)

    def _clear_paths(self):
        self.txt_paths.delete("1.0", "end")
        self._on_paths_change()

    def _on_paths_change(self, _=None):
        n = len(parse_paths(self.txt_paths.get("1.0","end")))
        key = "files_none" if n == 0 else ("files_n" if n == 1 else "files_n_pl")
        self._reg("lbl_count").configure(
            text=T(key, n=n),
            text_color=C_ACCENT if n else C_MUTED)

    def _store_prefs(self, **updates):
        merged = {**self.prefs, **updates}
        try:
            settings.save_settings(merged)
        except OSError:
            messagebox.showerror(T("title"), T("settings_save_failed"), parent=self)
            return False
        self.prefs = merged
        return True

    def _iconf_path(self):
        return self.prefs.get("iconf_path") or settings.default_iconf()

    def _select_iconf(self):
        path = filedialog.askopenfilename(
            parent=self, title=T("iconf_browse"),
            filetypes=[("BTS configuration", "*.iconf"), ("All files", "*")])
        if not path:
            return
        try:
            settings.read_cycle_mode(path)
        except (OSError, ValueError):
            messagebox.showerror(T("title"), T("cycle_mode_unavailable"), parent=self)
            return
        if self._store_prefs(iconf_path=path):
            self._refresh_cycle_mode_display()

    def _reset_iconf(self):
        if self._store_prefs(iconf_path=""):
            self._refresh_cycle_mode_display()

    def _mail_setup(self):
        MailSettingsDialog(self)

    def _get_exporter(self):
        path = self.prefs.get("btsda_exe") or find_exporter()
        if os.path.isfile(path):
            return path
        messagebox.showinfo(T("title"), T("exporter_missing"), parent=self)
        path = filedialog.askopenfilename(
            parent=self, title="BTSDAExReport.exe", filetypes=[("BTSDAExReport.exe", "BTSDAExReport.exe")])
        if path and os.path.basename(path).lower() == "btsdaexreport.exe":
            if self._store_prefs(btsda_exe=os.path.normpath(path)):
                return os.path.normpath(path)
        return ""

    def _refresh_cycle_mode_display(self):
        names = T("seg_labels")
        try:
            cur  = settings.read_cycle_mode(self._iconf_path())
            name = names[cur] if 0 <= cur < len(names) else f"#{cur}"
            text = T("cycle_mode_current", name=name, val=cur)
        except Exception:
            text = T("cycle_mode_unavailable")
        self.iconf_entry.configure(state="normal")
        self.iconf_entry.delete(0, "end")
        self.iconf_entry.insert(0, self._iconf_path())
        self.iconf_entry.configure(state="readonly")
        self._reg("lbl_cycle_current").configure(text=text)
        self._reg("lbl_cycle_hint").configure(text=T("cycle_mode_hint"))

    def _open_scan(self):
        FolderScanDialog(self, self._append_scanned)

    def _append_scanned(self, paths):
        existing = self.txt_paths.get("1.0","end").rstrip()
        sep  = "\n" if existing else ""
        text = "\n".join(f'r"{p}",' for p in paths)
        self.txt_paths.insert("end", sep+text)
        self._on_paths_change()

    # ── Export ───────────────────────────────────────────────────────
    def _start_export(self):
        if self._exporting: return
        paths = parse_paths(self.txt_paths.get("1.0","end"))
        if not paths:
            messagebox.showwarning("", T("no_files_warn")); return

        missing = [p for p in paths if not os.path.isfile(p)]
        if missing:
            if not messagebox.askyesno(
                T("missing_title"),
                T("missing_msg", n=len(missing))): return
            paths = [p for p in paths if os.path.isfile(p)]

        if not paths:
            return
        mail = None
        if self.chk_email.get():
            mail = dict(self.prefs.get("mail", {}))
            try:
                mail["password"] = settings.load_password(mail)
                problem = settings.validate_mail(mail)
            except Exception:
                problem = "mail_missing_password"
            if problem:
                if not messagebox.askyesno(T("mail_setup"), T("mail_skip_prompt"), parent=self):
                    self._mail_setup()
                    return
                mail = None

        exporter = self._get_exporter()
        if not exporter:
            return
        self._refresh_cycle_mode_display()
        if is_btsda_running():
            if not messagebox.askyesno(T("btsda_title"), T("btsda_msg")): return

        out_dir = ""
        if self.out_mode.get() == "custom":
            out_dir = self.ent_outdir.get().strip()
            if not out_dir:
                messagebox.showwarning("", T("no_outdir")); return
            os.makedirs(out_dir, exist_ok=True)

        self._save_history()
        self._results   = []
        self._exporting = True
        self._t_start   = time.time()
        self.progress.set(0)
        self._reg("btn_export").configure(state="disabled",
                                        text=T("exporting"))

        # Cycle mode is read-only info (current BTS setting); never written.
        names    = T("seg_labels")
        en_names = STRINGS["en"]["seg_labels"]
        try:
            cur = settings.read_cycle_mode(self._iconf_path())
            mode_label = names[cur]    if 0 <= cur < len(names)    else f"#{cur}"
            en_name    = en_names[cur] if 0 <= cur < len(en_names) else f"#{cur}"
        except Exception:
            mode_label = en_name = "?"

        threading.Thread(
            target=self._worker,
            args=(paths, mode_label, en_name, out_dir,
                  bool(self.chk_skip.get()), int(self.opt_workers.get()),
                  mail, exporter),
            daemon=True).start()

    def _worker(self, paths, mode_label, en_name,
                out_dir, skip, n_workers, mail, exporter):
        total = len(paths)
        done  = [0]

        self._log(T("log_start", n=total, mode=mode_label, w=n_workers), C_INFO)

        def _handle(r):
            done[0] += 1
            elapsed = round(time.time()-self._t_start, 1)
            name    = os.path.basename(r["ndax"])
            if r["status"] == "ok":
                if r["cycles"] is not None:
                    self._log(T("log_ok", name=name, kb=r["size_kb"],
                                cyc=r["cycles"], s=r["elapsed"]), C_OK)
                else:
                    self._log(T("log_ok_nokb", name=name,
                                kb=r["size_kb"], s=r["elapsed"]), C_OK)
            elif r["status"] == "skipped":
                self._log(T("log_skip", name=name), C_SKIP)
            else:
                self._log(T("log_fail", name=name) + "   " + r.get("error", ""), C_FAIL)
            self.after(0, lambda p=done[0]/total, d=done[0], e=elapsed: (
                self.progress.set(p),
                self._reg("lbl_status").configure(
                    text=T("progress", done=d, total=total, t=e))))

        with ThreadPoolExecutor(max_workers=n_workers) as ex:
            futures = {ex.submit(export_one, p, out_dir, skip, exporter): p for p in paths}
            for fut in as_completed(futures):
                r = fut.result()
                self._results.append(r)
                _handle(r)

        ok     = sum(1 for r in self._results if r["status"]=="ok")
        fail   = sum(1 for r in self._results if r["status"]=="fail")
        skip_n = sum(1 for r in self._results if r["status"]=="skipped")
        total_t = round(time.time()-self._t_start, 1)
        self._log(T("log_done", ok=ok, fail=fail, skip=skip_n, t=total_t),
                  C_OK if fail==0 else C_FAIL)

        csv_path = os.path.join(
            SCRIPT_DIR, f"export_summary_{time.strftime('%Y%m%d_%H%M%S')}.csv")
        try:
            write_csv(self._results, csv_path)
            self._log(T("log_csv", path=csv_path), C_MUTED)
        except Exception as e:
            self._log(T("log_csv_err", e=e), C_FAIL); csv_path = None

        if mail:
            self._log(T("log_email"), C_MUTED)
            try:
                send_email(self._results, en_name, csv_path, mail)
                self._log(T("log_email_ok", addr=mail["receiver"]), C_OK)
            except Exception as e:
                self._log(T("log_email_err", e=T(settings.mail_error_key(e))), C_FAIL)

        self.after(0, self._finish_ui)

    def _finish_ui(self):
        self._exporting = False
        self._reg("btn_export").configure(state="normal",
                                        text=T("export_btn"))

    # ── Log ──────────────────────────────────────────────────────────
    def _log(self, msg, color=None):
        def _do():
            self.txt_log.configure(state="normal")
            if color:
                tag = f"t{color.replace('#','')}"
                self.txt_log.tag_config(tag, foreground=color)
                self.txt_log.insert("end", msg+"\n", tag)
            else:
                self.txt_log.insert("end", msg+"\n")
            self.txt_log.see("end")
            self.txt_log.configure(state="disabled")
        self.after(0, _do)

    def _clear_log(self):
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0","end")
        self.txt_log.configure(state="disabled")

    # ── History ──────────────────────────────────────────────────────
    def _save_history(self):
        try:
            with open(HISTORY_FILE, "w", encoding="utf-8") as f:
                json.dump({
                    "paths":    self.txt_paths.get("1.0","end").rstrip(),
                    "out_mode": self.out_mode.get(),
                    "out_dir":  self.ent_outdir.get(),
                    "skip":     bool(self.chk_skip.get()),
                    "workers":  self.opt_workers.get(),
                    "email":    bool(self.chk_email.get()),
                    "lang":     self._lang,
                }, f, ensure_ascii=False, indent=2)
        except Exception: pass

    def _load_history(self):
        if not os.path.isfile(HISTORY_FILE): return
        try:
            with open(HISTORY_FILE, encoding="utf-8") as f:
                h = json.load(f)
            if h.get("lang") and h["lang"] in ("en","zh"):
                global LANG
                self._lang = h["lang"]
                LANG = self._lang
                self.lang_btn.configure(
                    text="English" if LANG=="zh" else "中文")
                self._refresh_all_strings()
            if h.get("paths"):
                self.txt_paths.insert("1.0", h["paths"])
                self._on_paths_change()
            if h.get("out_mode"):
                self.out_mode.set(h["out_mode"]); self._toggle_out()
            if h.get("out_dir"):
                self.ent_outdir.delete(0,"end")
                self.ent_outdir.insert(0, h["out_dir"])
            if not h.get("skip", True): self.chk_skip.deselect()
            if h.get("workers") in ["1","2","3","4","5","6","8"]:
                self.opt_workers.set(h["workers"])
            if h.get("email"): self.chk_email.select()
        except Exception: pass


if __name__ == "__main__":
    App().mainloop()

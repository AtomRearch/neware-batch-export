"""Per-user settings and SMTP transport for the Windows exporter."""

import base64
import json
import os
import re
import smtplib
import ssl
import tempfile
from pathlib import Path

import win32crypt


SETTINGS_DIR = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "NewareBatchExport"
SETTINGS_FILE = SETTINGS_DIR / "settings.json"


def load_settings():
    try:
        data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def save_settings(data):
    SETTINGS_DIR.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(
        mode="w", encoding="utf-8", dir=SETTINGS_DIR, delete=False
    ) as file:
        temporary_path = Path(file.name)
        try:
            json.dump(data, file, ensure_ascii=False, indent=2)
            file.close()
            temporary_path.replace(SETTINGS_FILE)
        finally:
            file.close()
            temporary_path.unlink(missing_ok=True)


def default_iconf():
    import ctypes

    documents = ctypes.create_unicode_buffer(260)
    if ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, documents) == 0:
        folder = Path(documents.value)
    else:
        folder = Path.home() / "Documents"
    return str(folder / "NEWARE" / "BTSClient" / "BTSDAConfig.iconf")


def read_cycle_mode(path):
    raw = Path(path).read_bytes()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        text = raw.decode("utf-16")
    elif b"\x00" in raw:
        text = raw.decode("utf-16-le")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("mbcs", errors="replace")
    section = re.search(
        r"(?im)^\s*\[SysDA-CycleMode\][^\r\n]*([\s\S]*?)(?=^[ \t]*\[|\Z)", text
    )
    match = re.search(r"(?im)^[ \t]*CycleMode[ \t]*=[ \t]*(\d+)\b", section[1] if section else "")
    if not match:
        raise ValueError("Missing [SysDA-CycleMode] / CycleMode")
    return int(match[1])


def protect_password(password):
    encrypted = win32crypt.CryptProtectData(
        password.encode("utf-8"), "NewareBatchExport", None, None, None, 1
    )
    return base64.b64encode(encrypted).decode("ascii")


def load_password(mail):
    encoded = mail.get("protected_password")
    if not encoded:
        return ""
    _, password = win32crypt.CryptUnprotectData(base64.b64decode(encoded), None, None, None, 1)
    return password.decode("utf-8")


def validate_mail(mail):
    host = mail["host"]
    if not re.fullmatch(r"[A-Za-z0-9.-]+", host):
        return "mail_invalid_host"
    try:
        if not 1 <= int(mail["port"]) <= 65535:
            return "mail_invalid_port"
    except ValueError:
        return "mail_invalid_port"
    for field in ("sender", "receiver"):
        if not re.fullmatch(r"[^\s@,;<>]+@[^\s@,;<>]+", mail[field]):
            return "mail_invalid_address"
    if not mail["password"]:
        return "mail_missing_password"
    return None


def deliver_mail(mail, message):
    message["From"] = mail["sender"]
    message["To"] = mail["receiver"]
    context = ssl.create_default_context()
    address = (mail["host"], int(mail["port"]))
    if mail["security"] == "STARTTLS":
        client = smtplib.SMTP(*address, timeout=12)
    else:
        client = smtplib.SMTP_SSL(*address, timeout=12, context=context)
    with client:
        if mail["security"] == "STARTTLS":
            client.starttls(context=context)
        client.login(mail["sender"], mail["password"])
        client.send_message(message)


def mail_error_key(error):
    if isinstance(error, smtplib.SMTPAuthenticationError):
        return "mail_auth_failed"
    if isinstance(error, (ssl.SSLError, smtplib.SMTPNotSupportedError)):
        return "mail_tls_failed"
    if isinstance(error, smtplib.SMTPException):
        return "mail_server_rejected"
    if isinstance(error, OSError):
        return "mail_connection_failed"
    return "mail_other_error"

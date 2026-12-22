"""Application storage, credentials, configuration, and run-state helpers."""

from __future__ import annotations

import datetime as dt
import json
import os
import shutil
from pathlib import Path
from typing import Any


def dpapi(data: bytes, protect: bool) -> bytes:
    """Encrypt or decrypt bytes with the current Windows user's DPAPI key."""
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(data, len(data))
    src = BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    out = BLOB()
    fn = ctypes.windll.crypt32.CryptProtectData if protect else ctypes.windll.crypt32.CryptUnprotectData
    if not fn(ctypes.byref(src), None, None, None, None, 1, ctypes.byref(out)):
        raise OSError("DPAPI failed")
    try:
        return ctypes.string_at(out.pbData, out.cbData)
    finally:
        free = ctypes.windll.kernel32.LocalFree
        free.argtypes = [ctypes.c_void_p]
        free(ctypes.cast(out.pbData, ctypes.c_void_p))


def move_old_files(app_dir: str | os.PathLike[str], data_dir: str | os.PathLike[str]) -> None:
    """Move files from older installations into the per-user data directory."""
    app_path = Path(app_dir).resolve()
    data_path = Path(data_dir).resolve()
    data_path.mkdir(parents=True, exist_ok=True)

    for name in ("erp_config.json", "done_log.csv", "failed_rows.csv", "erp_pass.dat"):
        old = app_path / name
        new = data_path / name
        if old == new or not old.exists():
            continue
        if not new.exists():
            shutil.move(str(old), str(new))
        elif name == "done_log.csv":
            lines: dict[str, None] = {}
            for path in (new, old):
                with path.open(encoding="utf-8") as handle:
                    lines.update({line.strip(): None for line in handle if line.strip()})
            new.write_text("".join(f"{line}\n" for line in lines), encoding="utf-8")
            old.unlink()

    for name in ("failed_report.html", "inspect_dump.txt"):
        try:
            (app_path / name).unlink()
        except OSError:
            pass


def load_password(pass_file: str | os.PathLike[str]) -> str:
    try:
        return dpapi(Path(pass_file).read_bytes(), False).decode("utf-8")
    except Exception:
        return ""


def save_password(pass_file: str | os.PathLike[str], password: str) -> bool:
    try:
        path = Path(pass_file)
        path.parent.mkdir(parents=True, exist_ok=True)
        if not password:
            if path.exists():
                path.unlink()
            return True
        path.write_bytes(dpapi(password.encode("utf-8"), True))
        return True
    except Exception:
        return False


def save_config(config_file: str | os.PathLike[str], config: dict[str, Any]) -> None:
    """Persist configuration atomically to avoid truncated JSON after interruption."""
    path = Path(config_file)
    path.parent.mkdir(parents=True, exist_ok=True)
    temp = path.with_suffix(path.suffix + ".tmp")
    temp.write_text(json.dumps(config, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(temp, path)


def load_config(config_file: str | os.PathLike[str], default_config: dict[str, Any]) -> dict[str, Any]:
    path = Path(config_file)
    if not path.exists():
        save_config(path, default_config)
        return json.loads(json.dumps(default_config))

    try:
        config = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        backup = path.with_suffix(path.suffix + ".broken")
        try:
            shutil.copy2(path, backup)
        except OSError:
            pass
        save_config(path, default_config)
        return json.loads(json.dumps(default_config))

    if config.get("config_version") == default_config["config_version"]:
        return config

    new = json.loads(json.dumps(default_config))
    for key in ("base_url", "username", "menu_text", "page_url", "last_xlsx", "last_profile",
                "lang", "pin", "pos", "browsers", "hide_browser", "remember_pass",
                "sewing_company", "sewing_companies", "auto"):
        if config.get(key):
            new[key] = config[key]
    new["last_profile"] = {"Reject Entry": "Sewing Reject Entry", "Defect DHU": "Sewing DHU"}.get(
        new.get("last_profile"), new.get("last_profile"))
    save_config(path, new)
    return new


def load_done(done_file: str | os.PathLike[str]) -> set[str]:
    path = Path(done_file)
    if not path.exists():
        return set()
    return {line.strip().split(",")[0] for line in path.read_text(encoding="utf-8").splitlines() if line.strip()}


def mark_done(done_file: str | os.PathLike[str], key: str) -> None:
    path = Path(done_file)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("a", encoding="utf-8") as handle:
        handle.write(f"{key},{dt.datetime.now().isoformat(timespec='seconds')}\n")


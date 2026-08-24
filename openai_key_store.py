# -*- coding: utf-8 -*-
"""Local protected storage for the OpenAI API key on Windows."""
from __future__ import annotations

import base64
import ctypes
import json
import os
from ctypes import wintypes
from datetime import datetime
from pathlib import Path
from typing import Optional


CONFIG_DIR = Path(os.environ.get("APPDATA", str(Path.home()))) / "RRT_AUTOMACAO_FINAL_OFICIAL"
DEFAULT_KEY_PATH = CONFIG_DIR / "openai_api_key.json"


class KeyStoreError(RuntimeError):
    """Raised when the local secret store cannot read or write safely."""


class DATA_BLOB(ctypes.Structure):
    _fields_ = [
        ("cbData", wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_byte)),
    ]


def _blob_from_bytes(data: bytes) -> tuple[DATA_BLOB, ctypes.Array]:
    buffer = ctypes.create_string_buffer(data)
    blob = DATA_BLOB(len(data), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_byte)))
    return blob, buffer


def _protect(data: bytes) -> bytes:
    if os.name != "nt":
        raise KeyStoreError("Salvar chave localmente exige Windows.")
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptProtectData.argtypes = [
        ctypes.POINTER(DATA_BLOB),
        wintypes.LPCWSTR,
        ctypes.POINTER(DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(DATA_BLOB),
    ]
    crypt32.CryptProtectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p
    in_blob, _buffer = _blob_from_bytes(data)
    out_blob = DATA_BLOB()
    ok = crypt32.CryptProtectData(
        ctypes.byref(in_blob),
        "DOC RRT Assistente OpenAI API Key",
        None,
        None,
        None,
        0,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise KeyStoreError("Windows nao permitiu proteger a chave OpenAI.")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(ctypes.cast(out_blob.pbData, ctypes.c_void_p))


def _unprotect(data: bytes) -> bytes:
    if os.name != "nt":
        raise KeyStoreError("Ler chave salva localmente exige Windows.")
    crypt32 = ctypes.windll.crypt32
    kernel32 = ctypes.windll.kernel32
    crypt32.CryptUnprotectData.argtypes = [
        ctypes.POINTER(DATA_BLOB),
        ctypes.POINTER(wintypes.LPWSTR),
        ctypes.POINTER(DATA_BLOB),
        ctypes.c_void_p,
        ctypes.c_void_p,
        wintypes.DWORD,
        ctypes.POINTER(DATA_BLOB),
    ]
    crypt32.CryptUnprotectData.restype = wintypes.BOOL
    kernel32.LocalFree.argtypes = [ctypes.c_void_p]
    kernel32.LocalFree.restype = ctypes.c_void_p
    in_blob, _buffer = _blob_from_bytes(data)
    out_blob = DATA_BLOB()
    description = wintypes.LPWSTR()
    ok = crypt32.CryptUnprotectData(
        ctypes.byref(in_blob),
        ctypes.byref(description),
        None,
        None,
        None,
        0,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise KeyStoreError("Nao consegui ler a chave OpenAI salva neste usuario do Windows.")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        kernel32.LocalFree(ctypes.cast(out_blob.pbData, ctypes.c_void_p))
        if description:
            kernel32.LocalFree(ctypes.cast(description, ctypes.c_void_p))


def save_openai_key(api_key: str, *, path: Optional[Path] = None) -> None:
    key = str(api_key or "").strip()
    if not key:
        raise KeyStoreError("Chave OpenAI vazia.")
    target = path or DEFAULT_KEY_PATH
    target.parent.mkdir(parents=True, exist_ok=True)
    protected = _protect(key.encode("utf-8"))
    payload = {
        "scheme": "windows_dpapi_user",
        "saved_at": datetime.now().isoformat(timespec="seconds"),
        "ciphertext": base64.b64encode(protected).decode("ascii"),
    }
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def load_openai_key(*, path: Optional[Path] = None) -> str:
    target = path or DEFAULT_KEY_PATH
    if not target.is_file():
        return ""
    try:
        payload = json.loads(target.read_text(encoding="utf-8"))
        if not isinstance(payload, dict):
            return ""
        if payload.get("scheme") != "windows_dpapi_user":
            return ""
        raw = base64.b64decode(str(payload.get("ciphertext") or ""))
        return _unprotect(raw).decode("utf-8").strip()
    except KeyStoreError:
        raise
    except Exception as exc:
        raise KeyStoreError(f"Arquivo de chave OpenAI invalido: {exc}") from exc


def has_saved_openai_key(*, path: Optional[Path] = None) -> bool:
    return (path or DEFAULT_KEY_PATH).is_file()


def clear_openai_key(*, path: Optional[Path] = None) -> None:
    target = path or DEFAULT_KEY_PATH
    if target.exists():
        target.unlink()

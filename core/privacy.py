"""Privacidad y modo portátil.

- Carpeta temporal de sesión en `tempfile.gettempdir()/DocuStudioPro/sesion_<id>`.
- Limpieza automática al cerrar (atexit + on_close) y de restos antiguos al arrancar.
- API Keys solo en RAM; únicamente se guardan en disco si la persona marca
  "Recordar en este PC" (`%APPDATA%/DocuStudioPro/settings.json`).
- "Cerrar y Borrar App": en ejecutable congelado (PyInstaller), un .bat temporal
  espera a que el proceso termine y borra el propio .exe.
"""

from __future__ import annotations

import atexit
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
from pathlib import Path

APP_FOLDER = "DocuStudioPro"
SESSION_PREFIX = "sesion_"
KEY_NAMES = ("gemini", "openai", "groq", "unsplash", "pexels")

_session_dir: Path | None = None
_atexit_registered = False


# ---------------------------------------------------------------------------
# Carpeta temporal de sesión
# ---------------------------------------------------------------------------


def temp_root() -> Path:
    return Path(tempfile.gettempdir()) / APP_FOLDER


def start_session() -> Path:
    """Crea una carpeta de sesión nueva y registra su limpieza al salir."""
    global _session_dir, _atexit_registered
    if _session_dir is not None and _session_dir.exists():
        return _session_dir
    root = temp_root()
    root.mkdir(parents=True, exist_ok=True)
    _session_dir = root / f"{SESSION_PREFIX}{uuid.uuid4().hex[:10]}"
    _session_dir.mkdir(parents=True, exist_ok=True)
    if not _atexit_registered:
        atexit.register(cleanup_session)
        _atexit_registered = True
    _cleanup_stale_sessions()
    return _session_dir


def _cleanup_stale_sessions(max_age_hours: float = 24.0) -> None:
    """Elimina sesiones huérfanas de ejecuciones anteriores (nunca la actual)."""
    try:
        root = temp_root()
        if not root.exists():
            return
        now = time.time()
        for child in root.iterdir():
            if child == _session_dir or not child.name.startswith(SESSION_PREFIX):
                continue
            try:
                if child.is_dir() and (now - child.stat().st_mtime) > max_age_hours * 3600:
                    shutil.rmtree(child, ignore_errors=True)
            except OSError:
                continue
    except Exception:
        pass


def get_session_dir() -> Path:
    if _session_dir is None or not _session_dir.exists():
        return start_session()
    return _session_dir


def session_subdir(name: str) -> Path:
    path = get_session_dir() / name
    path.mkdir(parents=True, exist_ok=True)
    return path


def cleanup_session() -> None:
    """Borra la carpeta temporal de la sesión (idempotente)."""
    global _session_dir
    target = _session_dir
    _session_dir = None
    if target is None:
        return
    for _ in range(4):
        shutil.rmtree(target, ignore_errors=True)
        if not target.exists():
            break
        time.sleep(0.15)
    try:
        root = temp_root()
        if root.exists() and not any(root.iterdir()):
            root.rmdir()
    except OSError:
        pass


def session_size_bytes() -> int:
    target = _session_dir
    if target is None or not target.exists():
        return 0
    total = 0
    for dirpath, _dirnames, filenames in os.walk(target):
        for name in filenames:
            try:
                total += (Path(dirpath) / name).stat().st_size
            except OSError:
                continue
    return total


# ---------------------------------------------------------------------------
# API Keys: RAM por defecto, disco solo con "Recordar en este PC"
# ---------------------------------------------------------------------------


def settings_dir() -> Path:
    base = os.environ.get("APPDATA") or os.environ.get("XDG_CONFIG_HOME") or str(Path.home())
    return Path(base) / APP_FOLDER


def settings_file() -> Path:
    return settings_dir() / "settings.json"


def load_remembered_keys() -> dict[str, str]:
    """Lee las claves guardadas (solo si el usuario marcó 'Recordar en este PC')."""
    try:
        path = settings_file()
        if not path.exists():
            return {}
        data = json.loads(path.read_text(encoding="utf-8"))
        keys = data.get("keys", {}) if isinstance(data, dict) else {}
        if not isinstance(keys, dict):
            return {}
        return {str(k): str(v) for k, v in keys.items() if k in KEY_NAMES and isinstance(v, str) and v.strip()}
    except Exception:
        return {}


def save_remembered_keys(keys: dict[str, str]) -> bool:
    """Guarda en disco solo si se llama explícitamente (checkbox marcado)."""
    clean = {k: v.strip() for k, v in (keys or {}).items() if k in KEY_NAMES and isinstance(v, str) and v.strip()}
    try:
        path = settings_file()
        if not clean:
            if path.exists():
                path.unlink()
            return True
        path.parent.mkdir(parents=True, exist_ok=True)
        tmp = path.with_suffix(".tmp")
        payload = {"version": 1, "keys": clean, "updated_at": time.strftime("%Y-%m-%d %H:%M:%S")}
        tmp.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, path)
        return True
    except Exception:
        return False


def clear_remembered_keys() -> bool:
    try:
        path = settings_file()
        if path.exists():
            path.unlink()
        return True
    except Exception:
        return False


def has_remembered_keys() -> bool:
    return bool(load_remembered_keys())


# ---------------------------------------------------------------------------
# Autodestrucción del ejecutable
# ---------------------------------------------------------------------------


def is_frozen_exe() -> bool:
    return bool(getattr(sys, "frozen", False))


def frozen_executable() -> str | None:
    if is_frozen_exe():
        return str(Path(sys.executable))
    return None


def build_erase_script(exe_path: str) -> str:
    """Contenido del .bat que borra el .exe cuando el proceso lo libera."""
    exe = Path(exe_path)
    exe_dir = exe.parent
    internal = exe_dir / "_internal"

    def q(path: str) -> str:
        return path.replace("%", "%%").replace('"', "'")

    target = q(str(exe))
    internal_q = q(str(internal))
    dir_q = q(str(exe_dir))
    lines = [
        "@echo off",
        "chcp 65001 >nul",
        "setlocal",
        f'set "TARGET={target}"',
        "for /L %%i in (1,1,120) do (",
        '  if not exist "%TARGET%" goto removed',
        '  del /f /q "%TARGET%" >nul 2>&1',
        '  if not exist "%TARGET%" goto removed',
        "  ping -n 2 127.0.0.1 >nul",
        ")",
        "goto end",
        ":removed",
        # Quita tambien los accesos directos creados por install.ps1 (Escritorio e Inicio)
        "powershell -NoProfile -ExecutionPolicy Bypass -Command \"$dirs=@([Environment]::GetFolderPath('Desktop'),[Environment]::GetFolderPath('Programs')); foreach($d in $dirs){$f=Join-Path $d 'DocuStudio Pro.lnk'; if(Test-Path -LiteralPath $f){Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue}}\" >nul 2>&1",
        f'if exist "{internal_q}" rmdir /s /q "{internal_q}" >nul 2>&1',
        f'rmdir "{dir_q}" >nul 2>&1',
        ":end",
        'del /f /q "%~f0" >nul 2>&1',
        "",
    ]
    return "\r\n".join(lines)


def schedule_self_delete(exe_path: str | None = None) -> Path | None:
    """Lanza en segundo plano el script que borra el .exe. Solo en modo congelado."""
    target = exe_path or frozen_executable()
    if not target:
        return None
    exe = Path(target)
    if not exe.exists() or exe.suffix.lower() != ".exe":
        return None
    try:
        bat = temp_root() / f"erase_{uuid.uuid4().hex[:8]}.bat"
        bat.parent.mkdir(parents=True, exist_ok=True)
        bat.write_text(build_erase_script(str(exe)), encoding="utf-8", newline="")
        creationflags = 0
        if os.name == "nt":
            creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
        subprocess.Popen(
            ["cmd.exe", "/c", str(bat)],
            cwd=str(bat.parent),
            creationflags=creationflags,
            close_fds=True,
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
        return bat
    except Exception:
        return None

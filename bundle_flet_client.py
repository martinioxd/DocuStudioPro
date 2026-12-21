"""Crea assets/flet-windows.zip con el cliente de escritorio de Flet ya descargado.

Flet guarda el cliente en `~/.flet/client/flet-desktop-full-<version>` la primera vez
que se ejecuta la app en modo desarrollo. Este script lo comprime con la estructura
que espera `flet_desktop` (`flet/flet.exe`, `flet/data/...`) para incrustarlo en el
`.exe` y que la app instalada arranque sin internet y sin depender de esa caché.
"""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path

import flet_desktop.version

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "assets" / "flet-windows.zip"


def main() -> int:
    cache_dir = Path.home() / ".flet" / "client" / f"flet-desktop-full-{flet_desktop.version.version}"
    client_exe = cache_dir / "flet" / "flet.exe"

    if OUT.exists() and OUT.stat().st_size > 1_000_000:
        print(f"Cliente Flet ya empaquetado: {OUT} ({OUT.stat().st_size / 1e6:.1f} MB)")
        return 0
    if not client_exe.exists():
        print(f"No se encontró el cliente Flet en {cache_dir}")
        print("Abre la app una vez en modo desarrollo (uv run python main.py) para que Flet lo descargue y vuelve a intentarlo.")
        return 1

    OUT.parent.mkdir(parents=True, exist_ok=True)
    tmp = OUT.with_suffix(".zip.tmp")
    files = 0
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zf:
        for file in sorted(cache_dir.rglob("*")):
            if not file.is_file():
                continue
            if file.name in (".extensions", ".last-used"):
                continue
            zf.write(file, arcname=file.relative_to(cache_dir).as_posix())
            files += 1
    tmp.replace(OUT)
    print(f"Cliente Flet empaquetado: {OUT} ({OUT.stat().st_size / 1e6:.1f} MB, {files} archivos)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

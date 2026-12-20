"""Gestor multimedia y extractor de datos.

- Extrae imágenes y tablas de PDF, PPTX, DOCX y XLSX antiguos.
- Busca fotos sin marca de agua en Unsplash y Pexels (API Key en RAM).
- Renderiza diagramas Mermaid con mermaid.ink.
- Normaliza toda imagen a PNG/JPG (tamaño máximo 2200 px) dentro de la carpeta
  temporal de la sesión, para que PowerPoint, Word y PDF las acepten siempre y
  no queden metadatos ocultos.
"""

from __future__ import annotations

import base64
import hashlib
import io
import re
import uuid
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable

import requests
from PIL import Image, ImageOps

from core.models import TableData, slugify_filename

USER_AGENT = "DocuStudioPro/1.0 (aplicación de escritorio; uso personal)"
MAX_IMAGE_SIDE = 2200


class MediaError(Exception):
    """Error controlado con mensaje listo para mostrar en la interfaz."""


# ---------------------------------------------------------------------------
# Modelos de resultados
# ---------------------------------------------------------------------------


@dataclass
class ExtractedImage:
    id: str
    path: str
    source_name: str
    label: str
    width: int = 0
    height: int = 0


@dataclass
class ExtractedTable:
    id: str
    source_name: str
    label: str
    table: TableData

    def preview_text(self, max_rows: int = 4, max_cols: int = 5) -> str:
        headers = self.table.headers[:max_cols]
        lines = [" | ".join(h[:18] for h in headers)]
        lines.append("-+-".join("---" for _ in headers))
        for row in self.table.rows[:max_rows]:
            cells = [(row[i] if i < len(row) else "")[:18] for i in range(len(headers))]
            lines.append(" | ".join(cells))
        if len(self.table.rows) > max_rows:
            lines.append(f"… {len(self.table.rows) - max_rows} filas más")
        return "\n".join(lines)


@dataclass
class ExtractionResult:
    source_path: str
    source_name: str
    images: list[ExtractedImage] = field(default_factory=list)
    tables: list[ExtractedTable] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def summary(self) -> str:
        img = len(self.images)
        tab = len(self.tables)
        return f"{img} imagen{'es' if img != 1 else ''} · {tab} tabla{'s' if tab != 1 else ''}"


@dataclass
class PhotoResult:
    id: str
    source: str
    description: str
    author: str
    page_url: str
    thumb_path: str  # ruta local o URL remota si no se pudo descargar
    full_url: str


# ---------------------------------------------------------------------------
# Imágenes: normalización
# ---------------------------------------------------------------------------


def normalize_image_to_file(
    dest_dir: str | Path,
    prefix: str = "img",
    data: bytes | None = None,
    src_path: str | Path | None = None,
    max_side: int = MAX_IMAGE_SIDE,
) -> tuple[str, int, int] | None:
    """Convierte cualquier imagen a PNG/JPG limpio dentro de `dest_dir`.

    Devuelve (ruta, ancho, alto) o None si no se pudo procesar.
    """
    if data is None and src_path is None:
        return None
    try:
        dest = Path(dest_dir)
        dest.mkdir(parents=True, exist_ok=True)
        if data is not None:
            img = Image.open(io.BytesIO(data))
        else:
            img = Image.open(str(src_path))
        img.load()
        img = ImageOps.exif_transpose(img)
        width, height = img.size
        if width < 1 or height < 1:
            return None
        if max(width, height) > max_side:
            ratio = max_side / float(max(width, height))
            img = img.resize((max(1, int(width * ratio)), max(1, int(height * ratio))), Image.LANCZOS)
        has_alpha = False
        if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
            rgba = img.convert("RGBA")
            alpha = rgba.getchannel("A")
            low, _high = alpha.getextrema()
            has_alpha = low < 250
            if has_alpha:
                img = rgba
            else:
                img = rgba.convert("RGB")
        elif img.mode != "RGB":
            img = img.convert("RGB")
        safe_prefix = slugify_filename(prefix, "img", 28)
        stem = f"{safe_prefix}_{uuid.uuid4().hex[:10]}"
        if has_alpha:
            out = dest / f"{stem}.png"
            img.save(out, format="PNG", optimize=True)
        else:
            out = dest / f"{stem}.jpg"
            img = img.convert("RGB")
            img.save(out, format="JPEG", quality=90, optimize=True)
        return str(out), img.size[0], img.size[1]
    except Exception:
        return None


def import_local_image(src_path: str | Path, session_dir: str | Path) -> str:
    """Copia una imagen local a la sesión temporal, normalizada y sin metadatos."""
    src = Path(str(src_path))
    if not src.exists():
        raise MediaError("La imagen seleccionada ya no existe.")
    result = normalize_image_to_file(Path(session_dir) / "media", prefix="local", src_path=src)
    if result is None:
        raise MediaError("No se pudo leer la imagen. Usa PNG, JPG, WEBP, BMP o GIF.")
    return result[0]


def make_preview_data_uri(path: str | Path, max_size: tuple[int, int] = (520, 340), quality: int = 82) -> str:
    """Miniatura JPEG en data URI para mostrarla en Flet sin depender de rutas locales."""
    try:
        img = Image.open(str(path))
        img = ImageOps.exif_transpose(img)
        if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
            rgba = img.convert("RGBA")
            background = Image.new("RGB", rgba.size, (255, 255, 255))
            background.paste(rgba, mask=rgba.getchannel("A"))
            img = background
        elif img.mode != "RGB":
            img = img.convert("RGB")
        img.thumbnail(max_size, Image.LANCZOS)
        buffer = io.BytesIO()
        img.save(buffer, format="JPEG", quality=quality, optimize=True)
        encoded = base64.b64encode(buffer.getvalue()).decode("ascii")
        return f"data:image/jpeg;base64,{encoded}"
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# Extracción desde archivos
# ---------------------------------------------------------------------------


def _table_from_rows(rows: Iterable[Iterable[Any]]) -> TableData | None:
    clean: list[list[str]] = []
    for row in rows:
        values = ["" if cell is None else str(cell).strip() for cell in row]
        # Quitar celdas totalmente vacías al final
        while values and not values[-1]:
            values.pop()
        if any(v for v in values):
            clean.append(values)
    if not clean:
        return None
    width = max(len(r) for r in clean)
    if width < 2:
        return None
    headers = clean[0]
    body = clean[1:]
    if not headers or not any(headers):
        return None
    table = TableData(headers=headers, rows=body).normalized()
    if not table.headers or not table.rows:
        return None
    return table


def _iter_pptx_shapes(shapes: Iterable[Any]) -> Iterable[Any]:
    for shape in shapes:
        yield shape
        try:
            if hasattr(shape, "shapes") and not getattr(shape, "has_table", False):
                yield from _iter_pptx_shapes(shape.shapes)
        except Exception:
            continue


def _extract_pdf(path: Path, dest_dir: Path, prefix: str, source_name: str, result: ExtractionResult) -> None:
    try:
        import pymupdf as fitz  # type: ignore
    except Exception:
        try:
            import fitz  # PyMuPDF (versiones antiguas)
        except Exception as exc:
            raise MediaError("PyMuPDF no está disponible para leer PDF.") from exc

    seen_images: set[str] = set()
    warnings_done: set[str] = set()
    img_count = 0
    tab_count = 0
    doc = fitz.open(str(path))
    try:
        for page in doc:
            page_no = page.number + 1
            # -- Imágenes --
            try:
                for img_info in page.get_images(full=True):
                    xref = img_info[0]
                    try:
                        base = doc.extract_image(xref)
                    except Exception:
                        continue
                    data = base.get("image") if base else None
                    if not data:
                        continue
                    digest = hashlib.md5(data).hexdigest()
                    if digest in seen_images:
                        continue
                    seen_images.add(digest)
                    norm = normalize_image_to_file(dest_dir, prefix=f"{prefix}_p{page_no}", data=data)
                    if norm is None:
                        continue
                    img_count += 1
                    result.images.append(
                        ExtractedImage(
                            id=f"img_{uuid.uuid4().hex[:8]}",
                            path=norm[0],
                            source_name=source_name,
                            label=f"Página {page_no} · imagen {img_count}",
                            width=norm[1],
                            height=norm[2],
                        )
                    )
            except Exception:
                if "img" not in warnings_done:
                    warnings_done.add("img")
                    result.warnings.append("Algunas imágenes del PDF no se pudieron leer.")

            # -- Tablas --
            if hasattr(page, "find_tables"):
                try:
                    finder = page.find_tables()
                    for found in getattr(finder, "tables", []) or []:
                        try:
                            raw_rows = found.extract()
                        except Exception:
                            continue
                        table = _table_from_rows(raw_rows or [])
                        if table is None:
                            continue
                        tab_count += 1
                        result.tables.append(
                            ExtractedTable(
                                id=f"tab_{uuid.uuid4().hex[:8]}",
                                source_name=source_name,
                                label=f"Página {page_no} · tabla {tab_count}",
                                table=table,
                            )
                        )
                except Exception:
                    if "tab" not in warnings_done:
                        warnings_done.add("tab")
                        result.warnings.append("No se pudieron detectar todas las tablas del PDF (algunas son imágenes).")
    finally:
        doc.close()


def _extract_pptx(path: Path, dest_dir: Path, prefix: str, source_name: str, result: ExtractionResult) -> None:
    try:
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
    except Exception as exc:
        raise MediaError("python-pptx no está disponible para leer presentaciones.") from exc

    prs = Presentation(str(path))
    seen_images: set[str] = set()
    img_count = 0
    tab_count = 0
    for slide_no, slide in enumerate(prs.slides, start=1):
        for shape in _iter_pptx_shapes(slide.shapes):
            # Imágenes
            try:
                is_picture = getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE
                if not is_picture and not hasattr(shape, "image"):
                    is_picture = False
                elif not is_picture and getattr(shape, "has_table", False):
                    is_picture = False
                if is_picture:
                    image = shape.image
                    blob = image.blob
                    digest = hashlib.md5(blob).hexdigest()
                    if digest in seen_images:
                        continue
                    seen_images.add(digest)
                    norm = normalize_image_to_file(dest_dir, prefix=f"{prefix}_s{slide_no}", data=blob)
                    if norm is None:
                        continue
                    img_count += 1
                    result.images.append(
                        ExtractedImage(
                            id=f"img_{uuid.uuid4().hex[:8]}",
                            path=norm[0],
                            source_name=source_name,
                            label=f"Diapositiva {slide_no} · imagen {img_count}",
                            width=norm[1],
                            height=norm[2],
                        )
                    )
            except Exception:
                continue
            # Tablas
            try:
                if getattr(shape, "has_table", False):
                    rows = [[cell.text.strip() for cell in row.cells] for row in shape.table.rows]
                    table = _table_from_rows(rows)
                    if table is not None:
                        tab_count += 1
                        result.tables.append(
                            ExtractedTable(
                                id=f"tab_{uuid.uuid4().hex[:8]}",
                                source_name=source_name,
                                label=f"Diapositiva {slide_no} · tabla {tab_count}",
                                table=table,
                            )
                        )
            except Exception:
                continue


def _extract_docx(path: Path, dest_dir: Path, prefix: str, source_name: str, result: ExtractionResult) -> None:
    try:
        from docx import Document
    except Exception as exc:
        raise MediaError("python-docx no está disponible para leer documentos Word.") from exc

    document = Document(str(path))
    seen_images: set[str] = set()
    img_count = 0
    try:
        for rel in document.part.rels.values():
            try:
                if rel.is_external:
                    continue
                part = rel.target_part
                content_type = getattr(part, "content_type", "") or ""
                if not content_type.startswith("image/"):
                    continue
                blob = part.blob
                digest = hashlib.md5(blob).hexdigest()
                if digest in seen_images:
                    continue
                seen_images.add(digest)
                norm = normalize_image_to_file(dest_dir, prefix=f"{prefix}_img", data=blob)
                if norm is None:
                    continue
                img_count += 1
                result.images.append(
                    ExtractedImage(
                        id=f"img_{uuid.uuid4().hex[:8]}",
                        path=norm[0],
                        source_name=source_name,
                        label=f"Imagen {img_count}",
                        width=norm[1],
                        height=norm[2],
                    )
                )
            except Exception:
                continue
    except Exception:
        result.warnings.append("Algunas imágenes del documento Word no se pudieron extraer.")

    tab_count = 0
    for doc_table in getattr(document, "tables", []) or []:
        try:
            rows = [[cell.text.strip() for cell in row.cells] for row in doc_table.rows]
            table = _table_from_rows(rows)
            if table is None:
                continue
            tab_count += 1
            result.tables.append(
                ExtractedTable(
                    id=f"tab_{uuid.uuid4().hex[:8]}",
                    source_name=source_name,
                    label=f"Tabla {tab_count}",
                    table=table,
                )
            )
        except Exception:
            continue


def _extract_xlsx(path: Path, dest_dir: Path, prefix: str, source_name: str, result: ExtractionResult) -> None:
    try:
        from openpyxl import load_workbook
    except Exception as exc:
        raise MediaError("openpyxl no está disponible para leer hojas de cálculo.") from exc

    wb = load_workbook(str(path), data_only=False, read_only=False)
    warnings_done: set[str] = set()
    img_count = 0
    tab_count = 0
    try:
        for ws in wb.worksheets:
            # Imágenes incrustadas
            for image in list(getattr(ws, "_images", []) or []):
                try:
                    data = image._data()  # bytes originales
                    norm = normalize_image_to_file(dest_dir, prefix=f"{prefix}_{slugify_filename(ws.title, 'hoja', 12)}", data=data)
                    if norm is None:
                        continue
                    img_count += 1
                    result.images.append(
                        ExtractedImage(
                            id=f"img_{uuid.uuid4().hex[:8]}",
                            path=norm[0],
                            source_name=source_name,
                            label=f"Hoja «{ws.title}» · imagen {img_count}",
                            width=norm[1],
                            height=norm[2],
                        )
                    )
                except Exception:
                    if "img" not in warnings_done:
                        warnings_done.add("img")
                        result.warnings.append("Alguna imagen incrustada en Excel no se pudo leer.")
                    continue
            # Tabla: rango usado de la hoja
            try:
                rows: list[list[Any]] = []
                for row in ws.iter_rows(values_only=True):
                    if row is None:
                        continue
                    values = list(row[:40])
                    if any(v is not None and str(v).strip() for v in values):
                        rows.append(values)
                    elif rows:
                        rows.append([])
                    if len(rows) >= 400:
                        break
                # Quitar filas vacías del final
                while rows and not any(v is not None and str(v).strip() for v in rows[-1]):
                    rows.pop()
                table = _table_from_rows(rows)
                if table is not None:
                    tab_count += 1
                    result.tables.append(
                        ExtractedTable(
                            id=f"tab_{uuid.uuid4().hex[:8]}",
                            source_name=source_name,
                            label=f"Hoja «{ws.title}» · tabla {tab_count}",
                            table=table,
                        )
                    )
            except Exception:
                if "tab" not in warnings_done:
                    warnings_done.add("tab")
                    result.warnings.append("Alguna hoja de Excel no se pudo convertir en tabla.")
                continue
    finally:
        try:
            wb.close()
        except Exception:
            pass


def extract_from_file(file_path: str | Path, session_dir: str | Path, source_name: str | None = None) -> ExtractionResult:
    """Extrae imágenes y tablas de un PDF, PPTX, DOCX o XLSX."""
    path = Path(str(file_path))
    if not path.exists():
        raise MediaError("El archivo seleccionado no existe.")
    ext = path.suffix.lower()
    if ext not in (".pdf", ".pptx", ".docx", ".xlsx"):
        raise MediaError("Formato no soportado. Usa PDF, PPTX, DOCX o XLSX.")
    name = source_name or path.name
    dest_dir = Path(session_dir) / "extraidos"
    dest_dir.mkdir(parents=True, exist_ok=True)
    prefix = slugify_filename(path.stem, "doc", 22)
    result = ExtractionResult(source_path=str(path), source_name=name)
    try:
        if ext == ".pdf":
            _extract_pdf(path, dest_dir, prefix, name, result)
        elif ext == ".pptx":
            _extract_pptx(path, dest_dir, prefix, name, result)
        elif ext == ".docx":
            _extract_docx(path, dest_dir, prefix, name, result)
        elif ext == ".xlsx":
            _extract_xlsx(path, dest_dir, prefix, name, result)
    except MediaError:
        raise
    except Exception as exc:
        raise MediaError(f"No se pudo leer «{name}»: {str(exc)[:180]}") from exc
    if not result.images and not result.tables and not result.warnings:
        result.warnings.append("No se encontraron imágenes ni tablas en este archivo.")
    return result


# ---------------------------------------------------------------------------
# Unsplash / Pexels
# ---------------------------------------------------------------------------


def _download_bytes(url: str, timeout: float = 25.0) -> bytes:
    response = requests.get(url, timeout=timeout, headers={"User-Agent": USER_AGENT})
    if response.status_code != 200:
        raise MediaError(f"La descarga falló (HTTP {response.status_code}).")
    content = response.content
    if not content:
        raise MediaError("La imagen remota llegó vacía.")
    return content


def _api_error(source: str, response: requests.Response) -> MediaError:
    if response.status_code in (401, 403):
        return MediaError(f"La API Key de {source} no es válida o no tiene permisos.")
    if response.status_code == 429:
        return MediaError(f"{source} alcanzó el límite de peticiones por hora. Espera unos minutos.")
    if response.status_code == 400:
        return MediaError(f"{source} rechazó la búsqueda. Prueba con otras palabras.")
    return MediaError(f"{source} respondió con error HTTP {response.status_code}.")


def _search_unsplash(query: str, api_key: str, per_page: int, dest: Path) -> list[PhotoResult]:
    try:
        response = requests.get(
            "https://api.unsplash.com/search/photos",
            params={"query": query, "per_page": per_page, "page": 1, "content_filter": "high", "orientation": "landscape"},
            headers={"Authorization": f"Client-ID {api_key}", "User-Agent": USER_AGENT},
            timeout=25,
        )
    except requests.RequestException as exc:
        raise MediaError("No se pudo conectar con Unsplash. Revisa tu conexión a internet.") from exc
    if response.status_code != 200:
        raise _api_error("Unsplash", response)
    try:
        payload = response.json()
    except ValueError as exc:
        raise MediaError("Unsplash devolvió una respuesta inesperada.") from exc

    photos: list[PhotoResult] = []
    for item in payload.get("results", []) or []:
        try:
            pid = str(item.get("id") or uuid.uuid4().hex[:8])
            urls = item.get("urls") or {}
            thumb_url = urls.get("small") or urls.get("regular")
            full_url = urls.get("regular") or urls.get("full") or thumb_url
            if not thumb_url or not full_url:
                continue
            thumb_path = thumb_url
            try:
                data = _download_bytes(thumb_url)
                norm = normalize_image_to_file(dest, prefix=f"unsplash_{pid}", data=data, max_side=900)
                if norm:
                    thumb_path = norm[0]
            except Exception:
                pass
            user = item.get("user") or {}
            photos.append(
                PhotoResult(
                    id=f"unsplash_{pid}",
                    source="Unsplash",
                    description=(item.get("alt_description") or item.get("description") or query)[:160],
                    author=user.get("name") or "Unsplash",
                    page_url=(item.get("links") or {}).get("html") or "https://unsplash.com",
                    thumb_path=thumb_path,
                    full_url=full_url,
                )
            )
        except Exception:
            continue
    return photos


def _search_pexels(query: str, api_key: str, per_page: int, dest: Path) -> list[PhotoResult]:
    try:
        response = requests.get(
            "https://api.pexels.com/v1/search",
            params={"query": query, "per_page": per_page, "page": 1, "orientation": "landscape"},
            headers={"Authorization": api_key, "User-Agent": USER_AGENT},
            timeout=25,
        )
    except requests.RequestException as exc:
        raise MediaError("No se pudo conectar con Pexels. Revisa tu conexión a internet.") from exc
    if response.status_code != 200:
        raise _api_error("Pexels", response)
    try:
        payload = response.json()
    except ValueError as exc:
        raise MediaError("Pexels devolvió una respuesta inesperada.") from exc

    photos: list[PhotoResult] = []
    for item in payload.get("photos", []) or []:
        try:
            pid = str(item.get("id") or uuid.uuid4().hex[:8])
            src = item.get("src") or {}
            thumb_url = src.get("medium") or src.get("large") or src.get("small")
            full_url = src.get("large2x") or src.get("original") or src.get("large") or thumb_url
            if not thumb_url or not full_url:
                continue
            thumb_path = thumb_url
            try:
                data = _download_bytes(thumb_url)
                norm = normalize_image_to_file(dest, prefix=f"pexels_{pid}", data=data, max_side=900)
                if norm:
                    thumb_path = norm[0]
            except Exception:
                pass
            photos.append(
                PhotoResult(
                    id=f"pexels_{pid}",
                    source="Pexels",
                    description=(item.get("alt") or query)[:160],
                    author=item.get("photographer") or "Pexels",
                    page_url=item.get("url") or "https://www.pexels.com",
                    thumb_path=thumb_path,
                    full_url=full_url,
                )
            )
        except Exception:
            continue
    return photos


def search_photos(
    source: str,
    query: str,
    api_key: str,
    session_dir: str | Path,
    per_page: int = 12,
) -> list[PhotoResult]:
    """Busca fotos sin marca de agua en Unsplash o Pexels."""
    source_key = (source or "").strip().lower()
    query = (query or "").strip()
    api_key = (api_key or "").strip()
    if not query:
        raise MediaError("Escribe qué quieres buscar (por ejemplo: «reunión de equipo»).")
    if not api_key:
        label = "Unsplash" if source_key.startswith("uns") else "Pexels"
        raise MediaError(f"Falta la API Key de {label}. Consíguela gratis en {source_label_url(source_key)} y pégala aquí.")
    dest = Path(session_dir) / "web"
    dest.mkdir(parents=True, exist_ok=True)
    per_page = max(3, min(24, int(per_page)))
    if source_key.startswith("uns"):
        photos = _search_unsplash(query, api_key, per_page, dest)
    elif source_key.startswith("pex"):
        photos = _search_pexels(query, api_key, per_page, dest)
    else:
        raise MediaError("Fuente no soportada. Elige Unsplash o Pexels.")
    if not photos:
        platform = "Unsplash" if source_key.startswith("uns") else "Pexels"
        raise MediaError(f"Sin resultados en {platform} para «{query}». Prueba con otras palabras.")
    return photos


def source_label_url(source: str) -> str:
    if (source or "").lower().startswith("uns"):
        return "https://unsplash.com/developers"
    return "https://www.pexels.com/api/"


def download_photo(photo: PhotoResult, session_dir: str | Path) -> str:
    """Descarga la versión grande de una foto y la normaliza en la sesión."""
    dest = Path(session_dir) / "media"
    dest.mkdir(parents=True, exist_ok=True)
    try:
        data = _download_bytes(photo.full_url, timeout=35.0)
        norm = normalize_image_to_file(dest, prefix=f"{photo.source.lower()}_{photo.id[-8:]}", data=data)
        if norm is not None:
            return norm[0]
    except MediaError:
        pass
    except Exception:
        pass
    # Respaldo: usar la miniatura local si existe
    thumb = Path(photo.thumb_path) if photo.thumb_path and not photo.thumb_path.startswith("http") else None
    if thumb and thumb.exists():
        norm = normalize_image_to_file(dest, prefix=f"{photo.source.lower()}_thumb", src_path=thumb)
        if norm is not None:
            return norm[0]
    raise MediaError("No se pudo descargar la foto seleccionada. Prueba con otra.")


# ---------------------------------------------------------------------------
# Mermaid Ink
# ---------------------------------------------------------------------------

MERMAID_EXAMPLES: dict[str, str] = {
    "Flujo": "flowchart LR\n    A[Idea] --> B[Plan validado]\n    B --> C[Puesta en marcha]\n    C --> D[Resultados medibles]",
    "Proceso": "flowchart TD\n    A[Entrada de datos] --> B{¿Datos completos?}\n    B -- Sí --> C[Automatizar informe]\n    B -- No --> D[Revisión semanal]\n    D --> B\n    C --> E[Decisión]",
    "Línea de tiempo": "timeline\n    title Plan de 8 semanas\n    Semana 1-2 : Arranque\n    Semana 3-6 : Puesta en marcha\n    Semana 7-8 : Revisión y ajustes",
    "Secuencia": "sequenceDiagram\n    participant D as Dirección\n    participant E as Equipo\n    D->>E: Aprueba el arranque\n    E->>E: Configura y forma\n    E-->>D: Primeros resultados\n    D->>E: Decide ampliar",
}


def clean_mermaid_code(code: str) -> str:
    """Quita cercas markdown y líneas vacías sobrantes."""
    if not code:
        return ""
    text = code.strip()
    text = re.sub(r"^```(?:mermaid)?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*```$", "", text)
    lines = [line.rstrip() for line in text.splitlines()]
    return "\n".join(lines).strip()


def render_mermaid(code: str, out_path: str | Path, bg_color: str = "FFFFFF") -> str:
    """Renderiza un diagrama Mermaid a PNG usando https://mermaid.ink."""
    source = clean_mermaid_code(code)
    if not source:
        raise MediaError("Escribe el código del diagrama Mermaid (por ejemplo: flowchart LR; A[Idea] --> B[Resultado]).")
    if len(source) > 6000:
        raise MediaError("El diagrama es demasiado largo (máximo 6000 caracteres).")
    encoded = base64.urlsafe_b64encode(source.encode("utf-8")).decode("ascii")
    bg = re.sub(r"[^0-9A-Fa-f]", "", bg_color or "FFFFFF")[:6] or "FFFFFF"
    url = f"https://mermaid.ink/img/{encoded}?type=png&bgColor={bg}"
    try:
        response = requests.get(url, timeout=40, headers={"User-Agent": USER_AGENT})
    except requests.RequestException as exc:
        raise MediaError("No se pudo conectar con mermaid.ink. Revisa tu conexión a internet.") from exc
    if response.status_code != 200 or not response.content.startswith(b"\x89PNG"):
        raise MediaError(
            "Mermaid Ink no pudo dibujar el diagrama. Revisa la sintaxis (por ejemplo, que cada nodo con paréntesis o "
            "símbolos raros vaya entre comillas)."
        )
    data = response.content
    if len(data) < 200:
        raise MediaError("Mermaid Ink devolvió una imagen vacía. Revisa el código del diagrama.")
    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    # Normalizar a PNG con fondo blanco
    try:
        img = Image.open(io.BytesIO(data)).convert("RGBA")
        background = Image.new("RGB", img.size, (255, 255, 255))
        background.paste(img, mask=img.getchannel("A"))
        if max(background.size) > 2400:
            background.thumbnail((2400, 2400), Image.LANCZOS)
        background.save(out, format="PNG", optimize=True)
    except Exception as exc:
        raise MediaError("La imagen devuelta por Mermaid Ink no es válida.") from exc
    return str(out)

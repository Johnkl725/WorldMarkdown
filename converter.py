"""
converter.py
Clases de conversión de documentos a Markdown usando MarkItDown.
"""

from __future__ import annotations

import os
import struct
import tempfile
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import BinaryIO

import olefile
from markitdown import MarkItDown


# ──────────────────────────────────────────────
#  Resultado de una conversión individual
# ──────────────────────────────────────────────
@dataclass
class ConversionResult:
    """Almacena el resultado de convertir un solo archivo."""

    filename: str
    markdown: str
    success: bool
    error_message: str = ""
    converted_at: str = field(default_factory=lambda: datetime.now().strftime("%Y-%m-%d %H:%M:%S"))

    @property
    def word_count(self) -> int:
        """Número aproximado de palabras en el markdown resultante."""
        return len(self.markdown.split()) if self.markdown else 0

    @property
    def char_count(self) -> int:
        """Número de caracteres en el markdown resultante."""
        return len(self.markdown) if self.markdown else 0

    @property
    def line_count(self) -> int:
        """Número de líneas en el markdown resultante."""
        return self.markdown.count("\n") + 1 if self.markdown else 0


# ──────────────────────────────────────────────
#  Handler para formatos legacy (.ppt, .doc)
# ──────────────────────────────────────────────
class LegacyFormatHandler:
    """
    Extrae texto de formatos binarios legacy de Microsoft Office
    (.ppt, .doc) usando olefile + struct.

    MarkItDown no soporta estos formatos, solo sus versiones modernas
    (.pptx, .docx), así que este handler los maneja directamente.
    """

    # Extensiones que este handler sabe manejar
    LEGACY_EXTENSIONS: set[str] = {".ppt", ".doc"}

    @classmethod
    def can_handle(cls, filename: str) -> bool:
        """Devuelve True si el archivo es un formato legacy soportado."""
        return Path(filename).suffix.lower() in cls.LEGACY_EXTENSIONS

    @classmethod
    def convert(cls, file_path: str, filename: str) -> str:
        """Convierte un archivo legacy a Markdown."""
        ext = Path(filename).suffix.lower()
        if ext == ".ppt":
            return cls._extract_ppt(file_path, filename)
        elif ext == ".doc":
            return cls._extract_doc(file_path, filename)
        raise ValueError(f"Formato legacy no manejado: {ext}")

    # ── PPT (PowerPoint 97-2003) ─────────────
    @classmethod
    def _extract_ppt(cls, file_path: str, filename: str) -> str:
        """
        Extrae texto de un archivo .ppt parseando el stream OLE
        'PowerPoint Document' y leyendo los registros de texto
        (TextCharsAtom 0x0FA0 = UTF-16LE, TextBytesAtom 0x0FA8 = ASCII).
        """
        ole = olefile.OleFileIO(file_path)
        try:
            if not ole.exists("PowerPoint Document"):
                raise ValueError("Archivo PPT inválido: no contiene 'PowerPoint Document'")

            data = ole.openstream("PowerPoint Document").read()
        finally:
            ole.close()

        texts: list[str] = []
        offset = 0
        data_len = len(data)

        while offset < data_len - 8:
            # Header de registro PPT: 8 bytes
            # [0-1] recVer (4 bits) | recInstance (12 bits)
            # [2-3] recType (16 bits)
            # [4-7] recLen  (32 bits)
            ver_inst = struct.unpack_from("<H", data, offset)[0]
            rec_ver = ver_inst & 0x0F
            rec_type = struct.unpack_from("<H", data, offset + 2)[0]
            rec_len = struct.unpack_from("<I", data, offset + 4)[0]

            # Sanity check
            if rec_len > data_len - offset - 8:
                break

            if rec_type == 0x0FA0:  # TextCharsAtom – UTF-16LE
                chunk = data[offset + 8 : offset + 8 + rec_len]
                try:
                    texts.append(chunk.decode("utf-16-le"))
                except (UnicodeDecodeError, ValueError):
                    pass

            elif rec_type == 0x0FA8:  # TextBytesAtom – ASCII / Latin-1
                chunk = data[offset + 8 : offset + 8 + rec_len]
                try:
                    texts.append(chunk.decode("latin-1"))
                except (UnicodeDecodeError, ValueError):
                    pass

            # Si es un contenedor (recVer == 0x0F), entramos dentro;
            # de lo contrario, saltamos el registro completo.
            if rec_ver == 0x0F:
                offset += 8
            else:
                offset += 8 + rec_len

        if not texts:
            raise ValueError("No se pudo extraer texto del archivo PPT")

        # Formatear como Markdown
        base_name = Path(filename).stem
        slides: list[str] = []
        slide_num = 0

        for text in texts:
            text = text.strip()
            if not text:
                continue
            # Heurística: textos cortos (< 80 chars) y sin punto final
            # suelen ser títulos de diapositiva
            if len(text) < 100 and "\n" not in text and not text.endswith("."):
                slide_num += 1
                slides.append(f"## Diapositiva {slide_num}: {text}")
            else:
                slides.append(text)

        header = f"# {base_name}\n\n> Convertido desde formato PowerPoint 97-2003 (.ppt)\n"
        return header + "\n\n".join(slides)

    # ── DOC (Word 97-2003) ───────────────────
    @classmethod
    def _extract_doc(cls, file_path: str, filename: str) -> str:
        """
        Extrae texto de un archivo .doc leyendo el stream OLE
        'WordDocument' y la tabla de texto (piece table) del FIB.
        Fallback: extrae todas las cadenas legibles del stream.
        """
        ole = olefile.OleFileIO(file_path)
        try:
            if not ole.exists("WordDocument"):
                raise ValueError("Archivo DOC inválido: no contiene 'WordDocument'")

            word_stream = ole.openstream("WordDocument").read()

            # Intentar leer la tabla de CLX desde 0Table o 1Table
            table_stream: bytes | None = None
            for table_name in ("1Table", "0Table"):
                if ole.exists(table_name):
                    table_stream = ole.openstream(table_name).read()
                    break
        finally:
            ole.close()

        text = cls._extract_doc_text_from_streams(word_stream, table_stream)

        if not text or len(text.strip()) < 10:
            # Fallback: extraer texto legible del stream
            text = cls._extract_readable_text(word_stream)

        if not text or len(text.strip()) < 10:
            raise ValueError("No se pudo extraer texto del archivo DOC")

        base_name = Path(filename).stem
        header = f"# {base_name}\n\n> Convertido desde formato Word 97-2003 (.doc)\n\n"
        return header + text.strip()

    @staticmethod
    def _extract_doc_text_from_streams(
        word_stream: bytes, table_stream: bytes | None
    ) -> str:
        """
        Intenta extraer texto del DOC usando el FIB (File Information Block)
        y la piece table en el table stream.
        """
        if table_stream is None or len(word_stream) < 48:
            return ""

        try:
            # FIB: ccpText está en offset 0x004C (76) — cantidad de caracteres del body
            ccp_text = struct.unpack_from("<I", word_stream, 0x004C)[0]
            if ccp_text == 0 or ccp_text > 10_000_000:
                return ""

            # Offset al CLX en la tabla: FIB.fibRgFcLcbBlob.fcClx
            # En Word 97+ esto está en offsets variables dependiendo de nFib.
            # Usamos un approach heurístico: buscar el marcador 0x02 (piece table)
            # en el table stream.
            clx_offset = table_stream.find(b"\x02")
            if clx_offset == -1:
                return ""

            # Leer el tamaño del piece table
            if clx_offset + 5 > len(table_stream):
                return ""
            pt_size = struct.unpack_from("<I", table_stream, clx_offset + 1)[0]

            pt_start = clx_offset + 5
            pt_end = pt_start + pt_size
            if pt_end > len(table_stream):
                return ""

            # Cada piece descriptor tiene 4 bytes de CP + 8 bytes de descriptor
            # El número de pieces = (pt_size - 4*(n+1)) / 8
            # n+1 CPs, n descriptors
            # Resolver n: pt_size = 4*(n+1) + 8*n = 4 + 12*n → n = (pt_size - 4) / 12
            n_pieces = (pt_size - 4) // 12
            if n_pieces <= 0:
                return ""

            cp_offsets = []
            for i in range(n_pieces + 1):
                cp = struct.unpack_from("<I", table_stream, pt_start + i * 4)[0]
                cp_offsets.append(cp)

            desc_start = pt_start + (n_pieces + 1) * 4
            texts: list[str] = []

            for i in range(n_pieces):
                cp_start = cp_offsets[i]
                cp_end = cp_offsets[i + 1]
                char_count = cp_end - cp_start
                if char_count <= 0 or char_count > 10_000_000:
                    continue

                desc_offset = desc_start + i * 8
                if desc_offset + 8 > len(table_stream):
                    break

                fc_compressed = struct.unpack_from("<I", table_stream, desc_offset + 2)[0]
                is_ansi = bool(fc_compressed & 0x40000000)
                fc = fc_compressed & 0x3FFFFFFF

                if is_ansi:
                    fc_byte = fc // 2
                    byte_count = char_count
                    if fc_byte + byte_count > len(word_stream):
                        continue
                    chunk = word_stream[fc_byte : fc_byte + byte_count]
                    try:
                        texts.append(chunk.decode("latin-1"))
                    except (UnicodeDecodeError, ValueError):
                        pass
                else:
                    byte_count = char_count * 2
                    if fc + byte_count > len(word_stream):
                        continue
                    chunk = word_stream[fc : fc + byte_count]
                    try:
                        texts.append(chunk.decode("utf-16-le"))
                    except (UnicodeDecodeError, ValueError):
                        pass

            return "".join(texts)
        except (struct.error, IndexError, OverflowError):
            return ""

    @staticmethod
    def _extract_readable_text(data: bytes) -> str:
        """
        Fallback: extrae secuencias de texto legible del stream binario.
        Filtra caracteres de control y basura binaria.
        """
        import re

        # Intentar UTF-16LE primero (common en DOC)
        try:
            decoded = data.decode("utf-16-le", errors="ignore")
            # Filtrar caracteres de control excepto newlines y tabs
            cleaned = re.sub(r"[^\x20-\x7E\xA0-\xFF\n\r\t]", " ", decoded)
            # Colapsar espacios múltiples
            cleaned = re.sub(r"[ \t]{3,}", "\n", cleaned)
            cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
            if len(cleaned.strip()) > 50:
                return cleaned.strip()
        except Exception:
            pass

        # Fallback a Latin-1
        try:
            decoded = data.decode("latin-1", errors="ignore")
            cleaned = re.sub(r"[^\x20-\x7E\xA0-\xFF\n\r\t]", " ", decoded)
            cleaned = re.sub(r"[ \t]{3,}", "\n", cleaned)
            cleaned = re.sub(r"\n{3,}", "\n\n", cleaned)
            if len(cleaned.strip()) > 50:
                return cleaned.strip()
        except Exception:
            pass

        return ""


# ──────────────────────────────────────────────
#  Motor de conversión
# ──────────────────────────────────────────────
class DocumentConverter:
    """Convierte archivos de distintos formatos a Markdown."""

    SUPPORTED_EXTENSIONS: set[str] = {
        ".pdf", ".docx", ".doc", ".pptx", ".ppt",
        ".xlsx", ".xls", ".csv",
        ".html", ".htm", ".xml",
        ".txt", ".md", ".rst",
        ".json", ".yaml", ".yml",
        ".epub",
        ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff", ".webp",
        ".mp3", ".wav", ".ogg", ".flac",
        ".zip",
    }

    def __init__(self) -> None:
        self._engine = MarkItDown()
        self._legacy = LegacyFormatHandler()

    # ── helpers ──────────────────────────────
    @classmethod
    def is_supported(cls, filename: str) -> bool:
        """Comprueba si la extensión del archivo está soportada."""
        ext = Path(filename).suffix.lower()
        return ext in cls.SUPPORTED_EXTENSIONS

    @classmethod
    def get_extension(cls, filename: str) -> str:
        return Path(filename).suffix.lower()

    # ── conversión individual ────────────────
    def convert_file(self, uploaded_file: BinaryIO, filename: str) -> ConversionResult:
        """
        Convierte un archivo subido (file-like object) a Markdown.

        Parámetros
        ----------
        uploaded_file : BinaryIO
            Objeto tipo archivo (e.g. UploadedFile de Streamlit).
        filename : str
            Nombre original del archivo (para conservar la extensión).
        """
        if not self.is_supported(filename):
            return ConversionResult(
                filename=filename,
                markdown="",
                success=False,
                error_message=f"Formato no soportado: {self.get_extension(filename)}",
            )

        tmp_path: str | None = None
        try:
            # Guardar temporalmente
            suffix = Path(filename).suffix
            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                tmp.write(uploaded_file.read())
                tmp_path = tmp.name

            # Intentar con el handler legacy primero para .ppt / .doc
            if LegacyFormatHandler.can_handle(filename):
                try:
                    md_text = LegacyFormatHandler.convert(tmp_path, filename)
                    return ConversionResult(
                        filename=filename,
                        markdown=md_text.strip(),
                        success=True,
                    )
                except Exception:
                    pass  # Fallback a MarkItDown

            # MarkItDown para todos los demás formatos
            result = self._engine.convert(tmp_path)
            md_text: str = result.text_content or ""

            return ConversionResult(
                filename=filename,
                markdown=md_text.strip(),
                success=True,
            )
        except Exception as exc:  # noqa: BLE001
            return ConversionResult(
                filename=filename,
                markdown="",
                success=False,
                error_message=str(exc),
            )
        finally:
            if tmp_path and os.path.exists(tmp_path):
                os.unlink(tmp_path)

    # ── conversión por lotes ─────────────────
    def convert_batch(
        self,
        files: list[tuple[BinaryIO, str]],
    ) -> list[ConversionResult]:
        """
        Convierte una lista de archivos.

        Parámetros
        ----------
        files : list[tuple[BinaryIO, str]]
            Pares (file_object, filename).
        """
        return [self.convert_file(f, name) for f, name in files]


# ──────────────────────────────────────────────
#  Exportador – agrupa y descarga resultados
# ──────────────────────────────────────────────
class MarkdownExporter:
    """Genera archivos Markdown listos para descargar."""

    @staticmethod
    def single(result: ConversionResult) -> str:
        """Devuelve el markdown listo para descarga."""
        return result.markdown

    @staticmethod
    def merged(results: list[ConversionResult], separator: str = "\n\n---\n\n") -> str:
        """Combina múltiples resultados en un solo documento Markdown."""
        parts: list[str] = []
        for r in results:
            if r.success and r.markdown:
                parts.append(f"# 📄 {r.filename}\n\n{r.markdown}")
        return separator.join(parts)

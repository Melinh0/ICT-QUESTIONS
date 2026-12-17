#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from ai.chunking import Document  # noqa: E402
from core.textutil import (  # noqa: E402
    collapse_whitespace,
    detect_language,
    normalize,
    slugify,
)

RAW_DEFAULT = Path("data/documents/raw")
TEXT_DEFAULT = Path("data/documents/text")

EXCLUDE_DIRS = {"ModeloHuawei", "chromedriver_win32", "__MACOSX"}
TEXT_KINDS = (".pdf", ".docx", ".pptx", ".xlsx", ".txt", ".md", ".json")
ARCHIVE_KINDS = (".zip",)

_TITLE_NOISE = re.compile(
    r"^(hcIA|hcip|huawei confidential|copyright|notice|issue:|issue\b|all rights)",
    re.IGNORECASE,
)
_HASH_PREFIX = re.compile(r"^[0-9a-f]{16,40}_")
_TRAILING_NOISE = re.compile(
    r"(Huawei Confidential|Confidencial da Huawei|Machine Translated by Google)",
    re.IGNORECASE,
)

TAG_RULES = [
    (r"open ?euler", "openeuler"),
    (r"open ?gauss|gaussdb", "opengauss"),
    (r"kunpeng", "kunpeng"),
    (r"\biot\b", "iot"),
    (r"lab", "lab"),
    (r"student ?book|training material", "teoria"),
    (r"documentation", "documentacao"),
    (r"translate", "traduzido"),
    (r"hcIA", "hcia"),
    (r"hcip", "hcip"),
    (r"samba", "samba"),
    (r"cli|shell", "cli"),
    (r"storage|file ?system", "armazenamento"),
    (r"network", "rede"),
    (r"permission|user", "usuarios"),
]

def extract_pdf(path: Path) -> List[str]:
    with tempfile.NamedTemporaryFile("w+", suffix=".txt", delete=False) as tmp:
        tmp_path = Path(tmp.name)
    try:
        subprocess.run(
            ["pdftotext", "-layout", str(path), str(tmp_path)],
            check=True, capture_output=True, timeout=600,
        )
        raw = tmp_path.read_text(encoding="utf-8", errors="replace")
    except (subprocess.SubprocessError, OSError) as error:
        print(f"  ! falha no PDF {path.name}: {error}")
        return []
    finally:
        tmp_path.unlink(missing_ok=True)
    pages = [normalize(page) for page in raw.split("\f")]
    return [page for page in pages if page.strip()]

def _docx_pages(path: Path) -> List[str]:
    try:
        import docx  # type: ignore

        document = docx.Document(str(path))
        paragraphs = [p.text for p in document.paragraphs]
        tables = [
            "\n".join(" | ".join(cell.text for cell in row.cells) for row in table.rows)
            for table in document.tables
        ]
        lines = paragraphs + tables
    except Exception:
        lines = _xml_text_pages(path, "word/document.xml")
    return _group_lines(lines)

def _pptx_pages(path: Path) -> List[str]:
    lines: List[str] = []
    with zipfile.ZipFile(path) as archive:
        slides = sorted(
            name for name in archive.namelist()
            if re.match(r"ppt/slides/slide\d+\.xml$", name)
        )
        for slide in slides:
            lines.extend(_xml_text_lines(archive.read(slide)))
    return _group_lines(lines, group=40)

def _xlsx_pages(path: Path) -> List[str]:
    lines: List[str] = []
    with zipfile.ZipFile(path) as archive:
        shared: List[str] = []
        if "xl/sharedStrings.xml" in archive.namelist():
            shared = _xml_text_lines(archive.read("xl/sharedStrings.xml"))
        for sheet in sorted(
            name for name in archive.namelist()
            if re.match(r"xl/worksheets/sheet\d+\.xml$", name)
        ):
            lines.extend(_xml_text_lines(archive.read(sheet)) or [])
    return _group_lines(lines, group=30)

def _xml_text_lines(xml_bytes: bytes) -> List[str]:
    import xml.etree.ElementTree as ET

    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return []
    texts = [
        "".join(node.itertext()).strip()
        for node in root.iter()
        if node.tag.endswith("}t") or node.tag.endswith("}t")
    ]
    return [text for text in texts if text]

def _xml_text_pages(path: Path, inner: str) -> List[str]:
    with zipfile.ZipFile(path) as archive:
        if inner not in archive.namelist():
            return []
        return _xml_text_lines(archive.read(inner))

def _group_lines(lines: Iterable[str], group: int = 25) -> List[str]:
    lines = [line for line in lines if line and line.strip()]
    pages: List[str] = []
    for start in range(0, len(lines), group):
        pages.append("\n".join(lines[start:start + group]))
    return pages or [""]

def read_plain(path: Path) -> List[str]:
    text = path.read_text(encoding="utf-8", errors="replace")
    if path.suffix.lower() == ".json":
        try:
            data = json.loads(text)
            if isinstance(data, dict):
                text = "\n\n".join(
                    str(value) for value in data.values() if isinstance(value, str)
                )
            elif isinstance(data, list):
                text = "\n\n".join(json.dumps(item, ensure_ascii=False) for item in data)
        except json.JSONDecodeError:
            pass
    return [normalize(page) for page in text.split("\f") if page.strip()] or [text]

EXTRACTORS = {
    ".pdf": extract_pdf,
    ".docx": _docx_pages,
    ".pptx": _pptx_pages,
    ".xlsx": _xlsx_pages,
    ".txt": read_plain,
    ".md": read_plain,
    ".json": read_plain,
}

def repair_name(name: str) -> str:
    suspicious = {ch for ch in name if ord(ch) > 127}
    if not suspicious:
        return name
    for encoder in ("cp437", "latin-1"):
        try:
            raw = name.encode(encoder)
        except UnicodeEncodeError:
            continue
        for decoder in ("gb18030", "big5", "shift_jis"):
            try:
                fixed = raw.decode(decoder)
            except UnicodeDecodeError:
                continue
            if fixed == name or "\ufffd" in fixed:
                continue
            if suspicious & {ch for ch in fixed if ord(ch) > 127}:
                continue
            return fixed
    return name


def clean_title(path: Path, first_page: str) -> str:
    stem = repair_name(path.stem)
    stem = _HASH_PREFIX.sub("", stem)
    stem = re.sub(r"\s*\((?:PC|Server) Edition\)\s*$", "", stem, flags=re.I)
    stem = re.sub(r"\s*\.?$", "", stem)
    stem = re.sub(r"\s{2,}", " ", stem).strip(" -_")
    if stem and not _TITLE_NOISE.match(stem):
        return stem[:120]
    for line in (first_page or "").splitlines():
        line = line.strip()
        if len(line) > 3 and not _TITLE_NOISE.match(line):
            return re.sub(r"\s{2,}", " ", line)[:120]
    return stem or path.stem

def tags_for(path: Path, text: str) -> List[str]:
    haystack = f"{path.name.lower()} {text[:1500].lower()}"
    tags = []
    for pattern, tag in TAG_RULES:
        if re.search(pattern, haystack, flags=re.IGNORECASE) and tag not in tags:
            tags.append(tag)
    return tags or ["geral"]

def content_hash(pages: List[str]) -> str:
    joined = collapse_whitespace(normalize("\n".join(pages)))
    return hashlib.sha1(joined.encode("utf-8")).hexdigest()

def clean_pages(pages: List[str]) -> List[str]:
    cleaned: List[str] = []
    for page in pages:
        lines = []
        for line in page.splitlines():
            stripped = line.strip()
            if not stripped:
                continue
            if re.fullmatch(r"\d{1,3}", stripped):
                continue
            if _TRAILING_NOISE.search(stripped) and len(stripped) < 90:
                continue
            lines.append(re.sub(r"[ \t]{2,}", "  ", stripped))
        if lines:
            cleaned.append("\n".join(lines))
    return cleaned

def expand_archives(root: Path) -> List[Path]:
    found: List[Path] = []
    for archive in sorted(root.rglob("*.zip")):
        target = archive.parent / f"_unzip_{archive.stem}"
        if target.exists():
            print(f"  = {archive.name} já expandido em {target.name}/")
            continue
        target.mkdir(parents=True, exist_ok=True)
        try:
            with zipfile.ZipFile(archive) as handle:
                handle.extractall(target)
            print(f"  + {archive.name} → {target.name}/")
        except zipfile.BadZipFile as error:
            print(f"  ! zip inválido {archive.name}: {error}")
    for path in sorted(root.rglob("*")):
        if not path.is_file():
            continue
        if any(part in EXCLUDE_DIRS for part in path.parts):
            continue
        if path.suffix.lower() in TEXT_KINDS:
            found.append(path)
    return found

def build_document(path: Path, root: Path) -> Optional[Document]:
    suffix = path.suffix.lower()
    extractor = EXTRACTORS.get(suffix)
    if not extractor:
        return None
    pages = clean_pages(extractor(path))
    if not pages:
        return None
    full_text = "\n".join(pages)
    if len(full_text.strip()) < 400:
        return None
    language = detect_language(full_text)
    title = clean_title(path, pages[0])
    relative = repair_name(path.relative_to(root).as_posix())
    return Document(
        doc_id=slugify(title, fallback=path.stem),
        title=title,
        source_file=relative,
        kind=suffix.lstrip("."),
        language=language,
        tags=tags_for(path, full_text),
        pages=pages,
        meta={
            "sha1": content_hash(pages),
            "size_bytes": path.stat().st_size,
            "page_count": len(pages),
        },
    )

def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Extrai e normaliza os documentos do ZIP para data/documents/text.")
    parser.add_argument("--raw", default=str(RAW_DEFAULT), help="pasta com os arquivos brutos")
    parser.add_argument("--out", default=str(TEXT_DEFAULT), help="pasta de saída")
    parser.add_argument("--only", choices=["pdf", "docx", "pptx", "xlsx", "text"],
                        help="filtra por tipo de arquivo")
    parser.add_argument("--keep-duplicates", action="store_true",
                        help="não descarta documentos com conteúdo idêntico")
    args = parser.parse_args(argv)

    root = Path(args.raw)
    if not root.exists():
        print(f"pasta não encontrada: {root}")
        print("descompacte o ZIP em data/documents/raw primeiro")
        return 1
    out_dir = Path(args.out)
    out_dir.mkdir(parents=True, exist_ok=True)

    print(f"varrendo {root} …")
    files = expand_archives(root)
    if args.only:
        kinds = {
            "pdf": ".pdf", "docx": ".docx", "pptx": ".pptx", "xlsx": ".xlsx",
            "text": ".txt",
        }[args.only]
        files = [path for path in files if path.suffix.lower() == kinds]
    print(f"{len(files)} arquivos candidatos\n")

    documents: List[Document] = []
    seen_hash: Dict[str, str] = {}
    duplicates: List[Dict[str, str]] = []

    for path in files:
        try:
            document = build_document(path, root)
        except Exception as error:
            print(f"  ! {path.name}: {error}")
            continue
        if document is None:
            continue
        digest = document.meta["sha1"]
        if not args.keep_duplicates and digest in seen_hash:
            duplicates.append(
                {"kept": seen_hash[digest], "duplicate": document.source_file}
            )
            continue
        seen_hash[digest] = document.source_file
        documents.append(document)
        print(
            f"  ✓ {document.source_file}  [{document.kind}/{document.language}] "
            f"{document.meta['page_count']} págs · {len(document.text)} chars · "
            f"tags={','.join(document.tags[:4])}"
        )

    index: List[Dict[str, Any]] = []
    for document in documents:
        target = out_dir / f"{document.doc_id}.json"
        counter = 2
        while target.exists():
            target = out_dir / f"{document.doc_id}-{counter}.json"
            counter += 1
        target.write_text(
            json.dumps(document.to_dict(), ensure_ascii=False, indent=1),
            encoding="utf-8",
        )
        index.append(
            {
                "doc_id": document.doc_id,
                "title": document.title,
                "source_file": document.source_file,
                "kind": document.kind,
                "language": document.language,
                "tags": document.tags,
                "pages": len(document.pages),
                "chars": len(document.text),
                "file": target.name,
            }
        )

    manifest = {
        "generated_at": __import__("time").strftime("%Y-%m-%dT%H:%M:%S"),
        "source_root": str(root),
        "documents": len(documents),
        "total_pages": sum(doc.meta["page_count"] for doc in documents),
        "total_chars": sum(len(doc.text) for doc in documents),
        "languages": {
            "pt": sum(1 for doc in documents if doc.language == "pt"),
            "en": sum(1 for doc in documents if doc.language == "en"),
        },
        "duplicates": duplicates,
    }
    (out_dir / "index.json").write_text(
        json.dumps(index, ensure_ascii=False, indent=1), encoding="utf-8"
    )
    (out_dir.parent / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8"
    )

    print(
        f"\n{len(documents)} documentos → {out_dir}\n"
        f"{manifest['total_pages']} páginas · {manifest['total_chars']} caracteres "
        f"· {len(duplicates)} duplicados descartados"
    )
    return 0

if __name__ == "__main__":
    raise SystemExit(main())

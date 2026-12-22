#!/usr/bin/env python3
"""Deterministic EndNote-helper core.

It reads a Word manuscript with numeric in-text citations and a numbered
reference list, reads an EndNote library snapshot, and matches each reference
number to an EndNote record number.  The analyze/prepare paths never call an
LLM, Word, or EndNote.  action="native" additionally uses the separate
Windows-only Word COM + EndNote CWYW runner to create real EndNote fields.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sqlite3
import sys
import unicodedata
import zipfile
from copy import deepcopy
from datetime import datetime, timezone
from pathlib import Path
from types import SimpleNamespace
from typing import Any, Iterable

from docx import Document
from docx.text.paragraph import Paragraph
from lxml import etree


# When this file is executed directly by the Host, its module name is
# "__main__".  The lazy native import below imports "endnote_helper"; alias the
# running module first so both names share the same HelperError class and
# constants instead of loading a second module instance.
if __name__ == "__main__":
    sys.modules.setdefault("endnote_helper", sys.modules[__name__])


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
TOOL_VERSION = "0.1.0"
SCHEMA_VERSION = 1


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


W_P = w("p")
W_R = w("r")
W_T = w("t")
W_RPR = w("rPr")
W_FLDCHAR = w("fldChar")
W_FLDCHARTYPE = w("fldCharType")
W_INSTR = w("instrText")


HEADING_RE = re.compile(
    r"^\s*(?:(?:\d+(?:\.\d+)*)[.)]?\s+)?"
    r"(?:references?|bibliography|works cited|literature cited|参考文献|引用文献|参考书目)"
    r"\s*[:：]?\s*$",
    re.IGNORECASE,
)
REF_ENTRY_RE = re.compile(r"^\s*\[(\d+)\]\s*(.*)$", re.DOTALL)
CITE_RE = re.compile(r"\[\s*(\d+(?:\s*[,;–—\-]\s*\d+)*)\s*\]")
YEAR_TOKEN_RE = re.compile(r"(?:19|20)\d{2}[a-z]?")
AUTHOR_YEAR_PAREN_RE = re.compile(r"[（(]([^（）()\n]{2,500})[)）]")
AUTHOR_YEAR_PAREN_YEAR_RE = re.compile(r"[（(]\s*[^（）()\n]*?(?:19|20)\d{2}[a-z]?[^（）()\n]*?[)）]")
DOI_RE = re.compile(r"10\.\d{4,9}/[^\s<>\"']+", re.IGNORECASE)
ENDNOTE_PREFIX = "ADDIN EN.CITE"
EN_DOTTED_DATA_PREFIX = "ADDIN EN.CITE.DATA"
TEMP_CITE_RE = re.compile(r"\{[^{}]*#\d+[^{}]*\}")
SUPERSCRIPT_PLAIN_CITE_RE = re.compile(r"^\s*(\d+(?:\s*[,;–—\-]\s*\d+)*)\s*$")


class HelperError(RuntimeError):
    """A user-facing deterministic parsing or preparation failure."""


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def iso_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def _iter_paragraphs(doc: Any, *, include_textboxes: bool = False) -> list[dict[str, Any]]:
    """Return body paragraphs, table cells and captions in reading order.

    Text boxes are outside the default paper scope; callers that only need to
    warn about them may opt in with ``include_textboxes=True``.
    """
    elements = [
        el
        for el in doc.element.body.iter(W_P)
        if include_textboxes
        or not any(etree.QName(ancestor).localname == "txbxContent" for ancestor in el.iterancestors())
    ]
    return [
        {"index": i, "element": el, "paragraph": Paragraph(el, doc._body)}
        for i, el in enumerate(elements)
    ]


def _note_paragraphs(doc: Any, start_index: int) -> list[dict[str, Any]]:
    """Return real Word footnote/endnote paragraphs in package order."""
    result: list[dict[str, Any]] = []
    try:
        parts = doc.part.package.parts
    except Exception:
        return result
    for part in parts:
        part_name = str(part.partname)
        if part_name not in ("/word/footnotes.xml", "/word/endnotes.xml"):
            continue
        try:
            root = etree.fromstring(part.blob)
        except Exception:
            continue
        for note in root:
            note_kind = etree.QName(note).localname
            if note_kind not in ("footnote", "endnote"):
                continue
            try:
                note_id = int(note.get(w("id")))
            except (TypeError, ValueError):
                continue
            if note_id <= 0:
                continue
            for p_el in note.iter(W_P):
                text = "".join(node.text or "" for node in p_el.iter(W_T))
                if not text.strip():
                    continue
                result.append(
                    {
                        "index": start_index + len(result),
                        "element": p_el,
                        "paragraph": SimpleNamespace(text=text),
                        "note_id": note_id,
                        "note_kind": note_kind,
                    }
                )
    return result


def _is_superscript_text_node(node: etree._Element) -> bool:
    for ancestor in node.iterancestors():
        if etree.QName(ancestor).localname != "r":
            continue
        for child in ancestor:
            if etree.QName(child).localname != "rPr":
                continue
            for prop in child:
                if etree.QName(prop).localname != "vertAlign":
                    continue
                for key, value in prop.attrib.items():
                    if etree.QName(key).localname == "val":
                        return (value or "").lower() == "superscript"
        return False
    return False


def _field_segments(p_el: etree._Element) -> list[dict[str, Any]]:
    """Return ordered visible-text and top-level EndNote-field segments.

    A top-level EndNote field is kept as one segment even when its instruction
    contains a nested ADDIN EN.CITE.DATA field.  Non-EndNote fields (hyperlinks,
    bookmarks, etc.) are flattened to their visible result text so numeric
    citations inside their result can still be found.
    """
    segments: list[dict[str, Any]] = []
    text_buffer: list[tuple[str, bool]] = []
    stack: list[dict[str, Any]] = []

    def flush_text() -> None:
        if text_buffer:
            value = "".join(part for part, _ in text_buffer)
            if value:
                segment: dict[str, Any] = {"kind": "text", "text": value}
                superscript_ranges: list[list[int]] = []
                cursor = 0
                start: int | None = None
                for part, superscript in text_buffer:
                    length = len(part)
                    if length and superscript and start is None:
                        start = cursor
                    elif length and not superscript and start is not None:
                        superscript_ranges.append([start, cursor])
                        start = None
                    cursor += length
                if start is not None:
                    superscript_ranges.append([start, cursor])
                if superscript_ranges:
                    segment["superscript_ranges"] = superscript_ranges
                segments.append(segment)
            text_buffer.clear()

    for el in p_el.iter():
        tag = etree.QName(el).localname
        if tag == "fldChar":
            kind = el.get(W_FLDCHARTYPE)
            if kind == "begin":
                if not stack:
                    flush_text()
                stack.append(
                    {
                        "instr": [],
                        "all_instr": [],
                        "result": [],
                        "state": "instr",
                    }
                )
            elif kind == "separate" and stack:
                stack[-1]["state"] = "result"
            elif kind == "end" and stack:
                finished = stack.pop()
                instruction = "".join(finished["instr"])
                all_instruction = "".join(finished["all_instr"])
                result = "".join(finished["result"])
                if stack:
                    parent = stack[-1]
                    parent["all_instr"].append(all_instruction)
                    # A nested field's displayed result is part of its visible
                    # parent result when the parent is already in result mode.
                    if parent["state"] == "result":
                        parent["result"].append(result)
                elif instruction.strip().startswith(ENDNOTE_PREFIX):
                    segments.append(
                        {
                            "kind": "endnote_field",
                            "instruction": instruction.strip(),
                            "all_instruction": all_instruction,
                            "result_text": result,
                        }
                    )
                else:
                    text_buffer.append((result, False))
        elif tag == "instrText" and stack:
            fragment = el.text or ""
            stack[-1]["instr"].append(fragment)
            stack[-1]["all_instr"].append(fragment)
        elif tag == "t":
            if stack:
                if stack[-1]["state"] == "result":
                    stack[-1]["result"].append(el.text or "")
            else:
                text_buffer.append((el.text or "", _is_superscript_text_node(el)))
        elif tag in ("tab", "br", "cr") and not stack:
            text_buffer.append(("\t" if tag == "tab" else "\n", False))
    flush_text()
    return segments


def expand_citation_numbers(label: str) -> list[int] | None:
    """Expand a numeric bracket label such as [1, 3-5] into integers."""
    match = CITE_RE.fullmatch(label.strip())
    if match is None:
        return None
    numbers: list[int] = []
    for part in re.split(r"[,;]", match.group(1)):
        part = part.strip()
        if re.fullmatch(r"\d+", part):
            numbers.append(int(part))
            continue
        ranged = re.fullmatch(r"(\d+)\s*[-–—]\s*(\d+)", part)
        if ranged is None:
            return None
        start, end = int(ranged.group(1)), int(ranged.group(2))
        if start > end:
            start, end = end, start
        if end - start > 500:
            return None
        numbers.extend(range(start, end + 1))
    return list(dict.fromkeys(numbers))


def _normalize_heading(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def _entries_after(infos: list[dict[str, Any]], start: int) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []
    j = start
    while j < len(infos):
        text = infos[j]["paragraph"].text.strip()
        if not text:
            k = j
            while k < len(infos) and not infos[k]["paragraph"].text.strip():
                k += 1
            if k < len(infos) and REF_ENTRY_RE.match(infos[k]["paragraph"].text.strip()):
                j = k
                continue
            break
        match = REF_ENTRY_RE.match(text)
        if match is None or not match.group(2).strip():
            break
        entries.append(
            {
                "paragraph_index": j,
                "number": int(match.group(1)),
                "raw": text,
                "body": match.group(2).strip(),
            }
        )
        j += 1
    return entries


_REFERENCE_END_RE = re.compile(
    r"^\s*(?:\d+(?:\.\d+)*[.)]?\s+)?(?:acknowledg(?:e)?ments?|funding|financial support|"
    r"author contributions?|conflicts? of interest|competing interests?|data availability|"
    r"ethics(?: statement)?|appendix|appendices|supplementary|supporting information|"
    r"参考文献|致谢|基金|资助|作者贡献|利益冲突|数据可用性|附录|补充材料)",
    re.IGNORECASE,
)


def _unnumbered_entries_after(infos: list[dict[str, Any]], start: int) -> list[dict[str, Any]]:
    """Read an author-year bibliography whose entries carry no [n] labels.

    The caller only uses this when no numbered list was found.  Entries are
    kept in document order and receive an internal 1-based sequence number;
    those internal numbers are never shown to the user or written to Word.
    """
    entries: list[dict[str, Any]] = []
    for j in range(start + 1, len(infos)):
        text = infos[j]["paragraph"].text.strip()
        if not text:
            continue
        if _REFERENCE_END_RE.match(text):
            break
        if REF_ENTRY_RE.match(text):
            # A numbered entry here would have been picked up by the normal
            # path.  Stop rather than mixing the two layouts.
            break
        entries.append(
            {
                "paragraph_index": j,
                "number": len(entries) + 1,
                "raw": text,
                "body": text,
                "unnumbered": True,
            }
        )
    return entries


def find_reference_section(infos: list[dict[str, Any]]) -> dict[str, Any] | None:
    """Find the numbered reference list and its heading."""
    candidates: list[dict[str, Any]] = []
    for i, info in enumerate(infos):
        heading = _normalize_heading(info["paragraph"].text)
        if HEADING_RE.fullmatch(heading):
            entries = _entries_after(infos, i + 1)
            if entries:
                candidates.append(
                    {
                        "heading_index": i,
                        "heading": heading,
                        "entries": entries,
                    }
                )
    if candidates:
        chosen = max(candidates, key=lambda c: (len(c["entries"]), c["heading_index"]))
        chosen.setdefault("layout", "numbered")
        return chosen

    # No recognized heading: use the longest run of consecutive numbered
    # entries. This is deliberately only a fallback, and the report notes it.
    best: list[dict[str, Any]] = []
    current: list[dict[str, Any]] = []
    for i, info in enumerate(infos):
        text = info["paragraph"].text.strip()
        match = REF_ENTRY_RE.match(text)
        if match is not None and match.group(2).strip():
            current.append(
                {
                    "paragraph_index": i,
                    "number": int(match.group(1)),
                    "raw": text,
                    "body": match.group(2).strip(),
                }
            )
        elif text and current:
            if len(current) > len(best):
                best = current
            current = []
    if len(current) > len(best):
        best = current
    if len(best) >= 3:
        return {
            "heading_index": None,
            "heading": None,
            "entries": best,
            "fallback_detection": True,
            "layout": "numbered",
        }
    # Author-year / APA-like references have no [n] labels.  Accept them only
    # under an explicit References heading so ordinary prose is never mistaken
    # for a bibliography.
    unnumbered_candidates: list[dict[str, Any]] = []
    for i, info in enumerate(infos):
        heading = _normalize_heading(info["paragraph"].text)
        if not HEADING_RE.fullmatch(heading):
            continue
        entries = _unnumbered_entries_after(infos, i)
        if entries:
            unnumbered_candidates.append(
                {
                    "heading_index": i,
                    "heading": heading,
                    "entries": entries,
                    "unnumbered": True,
                    "fallback_detection": False,
                    "layout": "unnumbered",
                }
            )
    if unnumbered_candidates:
        return max(unnumbered_candidates, key=lambda c: (len(c["entries"]), c["heading_index"]))
    return None


def _fold_for_match(text: str) -> str:
    replacements = str.maketrans(
        {"æ": "ae", "Æ": "ae", "œ": "oe", "Œ": "oe", "ø": "o", "Ø": "o", "ß": "ss", "ł": "l", "Ł": "l", "đ": "d", "Đ": "d"}
    )
    value = text.translate(replacements)
    value = unicodedata.normalize("NFKD", value).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]+", " ", value.casefold()).strip()


def _name_tokens(text: str) -> list[str]:
    return [token for token in _fold_for_match(text).split() if token]


def _strip_trailing_initials(text: str) -> str:
    parts = text.split()
    while len(parts) > 1 and re.fullmatch(r"[A-Z]{1,4}\.?", parts[-1]):
        parts.pop()
    return " ".join(parts)


def parse_reference_first_author(body: str) -> str:
    """Extract the first author's displayed name from a numbered reference.

    The prototype targets Vancouver-like lists where the first author starts
    "Surname Initials". Returns an empty string when no safe guess is possible.
    """
    head = re.split(r"\.\s", body, maxsplit=1)[0]
    first = head.split(",", 1)[0].strip()
    if not first or len(first) > 80:
        return ""
    return _strip_trailing_initials(first)


def normalize_doi(value: str) -> str:
    text = value.strip()
    text = re.sub(r"^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)", "", text, flags=re.IGNORECASE)
    return text.strip().rstrip(".,;:)]}>").casefold()


def extract_dois(text: str) -> list[str]:
    found: list[str] = []
    for match in DOI_RE.finditer(text):
        doi = normalize_doi(match.group(0))
        if doi and doi not in found:
            found.append(doi)
    return found


def _record_first_author(author: str) -> dict[str, str]:
    authors = [item.strip() for item in (author or "").splitlines() if item.strip()]
    if not authors:
        return {"surname": "", "given": "", "display": "", "authors": []}
    first = authors[0]
    if "," in first:
        surname, given = [part.strip() for part in first.split(",", 1)]
    else:
        surname, given = first, ""
    return {"surname": surname, "given": given, "display": first, "authors": authors}


def find_sdb_path(value: str | Path) -> Path:
    raw = Path(value).expanduser()
    if raw.is_file():
        if raw.name.casefold() == "sdb.eni":
            return raw
        if raw.suffix.casefold() == ".enl":
            candidate = raw.with_suffix(".Data") / "sdb" / "sdb.eni"
            if candidate.is_file():
                return candidate
            raise HelperError(f"找不到库数据库：{candidate}")
        raise HelperError(f"不支持的库路径：{raw}")
    if raw.is_dir():
        candidates: list[Path] = []
        if raw.name.casefold().endswith(".data"):
            candidates.append(raw / "sdb" / "sdb.eni")
        candidates.extend(raw.glob("*.Data/sdb/sdb.eni"))
        candidates.append(raw / "sdb" / "sdb.eni")
        for candidate in candidates:
            if candidate.is_file():
                return candidate
        raise HelperError(f"目录中没有 .Data/sdb/sdb.eni：{raw}")
    raise HelperError(f"库路径不存在：{raw}")


def read_library(sdb_path: str | Path) -> list[dict[str, Any]]:
    path = Path(sdb_path).resolve()
    conn = sqlite3.connect(path.as_uri() + "?mode=ro", uri=True)
    try:
        ddl = conn.execute("SELECT sql FROM sqlite_master WHERE sql IS NOT NULL").fetchall()
        collations = sorted(
            {
                match.group(1)
                for (statement,) in ddl
                if statement
                for match in re.finditer(r"COLLATE\s+[\[\]\"`]?([A-Za-z0-9_]+)", statement, re.IGNORECASE)
            }
        )
        for collation in collations:
            # Only equality/ordering on read-only lookups is needed. Binary
            # ordering is sufficient for the fields read by this prototype.
            conn.create_collation(collation, lambda a, b: (a > b) - (a < b))
        rows = conn.execute(
            """
            SELECT id, trash_state, reference_type, author, year, title,
                   secondary_title, volume, number, pages,
                   electronic_resource_number, url
              FROM refs
             WHERE trash_state = 0
             ORDER BY id
            """
        ).fetchall()
    finally:
        conn.close()

    records: list[dict[str, Any]] = []
    for row in rows:
        (
            rec_id,
            trash_state,
            reference_type,
            author,
            year,
            title,
            journal,
            volume,
            issue,
            pages,
            er_number,
            url,
        ) = row
        first_author = _record_first_author(author or "")
        doi_candidates = extract_dois(str(er_number or ""))
        if not doi_candidates:
            doi_candidates = extract_dois(str(url or ""))
        records.append(
            {
                "rec_number": int(rec_id),
                "trash_state": trash_state,
                "reference_type": reference_type,
                "title": (title or "").strip(),
                "year": str(year or "").strip(),
                "journal": (journal or "").strip(),
                "volume": str(volume or "").strip(),
                "issue": str(issue or "").strip(),
                "pages": str(pages or "").strip(),
                "doi": doi_candidates[0] if doi_candidates else "",
                "url": (url or "").strip(),
                "first_author": first_author,
                "authors": first_author["authors"],
            }
        )
    return records


STOPWORDS = {
    "a",
    "an",
    "and",
    "are",
    "as",
    "at",
    "by",
    "for",
    "from",
    "in",
    "into",
    "is",
    "of",
    "on",
    "or",
    "the",
    "their",
    "to",
    "using",
    "via",
    "with",
}


def _tokens(text: str) -> list[str]:
    return [token for token in re.findall(r"[a-z0-9]+", _fold_for_match(text)) if token not in STOPWORDS and len(token) > 1]


def _title_coverage(title: str, raw_reference: str) -> float:
    title_tokens = set(_tokens(title))
    if not title_tokens:
        return 0.0
    raw_tokens = set(_tokens(raw_reference))
    return len(title_tokens & raw_tokens) / len(title_tokens)


def match_references(
    references: list[dict[str, Any]], records: list[dict[str, Any]]
) -> dict[str, Any]:
    by_doi: dict[str, list[dict[str, Any]]] = {}
    for record in records:
        if record["doi"]:
            by_doi.setdefault(record["doi"], []).append(record)
    by_id = {record["rec_number"]: record for record in records}

    matches: dict[int, dict[str, Any]] = {}
    for ref in references:
        ref_dois = ref["dois"]
        candidates: list[dict[str, Any]] = []
        for doi in ref_dois:
            candidates.extend(by_doi.get(doi, []))
        candidates = list({record["rec_number"]: record for record in candidates}.values())
        match: dict[str, Any] | None = None
        method = ""
        score = 0.0
        if len(candidates) == 1:
            match = candidates[0]
            method = "doi"
            score = 1.0
        elif len(candidates) > 1:
            # A duplicate DOI is rare; choose the best title match but flag it.
            ranked = sorted(
                (
                    (1.0, _title_coverage(rec["title"], ref["raw"]), rec)
                    for rec in candidates
                ),
                key=lambda item: item[1],
                reverse=True,
            )
            match = ranked[0][2]
            method = "doi-ambiguous"
            score = ranked[0][1]

        if match is None:
            ranked: list[tuple[float, dict[str, Any]]] = []
            for rec in records:
                coverage = _title_coverage(rec["title"], ref["raw"])
                year_match = bool(rec["year"]) and rec["year"] in ref["body"]
                surname = _fold_for_match(rec["first_author"]["surname"])
                raw_fold = _fold_for_match(ref["body"])
                author_match = bool(surname) and surname in raw_fold
                if coverage < 0.70 or not (year_match or author_match):
                    continue
                ranked.append((coverage + (0.05 if year_match else 0) + (0.05 if author_match else 0), rec))
            ranked.sort(key=lambda item: item[0], reverse=True)
            if ranked:
                match = ranked[0][1]
                method = "metadata"
                score = ranked[0][0]
        quality: dict[str, Any] = {}
        if match is not None:
            ref_surname_fold = _fold_for_match(ref.get("first_author", ""))
            rec_surname_fold = _fold_for_match(match["first_author"]["surname"])
            if ref_surname_fold and rec_surname_fold and ref_surname_fold != rec_surname_fold:
                quality["first_author_mismatch"] = {
                    "reference_first_author": ref.get("first_author", ""),
                    "library_first_author": match["first_author"]["display"],
                }
        matches[ref["number"]] = {
            "rec_number": match["rec_number"] if match else None,
            "method": method if match else "none",
            "score": round(score, 3),
            "record": match,
            "quality": quality,
        }
    return {"matches": matches, "by_id": by_id}


def reference_first_author_mismatches(references: list[dict[str, Any]], matches: dict[int, dict[str, Any]]) -> list[dict[str, Any]]:
    mismatches: list[dict[str, Any]] = []
    for ref in references:
        quality = matches.get(ref["number"], {}).get("quality") or {}
        if "first_author_mismatch" in quality:
            mismatches.append(
                {
                    "reference_number": ref["number"],
                    "rec_number": matches[ref["number"]]["rec_number"],
                    **quality["first_author_mismatch"],
                }
            )
    return mismatches


def _scan_citations(
    infos: list[dict[str, Any]],
    entry_paragraph_ids: set[int],
    *,
    references_by_number: dict[int, dict[str, Any]] | None = None,
    matches: dict[int, dict[str, Any]] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], dict[str, int]]:
    groups: list[dict[str, Any]] = []
    anomalies: list[dict[str, Any]] = []
    field_counts = {
        "top_level_endnote_fields": 0,
        "nested_endnote_data_fields": 0,
        "fields_with_record_data": 0,
        "fields_without_record_data": 0,
        "empty_fields": 0,
        "fields_with_result_labels": 0,
        "fields_with_unsupported_result": 0,
        "orphan_data_fields": 0,
    }

    def record_numbers_from_instruction(instruction: str) -> list[int]:
        values = [
            int(value)
            for value in re.findall(r"<(?:RecNum|rec-number)>(\d+)</(?:RecNum|rec-number)>", instruction)
        ]
        return list(dict.fromkeys(values))

    for info in infos:
        p_index = info["index"]
        if id(info["element"]) in entry_paragraph_ids:
            continue
        paragraph_text = info["paragraph"].text.strip()
        for segment in _field_segments(info["element"]):
            if segment["kind"] == "text":
                plain: list[tuple[int, str, list[int], str]] = []
                for match in CITE_RE.finditer(segment["text"]):
                    label = match.group(0).strip()
                    numbers = expand_citation_numbers(label)
                    if numbers is None:
                        continue
                    plain.append((match.start(), label, numbers, "numeric"))
                if references_by_number and matches is not None:
                    for match in AUTHOR_YEAR_PAREN_RE.finditer(segment["text"]):
                        label = match.group(0)
                        numbers = resolve_author_year_parenthetical(label, references_by_number, matches)
                        if numbers:
                            plain.append((match.start(), label, numbers, "author-year"))
                for range_start, range_end in segment.get("superscript_ranges", []):
                    label = segment["text"][range_start:range_end].strip()
                    if CITE_RE.fullmatch(label):
                        continue
                    match = SUPERSCRIPT_PLAIN_CITE_RE.fullmatch(label)
                    if match is None:
                        continue
                    numbers = expand_citation_numbers("[" + match.group(1) + "]")
                    if numbers:
                        plain.append((range_start, label, numbers, "superscript"))
                for _, label, numbers, citation_format in sorted(plain, key=lambda item: item[0]):
                    group = {
                        "kind": "plain",
                        "label": label,
                        "numbers": numbers,
                        "paragraph_index": p_index,
                        "paragraph_excerpt": paragraph_text[:300],
                        "old_record_numbers": [],
                        "has_nested_data": False,
                    }
                    if citation_format != "numeric":
                        group["citation_format"] = citation_format
                    groups.append(
                        group
                    )
                continue

            instruction = segment["instruction"].strip()
            all_instruction = segment["all_instruction"]
            result = segment["result_text"].strip()
            if instruction.startswith(EN_DOTTED_DATA_PREFIX):
                field_counts["orphan_data_fields"] += 1
                anomalies.append(
                    {
                        "kind": "orphan_data_field",
                        "paragraph_index": p_index,
                        "excerpt": paragraph_text[:300],
                        "detail": "顶层 ADDIN EN.CITE.DATA 字段没有所属的引文域。",
                    }
                )
                continue
            field_counts["top_level_endnote_fields"] += 1
            has_nested_data = EN_DOTTED_DATA_PREFIX in all_instruction
            if has_nested_data:
                field_counts["nested_endnote_data_fields"] += 1
            old_numbers = record_numbers_from_instruction(all_instruction)
            if old_numbers:
                field_counts["fields_with_record_data"] += 1
            if not result:
                field_counts["empty_fields"] += 1
                anomalies.append(
                    {
                        "kind": "empty_citation_field",
                        "paragraph_index": p_index,
                        "excerpt": paragraph_text[:300],
                        "old_record_numbers": old_numbers,
                        "detail": "EndNote 引文域没有可见结果或记录数据。",
                    }
                )
                continue
            numbers = expand_citation_numbers(result)
            if numbers is None:
                field_counts["fields_with_unsupported_result"] += 1
                anomalies.append(
                    {
                        "kind": "unsupported_citation_result",
                        "paragraph_index": p_index,
                        "excerpt": paragraph_text[:300],
                        "old_record_numbers": old_numbers,
                        "result": result[:160],
                        "detail": "引文域的结果不是本原型支持的数字方括号格式。",
                    }
                )
                continue
            field_counts["fields_with_result_labels"] += 1
            if not old_numbers:
                field_counts["fields_without_record_data"] += 1
            groups.append(
                {
                    "kind": "endnote_field",
                    "label": result,
                    "numbers": numbers,
                    "paragraph_index": p_index,
                    "paragraph_excerpt": paragraph_text[:300],
                    "old_record_numbers": old_numbers,
                    "has_nested_data": has_nested_data,
                }
            )
    return groups, anomalies, field_counts


def build_temp_citation(
    numbers: list[int],
    references_by_number: dict[int, dict[str, Any]],
    matches: dict[int, dict[str, Any]],
) -> str | None:
    clues: list[str] = []
    seen_record_numbers: set[int] = set()
    for number in numbers:
        match = matches.get(number)
        if match is None or match["rec_number"] is None or match["record"] is None:
            return None
        record_number = match["rec_number"]
        if record_number in seen_record_numbers:
            continue
        seen_record_numbers.add(record_number)
        record = match["record"]
        surname = record["first_author"]["surname"].strip()
        surname = surname.replace("{", "").replace("}", "").replace(";", " ").strip()
        if not surname:
            surname = (references_by_number.get(number, {}).get("first_author") or "").strip()
        year = (record.get("year") or "").strip()
        if not year:
            year = "n.d."
        clues.append(f"{surname}, {year} #{record_number}")
    if not clues:
        return None
    return "{" + "; ".join(clues) + "}"


def resolve_author_year_parenthetical(
    label: str,
    references_by_number: dict[int, dict[str, Any]],
    matches: dict[int, dict[str, Any]],
) -> list[int] | None:
    """Resolve a parenthetical author-year group to internal reference numbers.

    Examples: ``(Fei et al., 2025)``, ``(Fei & Wang, 2025; Lee, 2023)``.
    Resolution requires a matching first-author surname and year from the
    matched reference list; ambiguous or unknown parts return None so the
    original text is left untouched rather than guessed.
    """
    text = (label or "").strip()
    if len(text) < 4 or text[0] not in "(（" or text[-1] not in ")）":
        return None
    parts = [part.strip() for part in re.split(r"[;；]", text[1:-1]) if part.strip()]
    if not parts:
        return None
    numbers: list[int] = []
    for part in parts:
        cleaned = re.sub(r"^(?:e\.g\.|i\.e\.|see(?:\s+also)?|cf\.?)\s*,?\s*", "", part, flags=re.IGNORECASE)
        cleaned = cleaned.strip(" ,，")
        years = list(YEAR_TOKEN_RE.finditer(cleaned))
        if not years:
            return None
        author_text = cleaned[: years[0].start()].strip(" ,，;")
        author_words = set(_fold_for_match(author_text).split())
        if not author_words:
            return None
        for year_match in years:
            year = year_match.group(0)[:4]
            candidates: list[dict[str, Any]] = []
            for reference in references_by_number.values():
                match = matches.get(reference["number"])
                record = match.get("record") if match else None
                if not record or str(record.get("year") or "")[:4] != year:
                    continue
                surname_words = _fold_for_match(record["first_author"].get("surname") or "").split()
                if surname_words and all(word in author_words for word in surname_words):
                    candidates.append(reference)
            # A same-author/same-year collision is left for a human instead of
            # silently picking the first record.
            if len(candidates) != 1:
                return None
            numbers.append(candidates[0]["number"])
    return list(dict.fromkeys(numbers)) or None


def analyze_document(
    document_path: str | Path, library_path: str | Path
) -> tuple[dict[str, Any], dict[str, Any]]:
    source = Path(document_path).expanduser().resolve()
    if not source.is_file():
        raise HelperError(f"论文文件不存在：{source}")
    library_arg = Path(library_path).expanduser().resolve()
    sdb_path = find_sdb_path(library_arg)
    records = read_library(sdb_path)
    doc = Document(source)
    infos = _iter_paragraphs(doc)
    reference_section = find_reference_section(infos)
    if reference_section is None:
        raise HelperError("没有找到可识别的参考文献表（支持 [n] 编号表，或 References/参考文献 标题下的无编号作者-年份表）。")
    entries = reference_section["entries"]
    entry_ids = {id(infos[entry["paragraph_index"]]["element"]) for entry in entries}

    ref_numbers = [entry["number"] for entry in entries]
    references: list[dict[str, Any]] = []
    for entry in entries:
        dois = extract_dois(entry["body"])
        references.append(
            {
                "number": entry["number"],
                "raw": entry["raw"],
                "body": entry["body"],
                "dois": dois,
                "doi": dois[0] if dois else "",
                "first_author": parse_reference_first_author(entry["body"]),
                "paragraph_index": entry["paragraph_index"],
            }
        )
    references_by_number = {ref["number"]: ref for ref in references}

    matching = match_references(references, records)
    matches = matching["matches"]
    for ref in references:
        match = matches[ref["number"]]
        ref["rec_number"] = match["rec_number"]
        ref["match_method"] = match["method"]
        ref["match_score"] = match["score"]
        ref["record_title"] = match["record"]["title"] if match["record"] else None
        ref["record_year"] = match["record"]["year"] if match["record"] else None

    references_by_number = {ref["number"]: ref for ref in references}
    groups, anomalies, field_counts = _scan_citations(
        infos, entry_ids, references_by_number=references_by_number, matches=matches
    )
    note_infos = _note_paragraphs(doc, len(infos))
    if note_infos:
        note_groups, note_anomalies, note_counts = _scan_citations(
            note_infos, set(), references_by_number=references_by_number, matches=matches
        )
        notes_by_index = {info["index"]: info for info in note_infos}
        for group in note_groups:
            note_info = notes_by_index[group["paragraph_index"]]
            group["scope"] = note_info["note_kind"]
            group["note_id"] = note_info["note_id"]
        groups.extend(note_groups)
        anomalies.extend(note_anomalies)
        for key, value in note_counts.items():
            field_counts[key] = field_counts.get(key, 0) + value
    footnote_citation_groups = sum(1 for group in groups if group.get("scope") == "footnote")
    endnote_citation_groups = sum(1 for group in groups if group.get("scope") == "endnote")
    for index, group in enumerate(groups, start=1):
        group["index"] = index
        group["rec_numbers"] = [
            matches[number]["rec_number"] if number in matches else None
            for number in group["numbers"]
        ]
        group["temp_citation"] = build_temp_citation(group["numbers"], references_by_number, matches)
        if group["kind"] == "endnote_field":
            expected = sorted(number for number in group["rec_numbers"] if number is not None)
            old = sorted(group["old_record_numbers"])
            if any(number is None for number in group["rec_numbers"]):
                group["field_status"] = "unresolved"
            elif not old:
                group["field_status"] = "incomplete"
            elif old == expected:
                group["field_status"] = "current"
            else:
                group["field_status"] = "stale"
        else:
            group["field_status"] = "plain"

    cited_numbers = sorted({number for group in groups for number in group["numbers"]})
    invalid_citation_numbers = [number for number in cited_numbers if number not in references_by_number]
    unused_reference_numbers = sorted(set(ref_numbers) - set(cited_numbers))
    counted_refs = sorted(set(ref_numbers))
    missing_reference_numbers = [
        number for number in range(1, max(ref_numbers) + 1) if number not in set(ref_numbers)
    ] if ref_numbers else []
    field_status_counts: dict[str, int] = {}
    for group in groups:
        status = group["field_status"]
        field_status_counts[status] = field_status_counts.get(status, 0) + 1

    issues: list[dict[str, Any]] = []
    if reference_section.get("fallback_detection"):
        issues.append({"severity": "warning", "code": "reference_heading_missing", "message": "未找到 References/参考文献 标题，使用最长的 [n] 连续段作为参考文献表。"})
    if reference_section.get("layout") == "unnumbered":
        issues.append({"severity": "warning", "code": "unnumbered_reference_list", "message": "检测到无编号参考文献表；按文档顺序分配内部编号，仅用于映射正文作者-年份引文。"})
    if len(ref_numbers) != len(set(ref_numbers)):
        issues.append({"severity": "error", "code": "duplicate_reference_numbers", "message": "参考文献编号有重复。"})
    if missing_reference_numbers:
        issues.append({"severity": "warning", "code": "reference_number_gaps", "message": f"参考文献编号不连续，缺少：{missing_reference_numbers[:20]}"})
    if invalid_citation_numbers:
        issues.append({"severity": "error", "code": "citation_number_missing", "message": f"正文引用了参考文献表中不存在的编号：{invalid_citation_numbers}"})
    if any(ref["rec_number"] is None for ref in references):
        unmatched = [ref["number"] for ref in references if ref["rec_number"] is None]
        issues.append({"severity": "error", "code": "reference_unmatched", "message": f"{len(unmatched)} 条参考文献无法匹配到库记录：{unmatched[:20]}"})
    if any(group["temp_citation"] is None for group in groups):
        issues.append({"severity": "error", "code": "citation_unresolved", "message": "存在无法生成 EndNote 临时引文的正文引文。"})
    if field_counts["fields_with_unsupported_result"]:
        issues.append({"severity": "warning", "code": "unsupported_field_result", "message": f"{field_counts['fields_with_unsupported_result']} 个 EndNote 引文域的结果不是数字方括号格式，预览不会自动处理它们。"})
    if field_counts["orphan_data_fields"]:
        issues.append({"severity": "warning", "code": "orphan_data_fields", "message": f"发现 {field_counts['orphan_data_fields']} 个顶层 ADDIN EN.CITE.DATA 字段。"})
    if field_counts["empty_fields"]:
        issues.append({"severity": "warning", "code": "empty_citation_fields", "message": f"发现 {field_counts['empty_fields']} 个没有结果的 EndNote 引文域，预览会移除它们。"})
    stale_count = field_status_counts.get("stale", 0)
    incomplete_count = field_status_counts.get("incomplete", 0)
    if stale_count:
        issues.append({"severity": "error", "code": "stale_citation_fields", "message": f"{stale_count} 个已有 EndNote 引文域的记录号与当前库不匹配。"})
    if incomplete_count:
        issues.append({"severity": "error", "code": "incomplete_citation_fields", "message": f"{incomplete_count} 个已有 EndNote 引文域缺少记录数据。"})
    if unused_reference_numbers:
        issues.append({"severity": "warning", "code": "uncited_references", "message": f"有 {len(unused_reference_numbers)} 条参考文献未在正文引用：{unused_reference_numbers[:20]}"})

    # Default scope is conventional body text, tables and captions.  Text
    # boxes are excluded above; inspect the skipped paragraphs just to warn the
    # user if citation-like content is present. Footnotes/endnotes are also
    # outside this analyzer.
    textbox_citation_clues = 0
    for info in _iter_paragraphs(doc, include_textboxes=True):
        if not any(etree.QName(ancestor).localname == "txbxContent" for ancestor in info["element"].iterancestors()):
            continue
        for segment in _field_segments(info["element"]):
            if segment["kind"] == "endnote_field":
                textbox_citation_clues += 1
            else:
                textbox_citation_clues += len(CITE_RE.findall(segment["text"]))
    if textbox_citation_clues:
        issues.append(
            {
                "severity": "warning",
                "code": "textbox_citations_in_scope",
                "message": f"发现 {textbox_citation_clues} 处类似引文的内容位于文本框中；文本框不在默认范围，本版本已跳过它们。",
            }
        )
    footnote_parts: list[str] = []
    try:
        with zipfile.ZipFile(source) as archive:
            for part_name in ("word/footnotes.xml", "word/endnotes.xml"):
                if part_name not in archive.namelist():
                    continue
                payload = archive.read(part_name)
                if b"ADDIN EN.CITE" in payload or re.search(rb"\[\s*\d+(?:\s*[ ,\-]\s*\d+)*\s*\]", payload):
                    footnote_parts.append(part_name)
    except Exception:
        pass
    author_mismatches = reference_first_author_mismatches(references, matches)
    if author_mismatches:
        issues.append(
            {
                "severity": "warning",
                "code": "library_first_author_mismatch",
                "message": f"{len(author_mismatches)} 条库记录的第一作者与参考文献表不一致，EndNote 的书目输出可能需要核对。",
            }
        )

    summary = {
        "citation_groups": len(groups),
        "cited_unique_references": len(cited_numbers),
        "references": len(references),
        "library_active_records": len(records),
        "matched_references": sum(1 for ref in references if ref["rec_number"] is not None),
        "plain_citation_groups": sum(1 for group in groups if group["kind"] == "plain"),
        "existing_endnote_citation_fields": field_counts["fields_with_result_labels"] + field_counts["empty_fields"],
        "existing_labeled_fields": field_counts["fields_with_result_labels"],
        "existing_empty_fields": field_counts["empty_fields"],
        "fields_with_record_data": field_counts["fields_with_record_data"],
        "fields_without_record_data": field_counts["fields_without_record_data"],
        "fields_current": field_status_counts.get("current", 0),
        "fields_stale": stale_count,
        "fields_incomplete": incomplete_count,
        "library_first_author_mismatches": len(author_mismatches),
    }

    analysis: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "tool_version": TOOL_VERSION,
        "generated_at": iso_now(),
        "document": {
            "path": str(source),
            "sha256": sha256_file(source),
            "paragraphs": len(infos),
        },
        "library": {
            "argument": str(library_arg),
            "sdb_path": str(sdb_path),
            "sdb_sha256": sha256_file(sdb_path),
            "active_records": len(records),
        },
        "reference_section": {
            "heading": reference_section["heading"],
            "heading_paragraph_index": reference_section["heading_index"],
            "fallback_detection": bool(reference_section.get("fallback_detection")),
            "layout": reference_section.get("layout", "numbered"),
            "unnumbered": bool(reference_section.get("unnumbered")),
            "entry_paragraph_indexes": [entry["paragraph_index"] for entry in entries],
            "numbers": ref_numbers,
        },
        "references": references,
        "citations": groups,
        "summary": summary,
        "issues": issues,
        "anomalies": anomalies,
        "library_metadata_warnings": author_mismatches,
        "field_counts": field_counts,
        "field_status_counts": field_status_counts,
        "scope": {
            "textbox_citation_clues_skipped": textbox_citation_clues,
            "footnote_or_endnote_parts_with_citation_like_text": footnote_parts,
            "footnote_citation_groups": footnote_citation_groups,
            "endnote_citation_groups": endnote_citation_groups,
        },
        "next_step": {
            "status": "offline-prototype",
            "native_fields_written": False,
            "reason": "Word Cite While You Write automation is not used by this prototype; Word was not opened to validate output.",
        },
    }
    if any(
        group.get("citation_format") == "author-year" or group.get("scope") in ("footnote", "endnote")
        for group in groups
    ):
        # The source displays author-year labels, so a display mismatch
        # against numeric source labels is expected rather than a warning.
        analysis["renumbered_expected"] = True
    return analysis, {"doc": doc, "infos": infos, "reference_section": reference_section, "matches": matches}


def _top_level_field_spans(p_el: etree._Element) -> list[dict[str, Any]]:
    """Find top-level field spans by child index of a paragraph."""
    spans: list[dict[str, Any]] = []
    stack: list[dict[str, Any]] = []
    children = list(p_el)
    for child_index, child in enumerate(children):
        has_fld = False
        for descendant in child.iter(W_FLDCHAR):
            has_fld = True
            kind = descendant.get(W_FLDCHARTYPE)
            if kind == "begin":
                stack.append({"begin_index": child_index, "separate_index": None})
            elif kind == "separate" and stack:
                if len(stack) == 1:
                    stack[-1]["separate_index"] = child_index
            elif kind == "end" and stack:
                finished = stack.pop()
                if not stack:
                    spans.append(
                        {
                            "begin_index": finished["begin_index"],
                            "separate_index": finished["separate_index"],
                            "end_index": child_index,
                        }
                    )
    return spans


def _all_instruction_text(span_elements: list[etree._Element]) -> str:
    fragments: list[str] = []
    for element in span_elements:
        for instruction in element.iter(W_INSTR):
            fragments.append(instruction.text or "")
    return "".join(fragments)


def _run_with_result_format(children: list[etree._Element], span: dict[str, Any]) -> etree._Element | None:
    if span["separate_index"] is None:
        return None
    for child in children[span["separate_index"] + 1 : span["end_index"] + 1]:
        if child.tag != W_R:
            continue
        has_text = any((el.text or "") for el in child.iter(W_T))
        has_fld = any(True for _ in child.iter(W_FLDCHAR))
        if has_text and not has_fld:
            return child
    return None


def collapse_citation_fields(doc: Any) -> dict[str, int]:
    """Replace native EndNote citation fields with their displayed label text.

    This removes stale and empty fields and leaves ordinary Word fields alone.
    The text is still plain text; this is only used for the preview DOCX.
    """
    stats = {"collapsed_fields": 0, "removed_empty_fields": 0}
    for p_el in list(doc.element.body.iter(W_P)):
        children = list(p_el)
        spans = _top_level_field_spans(p_el)
        citations = []
        for span in spans:
            segment_elements = children[span["begin_index"] : span["end_index"] + 1]
            all_instr = _all_instruction_text(segment_elements)
            if ENDNOTE_PREFIX not in all_instr:
                continue
            # Do not attempt to rewrite a boundary run that also contains
            # ordinary visible text; that would risk deleting non-field text.
            for boundary_index in (span["begin_index"], span["end_index"]):
                boundary = children[boundary_index]
                if any((node.text or "").strip() for node in boundary.iter(W_T)):
                    raise HelperError(
                        "检测到 EndNote 域与普通文字共用同一个 Word run，当前预览改写器不会冒险处理。"
                    )
            citations.append((span, segment_elements))
        if not citations:
            continue
        # Find the corresponding result text in order from the field scanner.
        field_results = [
            segment
            for segment in _field_segments(p_el)
            if segment["kind"] == "endnote_field"
        ]
        if len(field_results) != len(citations):
            raise HelperError("预览改写器无法把 EndNote 域与其显示结果一一对应。")
        for (span, segment_elements), result_segment in reversed(list(zip(citations, field_results))):
            result_text = result_segment["result_text"].strip()
            if not result_text:
                stats["removed_empty_fields"] += 1
            else:
                stats["collapsed_fields"] += 1
            template_run = _run_with_result_format(children, span)
            rpr = template_run.find(W_RPR) if template_run is not None else None
            new_run = etree.Element(W_R)
            if rpr is not None:
                new_run.append(deepcopy(rpr))
            for offset, child in enumerate(segment_elements):
                p_el.remove(child)
            if result_text:
                text_element = etree.SubElement(new_run, W_T)
                text_element.text = result_text
                if result_text.startswith(" ") or result_text.endswith(" "):
                    text_element.set(f"{{{XML_NS}}}space", "preserve")
                p_el.insert(span["begin_index"], new_run)
    return stats


def _paragraph_text_nodes(p_el: etree._Element) -> list[etree._Element]:
    return [node for node in p_el.iter(W_T)]


def _replace_citations_in_paragraph(
    p_el: etree._Element,
    temp_for_numbers: Any,
    author_year_for_label: Any = None,
) -> int:
    """Replace numeric and resolved author-year citations across runs."""
    nodes = _paragraph_text_nodes(p_el)
    if not nodes:
        return 0
    concatenated = "".join(node.text or "" for node in nodes)
    matches: list[tuple[int, int, list[int]]] = []
    for candidate in CITE_RE.finditer(concatenated):
        numbers = expand_citation_numbers(candidate.group(0))
        if numbers is not None:
            matches.append((candidate.start(), candidate.end(), numbers))
    superscript_match_starts: set[int] = set()
    superscript_flags = [_is_superscript_text_node(node) for node in nodes]
    range_start: int | None = None
    # Build contiguous superscript text ranges from the node flags.
    cursor = 0
    for node, flag in zip(nodes, superscript_flags):
        length = len(node.text or "")
        if flag and length and range_start is None:
            range_start = cursor
        elif not flag and range_start is not None:
            label = concatenated[range_start:cursor].strip()
            if not CITE_RE.fullmatch(label):
                match = SUPERSCRIPT_PLAIN_CITE_RE.fullmatch(label)
                if match:
                    numbers = expand_citation_numbers("[" + match.group(1) + "]")
                    if numbers:
                        matches.append((range_start, cursor, numbers))
                        superscript_match_starts.add(range_start)
            range_start = None
        cursor += length
    if range_start is not None:
        label = concatenated[range_start:cursor].strip()
        if not CITE_RE.fullmatch(label):
            match = SUPERSCRIPT_PLAIN_CITE_RE.fullmatch(label)
            if match:
                numbers = expand_citation_numbers("[" + match.group(1) + "]")
                if numbers:
                    matches.append((range_start, cursor, numbers))
                    superscript_match_starts.add(range_start)
    if author_year_for_label is not None:
        for candidate in AUTHOR_YEAR_PAREN_RE.finditer(concatenated):
            numbers = author_year_for_label(candidate.group(0))
            if numbers:
                matches.append((candidate.start(), candidate.end(), numbers))
    if not matches:
        return 0
    matches.sort(key=lambda item: item[0])
    non_overlapping: list[tuple[int, int, list[int]]] = []
    previous_end = -1
    for start, end, numbers in matches:
        if start < previous_end:
            continue
        non_overlapping.append((start, end, numbers))
        previous_end = end
    # Map absolute string offsets to the w:t nodes that contain them.
    starts: list[int] = []
    offset = 0
    for node in nodes:
        starts.append(offset)
        offset += len(node.text or "")

    def locate(position: int) -> tuple[int, int]:
        for node_index in range(len(nodes) - 1, -1, -1):
            if starts[node_index] <= position:
                return node_index, position - starts[node_index]
        raise HelperError("无法定位正文引文的文本位置。")

    replaced = 0
    for start, end, numbers in reversed(non_overlapping):
        temp = temp_for_numbers(numbers)
        if temp is None:
            continue
        start_index, start_offset = locate(start)
        end_index, end_offset = locate(end - 1)
        start_node = nodes[start_index]
        end_node = nodes[end_index]
        start_text = start_node.text or ""
        end_text = end_node.text or ""
        if start_index == end_index:
            start_node.text = start_text[:start_offset] + temp + start_text[end_offset + 1 :]
        else:
            trailing = end_text[end_offset + 1 :]
            start_node.text = start_text[:start_offset] + temp + trailing
            for middle in range(start_index + 1, end_index):
                nodes[middle].text = ""
            end_node.text = ""
        if start in superscript_match_starts:
            for ancestor in start_node.iterancestors():
                if etree.QName(ancestor).localname != "r":
                    continue
                for child in ancestor:
                    if etree.QName(child).localname != "rPr":
                        continue
                    for prop in list(child):
                        if etree.QName(prop).localname == "vertAlign":
                            child.remove(prop)
                break
        replaced += 1
    return replaced


def _replace_note_citations_in_docx(
    path: Path, temp_for_numbers: Any, author_year_for_label: Any
) -> int:
    """Replace citations inside word/footnotes.xml and word/endnotes.xml."""
    with zipfile.ZipFile(path) as archive:
        items = archive.infolist()
        entries = {item.filename: archive.read(item.filename) for item in items}
    replaced = 0
    changed = False
    for part_name in ("word/footnotes.xml", "word/endnotes.xml"):
        if part_name not in entries:
            continue
        root = etree.fromstring(entries[part_name])
        for note in root:
            if etree.QName(note).localname not in ("footnote", "endnote"):
                continue
            try:
                if int(note.get(w("id"))) <= 0:
                    continue
            except (TypeError, ValueError):
                continue
            for p_el in note.iter(W_P):
                replaced += _replace_citations_in_paragraph(p_el, temp_for_numbers, author_year_for_label)
        encoded = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if encoded != entries[part_name]:
            entries[part_name] = encoded
            changed = True
    if changed:
        temporary = path.with_suffix(".notes-tmp.docx")
        with zipfile.ZipFile(temporary, "w", zipfile.ZIP_DEFLATED) as archive:
            for item in items:
                archive.writestr(item, entries[item.filename])
        os.replace(temporary, path)
    return replaced


def _validate_preview(path: Path, expected_temp_count: int) -> dict[str, Any]:
    doc = Document(path)
    infos = _iter_paragraphs(doc)
    # Use the same reference detection to exclude the retained bibliography.
    section = find_reference_section(infos)
    entry_ids = {id(infos[entry["paragraph_index"]]["element"]) for entry in (section or {}).get("entries", [])}
    remaining_brackets = 0
    temp_count = 0
    cite_field_count = 0
    for info in infos:
        if id(info["element"]) in entry_ids:
            continue
        for segment in _field_segments(info["element"]):
            if segment["kind"] == "endnote_field":
                cite_field_count += 1
                continue
            if segment["kind"] == "text":
                remaining_brackets += len(CITE_RE.findall(segment["text"]))
                temp_count += len(TEMP_CITE_RE.findall(segment["text"]))
    for info in _note_paragraphs(doc, len(infos)):
        for segment in _field_segments(info["element"]):
            if segment["kind"] == "endnote_field":
                cite_field_count += 1
            elif segment["kind"] == "text":
                remaining_brackets += len(CITE_RE.findall(segment["text"]))
                temp_count += len(TEMP_CITE_RE.findall(segment["text"]))
    return {
        "paragraphs": len(infos),
        "endnote_citation_fields": cite_field_count,
        "remaining_bracket_citations": remaining_brackets,
        "temporary_citations": temp_count,
        "temporary_count_expected": expected_temp_count,
        "ok": cite_field_count == 0 and remaining_brackets == 0 and temp_count == expected_temp_count,
    }


def prepare_preview(
    document_path: str | Path,
    analysis: dict[str, Any],
    output_path: str | Path,
    *,
    matches: dict[int, dict[str, Any]],
) -> dict[str, Any]:
    """Create a separate preview DOCX with EndNote temporary citations."""
    source = Path(document_path).expanduser().resolve()
    output = Path(output_path).expanduser().resolve()
    output.parent.mkdir(parents=True, exist_ok=True)
    doc = Document(source)
    infos = _iter_paragraphs(doc)
    reference_section = find_reference_section(infos)
    if reference_section is None:
        raise HelperError("生成预览时找不到编号参考文献表。")
    entry_ids = {id(infos[entry["paragraph_index"]]["element"]) for entry in reference_section["entries"]}
    collapse_stats = collapse_citation_fields(doc)

    # The expected temp citations are generated from the analysis mapping.
    references_by_number = {ref["number"]: ref for ref in analysis["references"]}

    def temp_for_numbers(numbers: list[int] | None) -> str | None:
        if numbers is None:
            return None
        return build_temp_citation(numbers, references_by_number, matches)

    def author_year_for_label(label: str) -> list[int] | None:
        return resolve_author_year_parenthetical(label, references_by_number, matches)

    replaced = 0
    for info in _iter_paragraphs(doc):
        if id(info["element"]) in entry_ids:
            continue
        replaced += _replace_citations_in_paragraph(info["element"], temp_for_numbers, author_year_for_label)
    doc.save(output)
    replaced += _replace_note_citations_in_docx(output, temp_for_numbers, author_year_for_label)
    expected = analysis["summary"]["citation_groups"]
    if replaced != expected:
        raise HelperError(f"预览只替换了 {replaced} 个正文/脚注引文组，预期 {expected} 个；未写出可能不完整的预览。")
    validation = _validate_preview(output, expected)
    if not validation["ok"]:
        raise HelperError(f"预览自检失败：{validation}")
    return {"path": str(output), "collapse": collapse_stats, "replacements": replaced, "validation": validation}


def write_report(analysis: dict[str, Any], output_path: Path, preview: dict[str, Any] | None) -> None:
    summary = analysis["summary"]
    lines: list[str] = []
    native = analysis.get("native")
    lines.append("# EndNote 快速助手：" + ("解析与原生格式化报告" if native else "离线解析报告"))
    lines.append("")
    lines.append(f"生成时间：{analysis['generated_at']}")
    lines.append(f"输入论文：`{analysis['document']['path']}`")
    lines.append(f"EndNote 库快照：`{analysis['library']['sdb_path']}`")
    lines.append("")
    if native:
        lines.append("## 原生 EndNote 稿")
        lines.append("")
        lines.append(f"- `{native['native_docx']}`：**原生 Word 稿**（action=native 生成）")
        lines.append(f"- `{native['native_library_zip']}`：本次使用的隔离库副本（ZIP）")
        lines.append(
            f"- 原生引文域：**{native['cite_fields']}** 个 `EN.CITE`（其中 {native['nested_data_fields']} 个使用嵌套 `EN.CITE.DATA` 载荷）；"
            f"共 {native['record_occurrences']} 次记录引用，覆盖 {native['unique_records']} 个唯一记录号。"
        )
        lines.append(
            f"- 原生书目域：**{native['bibliography_fields']}** 个 `EN.REFLIST`，{native['bibliography_entries']} 条，"
            f"位于 References 标题下；输出样式：`{native.get('document_style') or '(unknown)'}`。"
        )
        lines.append(
            f"- 段落数：源预览 {native['source_paragraphs']}，原生稿 {native['final_paragraphs']}；"
            f"Word 将预览中的 {native['hyperlink_fields_before']} 个 HYPERLINK 字段规范化为原生稿中的 "
            f"{native['hyperlink_elements_after']} 个超链接元素；其它非 EndNote 域 "
            f"{native['other_nonhyperlink_fields_before']} → {native['other_nonhyperlink_fields_after']} 个。"
        )
        if native.get("warnings"):
            for warning in native["warnings"]:
                lines.append(f"- 警告：{warning}")
        lines.append("")
        lines.append(
            "原生稿的来源与校验：输入论文和输入库未被写入；脚本使用隔离库副本、在隐藏 Word 中调用 "
            "EndNote CWYW 的 `ENFormatBibliography`，并用 XML 校验每个引文的记录号、作者载荷和书目位置。"
        )
        lines.append("")
    comments = analysis.get("comment_citations")
    if comments:
        lines.append("## Word 批注引文")
        lines.append("")
        lines.append(
            f"共发现 {comments.get('total', 0)} 条批注，接受 {comments.get('accepted_count', 0)} 条；"
            "只有同时包含可核对的作者、题名、期刊和唯一 DOI 的批注会被处理。"
        )
        for item in comments.get("accepted", []):
            lines.append(
                f"- 已处理批注 {item['comment_id']}：库记录 {item['record_number']}，临时引文 `{item['temp_citation']}`。"
            )
        for item in comments.get("skipped", []):
            reason = {
                "reply": "回复批注",
                "resolved": "已解决批注",
                "missing_doi": "缺 DOI",
                "multiple_doi": "多个 DOI",
                "doi_not_in_library": "DOI 未命中库记录",
                "ambiguous_doi_record": "DOI 命中多条且无法唯一区分",
                "missing_or_mismatched_author": "缺作者或作者不一致",
                "missing_or_mismatched_title": "缺题名或题名不一致",
                "missing_or_mismatched_journal": "缺期刊名或期刊不一致",
                "anchor_missing_or_incomplete": "锚点标记不完整",
            }.get(item.get("reason"), item.get("reason") or "未知原因")
            lines.append(f"- 保持原样批注 {item.get('comment_id')}：{reason}。")
        lines.append("")
    unused = analysis.get("unused_references")
    if isinstance(unused, list) and native:
        lines.append("## 当前论文未使用的文献")
        lines.append("")
        lines.append(
            f"以下 {len(unused)} 条已从最终书目剔除，但未从 EndNote 库中删除；"
            f"输出隔离库 ZIP 中已为对应记录追加 Notes 备注（{native.get('unused_mark_count', 0)} 条）。"
        )
        for ref in unused:
            lines.append(
                f"- 旧文献表编号 {ref.get('number')} / 库记录 {ref.get('rec_number')}：{ref.get('title') or ''}"
            )
        lines.append("")
    aggregate = analysis.get("aggregate_ingest")
    if isinstance(aggregate, dict):
        lines.append("## 自动并入汇总库")
        lines.append("")
        if aggregate.get("ok"):
            lines.append(
                f"- 汇总库：`{aggregate.get('aggregate_library')}`；新增 {len(aggregate.get('added') or [])} 条，"
                f"已存在跳过 {len(aggregate.get('duplicates') or [])} 条，记录总数 {aggregate.get('before_records')} → {aggregate.get('after_records')}。"
            )
            for added in aggregate.get("added") or []:
                lines.append(
                    f"  - 源记录 {added.get('source_record_number')} → 汇总库记录 {added.get('new_record_number')}：{added.get('title') or ''}"
                )
            if aggregate.get("missing"):
                lines.append(f"- 未在源库找到的记录号：{aggregate.get('missing')}")
        else:
            lines.append(f"- 自动入库失败：{aggregate.get('error')}")
        lines.append("")
    lines.append("## 结果摘要")
    lines.append("")
    lines.append(f"- 正文引文组：**{summary['citation_groups']}**")
    lines.append(f"- 覆盖的参考文献编号：**{summary['cited_unique_references']}** 个")
    lines.append(f"- 编号参考文献条目：**{summary['references']}**")
    lines.append(f"- 当前库活动记录：**{summary['library_active_records']}**")
    lines.append(f"- 通过 DOI/元数据匹配成功：**{summary['matched_references']}** / {summary['references']}")
    lines.append(f"- 引文格式：纯文字 `[n]` {summary['plain_citation_groups']} 组；已有 EndNote 引文域 {summary['existing_labeled_fields']} 组（另有 {summary['existing_empty_fields']} 个空引文域）")
    lines.append("")
    lines.append("## 现有 Word 域检查")
    lines.append("")
    if summary["existing_endnote_citation_fields"] == 0:
        lines.append("未发现已有 EndNote 引文域。")
    else:
        lines.append(f"- 带可见引文结果的 EndNote 域：{summary['existing_labeled_fields']}")
        lines.append(f"- 其中带旧记录号的域：{summary['fields_with_record_data']}；没有记录数据的域：{summary['fields_without_record_data']}")
        lines.append(f"- 旧记录号与当前库匹配的域：{summary['fields_current']}；不匹配（stale）：{summary['fields_stale']}；不完整：{summary['fields_incomplete']}")
        lines.append(f"- 没有结果的空引文域：{summary['existing_empty_fields']}")
        lines.append("")
        lines.append(f"**结论：** 这些旧域不能视为已正确关联当前库。它们携带的是旧库记录号，和当前 {summary['library_active_records']} 条库记录的编号不一致；离线预览会移除全部 EndNote 引文域，再写入基于当前库的 EndNote 临时引文。")
    lines.append("")
    if analysis["issues"]:
        lines.append("## 发现的问题")
        lines.append("")
        for issue in analysis["issues"]:
            lines.append(f"- [{issue['severity']}] `{issue['code']}`：{issue['message']}")
        lines.append("")
    warnings = analysis.get("library_metadata_warnings") or []
    if warnings:
        lines.append("## 库元数据提醒（不代表正文引文编号错误）")
        lines.append("")
        for warning in warnings:
            lines.append(
                f"- 参考文献 [{warning['reference_number']}] → 库记录 {warning['rec_number']}："
                f"文献表第一作者 `{warning['reference_first_author']}`，库中 `{warning['library_first_author']}`。"
            )
        lines.append("")
        lines.append("这些记录已经按 DOI 正确匹配到引文编号；但 EndNote 显示/输出书目时会使用库中的作者字段，建议人工核对。")
        lines.append("")
    lines.append("## 匹配方式")
    lines.append("")
    method_counts: dict[str, int] = {}
    for ref in analysis["references"]:
        method_counts[ref["match_method"]] = method_counts.get(ref["match_method"], 0) + 1
    for method, count in sorted(method_counts.items()):
        lines.append(f"- {method}：{count}")
    lines.append("")
    lines.append("匹配首先使用归一化 DOI 精确比对；仅在无唯一 DOI 匹配时回退到标题词覆盖、年份和作者启发式。")
    lines.append("")
    if preview is not None:
        lines.append("## 预览文件")
        lines.append("")
        lines.append(f"- `{preview['path']}`：将全部正文引文替换为 EndNote 临时引文，例如 `{{Surname, Year #RecNum}}`。")
        lines.append(f"- 本次替换了 {preview['replacements']} 组；自检：{preview['validation']}")
        lines.append("")
        if native:
            lines.append("**重要：** 该预览是中间产物，仍使用纯文字临时引文并保留静态参考文献表；最终要使用的是上面的原生 Word 稿。")
        else:
            lines.append("**重要：** 该预览仍使用纯文字临时引文，没有写入 EndNote 原生域；它保留了原来的静态参考文献表，用于核对解析/映射结果。在 Windows + Word + EndNote 可用的环境中，可用 action=native 另存真正的 EndNote 域稿。")
        lines.append("")
    lines.append("## 限制")
    lines.append("")
    lines.append("- 当前原型只处理数字方括号引文（如 `[1]`、`[3, 4]`、`[29-31]`）与以 `[n]` 开头的编号参考文献表。")
    lines.append("- 原型读取的是 EndNote 库的 `.Data/sdb/sdb.eni` 数据库快照；本次使用隔离副本，没有写入真实库。")
    lines.append("- 原型不调用大模型，不分析论文内容，也不创建/删除任何 EndNote 文献记录。")
    if preview is not None:
        if native:
            lines.append(
                f"- 预览改写要求引文文字没有被拆到域边界外；本次 {preview['replacements']} 组全部替换并通过数量自检。"
                "预览本身不是原生 EndNote 域；原生稿已经通过 Word COM 打开、由 EndNote 更新，并经 XML 校验。"
            )
        else:
            lines.append(f"- 预览改写要求引文文字没有被拆到域边界外；本次 {preview['replacements']} 组全部替换并通过数量自检。预览不是原生 EndNote 域，未用 Word 做渲染验证。")
    else:
        lines.append("- 预览改写要求引文文字没有被拆到域边界外；本次只做解析，未生成或改写 Word 文件。")
    output_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _public_analysis(analysis: dict[str, Any]) -> dict[str, Any]:
    """Remove internal helper-only details from JSON written to disk."""
    # Currently the analysis is already JSON-serializable. Keep this hook for
    # future fields that reference Python objects.
    return analysis


def run(action: str, document_path: str, library_path: str, output_dir: str) -> dict[str, Any]:
    analysis, context = analyze_document(document_path, library_path)
    out = Path(output_dir).expanduser().resolve()
    out.mkdir(parents=True, exist_ok=True)
    stem = Path(document_path).stem
    analysis_path = out / "analysis.json"
    report_path = out / "report.md"
    preview_info: dict[str, Any] | None = None
    native_info: dict[str, Any] | None = None
    if action in ("prepare", "native"):
        preview_path = out / f"{stem}.endnote-preview.docx"
        preview_info = prepare_preview(document_path, analysis, preview_path, matches=context["matches"])
        analysis["preview"] = preview_info
    if action == "native":
        # Imported lazily: the offline analyze/prepare paths must not require
        # Windows or import any Word-automation code.
        from endnote_native import native_format

        native_info = native_format(Path(preview_info["path"]), library_path, analysis, out)
        analysis["native"] = native_info
        analysis["next_step"] = {
            "status": "native-complete",
            "native_fields_written": True,
            "native_docx": native_info["native_docx"],
        }
    analysis["action"] = action
    analysis["outputs"] = {
        "directory": str(out),
        "analysis_json": str(analysis_path),
        "report_md": str(report_path),
        "preview_docx": preview_info["path"] if preview_info else None,
        "native_docx": native_info["native_docx"] if native_info else None,
        "native_library_zip": native_info["native_library_zip"] if native_info else None,
    }
    analysis_path.write_text(json.dumps(_public_analysis(analysis), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    write_report(analysis, report_path, preview_info)
    result = {
        "ok": True,
        "action": action,
        "document": str(Path(document_path).expanduser().resolve()),
        "library": analysis["library"],
        "summary": analysis["summary"],
        "issues": analysis["issues"],
        "outputs": analysis["outputs"],
        "field_counts": analysis["field_counts"],
    }
    if preview_info:
        result["preview"] = {"replacements": preview_info["replacements"], "validation": preview_info["validation"]}
    if native_info:
        result["native"] = native_info
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Deterministic analyzer and optional native formatter for the DSH EndNote helper."
    )
    subparsers = parser.add_subparsers(dest="action", required=True)
    for action in ("analyze", "prepare", "native"):
        sub = subparsers.add_parser(action)
        sub.add_argument("--document", required=True, help="Input .docx path")
        sub.add_argument("--library", required=True, help="EndNote .enl, .Data directory, or sdb.eni snapshot")
        sub.add_argument("--output-dir", required=True, help="Directory for report and generated artifacts")
    args = parser.parse_args(argv)
    try:
        result = run(args.action, args.document, args.library, args.output_dir)
    except HelperError as error:
        print(json.dumps({"ok": False, "error": str(error)}, ensure_ascii=False))
        return 2
    except sqlite3.Error as error:
        print(json.dumps({"ok": False, "error": f"无法读取 EndNote 库快照：{error}"}, ensure_ascii=False))
        return 3
    except Exception as error:  # keep the tool response compact and informative
        print(json.dumps({"ok": False, "error": f"{type(error).__name__}: {error}"}, ensure_ascii=False))
        return 1
    print(json.dumps(result, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())

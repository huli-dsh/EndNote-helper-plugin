#!/usr/bin/env python3
"""Workflow helpers for the DSH UI: Word comment citations and unused refs.

The existing endnote_helper/native code remains the formatting engine.  This
module only prepares a commented preview (validated four-field comments ->
EndNote temporary citations) and annotates an isolated library copy for
references that the final manuscript does not cite.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import sqlite3
import sys
import tempfile
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any, Iterable
from xml.sax.saxutils import escape

from docx import Document
from docx.oxml import OxmlElement
from lxml import etree

import endnote_helper as eh
from endnote_native import native_format


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
EN_LAYOUT_TEMPLATE = (
    "<ENLayout><Style>@@STYLE@@</Style><LeftDelim>{</LeftDelim><RightDelim>}</RightDelim>"
    "<FontName>Times New Roman</FontName><FontSize>12</FontSize><ReflistTitle></ReflistTitle>"
    "<StartingRefnum>1</StartingRefnum><FirstLineIndent>0</FirstLineIndent><HangingIndent>720</HangingIndent>"
    "<LineSpacing>0</LineSpacing><SpaceAfter>0</SpaceAfter><HyperlinksEnabled>0</HyperlinksEnabled>"
    "<HyperlinksVisible>0</HyperlinksVisible><EnableBibliographyCategories>0</EnableBibliographyCategories>"
    "</ENLayout>"
)


def _q(local: str) -> str:
    return f"{{{W}}}{local}"


def _comment_thread_states(path: Path) -> dict[str, dict[str, bool]]:
    """Read Word's comment threading/resolved metadata when present.

    Word stores the link between a comment and its last paragraph (w14:paraId)
    plus reply/resolved flags in word/commentsExtended.xml.  python-docx still
    exposes the comment bodies, but not these flags; read them directly from
    the package before we modify the preview.
    """
    states: dict[str, dict[str, bool]] = {}
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        if "word/commentsExtended.xml" not in names or "word/comments.xml" not in names:
            return states
        extended = etree.fromstring(archive.read("word/commentsExtended.xml"))
        comments = etree.fromstring(archive.read("word/comments.xml"))

    def attr(element: Any, local: str) -> str:
        for key, value in element.attrib.items():
            if etree.QName(key).localname == local:
                return value or ""
        return ""

    by_para: dict[str, dict[str, bool]] = {}
    for element in extended.iter():
        if etree.QName(element).localname != "commentEx":
            continue
        para_id = attr(element, "paraId")
        if para_id:
            by_para[para_id] = {
                "reply": bool(attr(element, "paraIdParent")),
                "resolved": attr(element, "done") == "1",
            }
    for comment in comments:
        if etree.QName(comment).localname != "comment":
            continue
        paragraphs = [element for element in comment.iter() if etree.QName(element).localname == "p"]
        if not paragraphs:
            continue
        para_id = attr(paragraphs[-1], "paraId")
        state = by_para.get(para_id)
        if state:
            states[comment.get(_q("id")) or ""] = state
    return states


def style_folders() -> list[Path]:
    home = Path(os.environ.get("USERPROFILE", str(Path.home())))
    folders = [
        Path(os.environ["DSH_ENDNOTE_STYLES"]) if os.environ.get("DSH_ENDNOTE_STYLES") else None,
        home / "Documents" / "EndNote" / "Styles",
        Path(os.environ.get("APPDATA", str(home))) / "EndNote" / "Styles",
    ]
    return [folder for folder in folders if folder is not None and folder.is_dir()]


def available_styles() -> list[dict[str, str]]:
    seen: dict[str, dict[str, str]] = {}
    for folder in style_folders():
        for path in sorted(folder.glob("*.ens")):
            key = path.stem.casefold()
            seen.setdefault(key, {"name": path.stem, "path": str(path)})
    return sorted(seen.values(), key=lambda item: item["name"].casefold())


def set_document_style(docx_path: Path, style_name: str) -> None:
    """Set EndNote's style document variable before the first format pass.

    EndNote stores the document's selected style in the Word document variable
    EN.Layout (its <Style> value must be the installed .ens base name), while
    the desktop application's current style can change independently.
    """
    style_name = Path(style_name).stem
    if not style_name or "/" in style_name or "\\" in style_name:
        raise eh.HelperError(f"无效的 EndNote 样式名：{style_name!r}")
    if style_name.casefold() not in {item["name"].casefold() for item in available_styles()}:
        raise eh.HelperError(f"EndNote Styles 文件夹中不存在样式：{style_name}")

    tmp = docx_path.with_suffix(".layout-tmp.docx")
    with zipfile.ZipFile(docx_path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/settings.xml":
                root = etree.fromstring(data)
                doc_vars = root.find(_q("docVars"))
                if doc_vars is None:
                    doc_vars = etree.Element(_q("docVars"))
                    rsids = root.find(_q("rsids"))
                    if rsids is not None:
                        rsids.addprevious(doc_vars)
                    else:
                        root.append(doc_vars)
                variable = next(
                    (v for v in doc_vars.findall(_q("docVar")) if v.get(_q("name")) == "EN.Layout"),
                    None,
                )
                if variable is None:
                    variable = etree.SubElement(doc_vars, _q("docVar"))
                    variable.set(_q("name"), "EN.Layout")
                old = variable.get(_q("val")) or ""
                if old and "<Style>" in old:
                    new_value = re.sub(r"<Style>.*?</Style>", f"<Style>{escape(style_name)}</Style>", old, count=1)
                else:
                    new_value = EN_LAYOUT_TEMPLATE.replace("@@STYLE@@", escape(style_name))
                variable.set(_q("val"), new_value)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    os.replace(tmp, docx_path)


def _record_by_doi(library_path: str | Path) -> tuple[list[dict[str, Any]], dict[str, list[dict[str, Any]]]]:
    records = eh.read_library(eh.find_sdb_path(library_path))
    by_doi: dict[str, list[dict[str, Any]]] = {}
    for record in records:
        if record.get("doi"):
            by_doi.setdefault(eh.normalize_doi(record["doi"]), []).append(record)
    return records, by_doi


def _temp_citation(record: dict[str, Any]) -> str:
    surname = (record["first_author"].get("surname") or "").replace("{", "").replace("}", "").replace(";", " ").strip()
    year = (record.get("year") or "").strip() or "n.d."
    return "{" + f"{surname}, {year} #{record['rec_number']}" + "}"


def _comment_match(text: str, by_doi: dict[str, list[dict[str, Any]]]) -> tuple[dict[str, Any] | None, str]:
    dois = list(dict.fromkeys(eh.normalize_doi(value) for value in eh.extract_dois(text)))
    if not dois:
        return None, "missing_doi"
    if len(dois) > 1:
        return None, "multiple_doi"
    candidates = by_doi.get(dois[0], [])
    if not candidates:
        return None, "doi_not_in_library"
    # A duplicate DOI is only acceptable when the comment's title uniquely
    # selects one of the library records.
    if len(candidates) > 1:
        ranked = sorted(candidates, key=lambda rec: eh._title_coverage(rec["title"], text), reverse=True)
        if eh._title_coverage(ranked[0]["title"], text) - eh._title_coverage(ranked[1]["title"], text) < 0.15:
            return None, "ambiguous_doi_record"
        candidates = [ranked[0]]
    record = candidates[0]
    surname = eh._fold_for_match(record["first_author"].get("surname") or "")
    folded = eh._fold_for_match(text)
    if not surname or surname not in folded:
        return None, "missing_or_mismatched_author"
    if eh._title_coverage(record.get("title") or "", text) < 0.80:
        return None, "missing_or_mismatched_title"
    journal = record.get("journal") or ""
    if not journal or eh._title_coverage(journal, text) < 0.70:
        return None, "missing_or_mismatched_journal"
    return record, ""


def _ordered_temp_citations(doc: Any) -> list[str]:
    infos = eh._iter_paragraphs(doc)
    section = eh.find_reference_section(infos)
    skip = {id(infos[e["paragraph_index"]]["element"]) for e in (section or {}).get("entries", [])}
    found: list[str] = []
    for info in infos:
        if id(info["element"]) in skip:
            continue
        for segment in eh._field_segments(info["element"]):
            if segment["kind"] == "text":
                found.extend(eh.TEMP_CITE_RE.findall(segment["text"]))
    return found


def _comment_last_para_ids(path: Path, comment_ids: set[str]) -> set[str]:
    result: set[str] = set()
    with zipfile.ZipFile(path) as archive:
        if "word/comments.xml" not in archive.namelist():
            return result
        root = etree.fromstring(archive.read("word/comments.xml"))
    for comment in root:
        if etree.QName(comment).localname != "comment" or (comment.get(_q("id")) or "") not in comment_ids:
            continue
        paragraphs = [element for element in comment.iter() if etree.QName(element).localname == "p"]
        if not paragraphs:
            continue
        for key, value in paragraphs[-1].attrib.items():
            if etree.QName(key).localname == "paraId" and value:
                result.add(value)
    return result


def _drop_comment_nodes(path: Path, comment_ids: set[str], para_ids: set[str]) -> None:
    """Remove handled comment bodies from word/comments.xml (zip-level)."""
    if not comment_ids:
        return
    tmp = path.with_suffix(".comments-tmp.docx")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/comments.xml":
                root = etree.fromstring(data)
                for comment in list(root.findall(_q("comment"))):
                    if (comment.get(_q("id")) or "") in comment_ids:
                        root.remove(comment)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            elif item.filename == "word/commentsExtended.xml" and para_ids:
                root = etree.fromstring(data)
                for element in list(root):
                    pid = ""
                    for key, value in element.attrib.items():
                        if etree.QName(key).localname == "paraId":
                            pid = value or ""
                    if pid in para_ids:
                        root.remove(element)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zout.writestr(item, data)
    os.replace(tmp, path)


def apply_comment_citations(
    preview_path: Path,
    analysis: dict[str, Any],
    library_path: str | Path,
) -> dict[str, Any]:
    """Insert verified comment citations into a prepared preview in-place.

    Only comments whose DOI identifies exactly one library record and whose
    text repeats that record's first-author surname, title words and journal
    are accepted.  Accepted comments get a temporary citation inserted just
    after their commentRangeEnd; their markers and comment bodies are removed
    from the preview copy.  All other comments remain untouched.
    """
    doc = Document(preview_path)
    records, by_doi = _record_by_doi(library_path)
    comments = list(doc.comments)
    threads = _comment_thread_states(preview_path)
    report: dict[str, Any] = {"accepted": [], "skipped": [], "total": len(comments)}
    accepted: dict[str, tuple[str, dict[str, Any]]] = {}

    for comment in comments:
        cid = str(comment.comment_id)
        text = comment.text or ""
        state = threads.get(cid)
        if state and state.get("reply"):
            report["skipped"].append({"comment_id": cid, "text": text[:300], "reason": "reply"})
            continue
        if state and state.get("resolved"):
            report["skipped"].append({"comment_id": cid, "text": text[:300], "reason": "resolved"})
            continue
        record, reason = _comment_match(text, by_doi)
        if record is None:
            report["skipped"].append({"comment_id": cid, "text": text[:300], "reason": reason})
            continue
        temp = _temp_citation(record)
        accepted[cid] = (temp, record)

    markers: dict[str, dict[str, list[Any]]] = {}
    for tag in ("commentRangeStart", "commentRangeEnd", "commentReference"):
        markers[tag] = {}
        for element in doc.element.iter(_q(tag)):
            cid = element.get(_q("id"))
            if cid in accepted:
                markers[tag].setdefault(cid, []).append(element)

    inserted_ids: set[str] = set()
    for cid, (temp, record) in accepted.items():
        ends = markers["commentRangeEnd"].get(cid, [])
        starts = markers["commentRangeStart"].get(cid, [])
        references = markers["commentReference"].get(cid, [])
        if len(ends) != 1 or len(starts) != 1 or not references:
            report["skipped"].append(
                {"comment_id": cid, "text": "", "reason": "anchor_missing_or_incomplete"}
            )
            continue
        run = OxmlElement("w:r")
        text_el = OxmlElement("w:t")
        text_el.set(XML_SPACE, "preserve")
        text_el.text = temp
        run.append(text_el)
        ends[0].addnext(run)
        for element in starts + ends + references:
            parent = element.getparent()
            if parent is not None:
                parent.remove(element)
        inserted_ids.add(cid)
        report["accepted"].append(
            {
                "comment_id": cid,
                "record_number": record["rec_number"],
                "temp_citation": temp,
                "title": record["title"],
                "doi": record["doi"],
            }
        )

    if not inserted_ids:
        report["accepted_count"] = 0
        return report

    doc.save(preview_path)
    handled_para_ids = _comment_last_para_ids(preview_path, inserted_ids)
    _drop_comment_nodes(preview_path, inserted_ids, handled_para_ids)
    doc = Document(preview_path)
    ordered = _ordered_temp_citations(doc)
    original = analysis.get("citations", [])
    if len(ordered) != len(original) + len(inserted_ids):
        raise eh.HelperError(
            f"批注引文插入后临时引文总数 {len(ordered)}，应为原有 {len(original)} + 批注 {len(inserted_ids)}。"
        )
    analysis["source_citations"] = original
    analysis["citations"] = [{"temp_citation": value} for value in ordered]
    cited = sorted(
        {
            int(value)
            for value in re.findall(r"#(\d+)", " ".join(ordered))
        }
    )
    analysis["summary"]["citation_groups"] = len(ordered)
    analysis["summary"]["cited_unique_references"] = len(cited)
    analysis["renumbered_expected"] = True
    if isinstance(analysis.get("preview"), dict):
        validation = analysis["preview"].get("validation")
        if isinstance(validation, dict):
            validation["temporary_citations"] = len(ordered)
            validation["temporary_count_expected"] = len(ordered)
    report["accepted_count"] = len(inserted_ids)
    analysis["comment_citations"] = report
    return report


def mark_unused_in_library_zip(
    zip_path: Path,
    unused_records: list[int],
    paper_label: str,
) -> dict[str, Any]:
    """Append a 'current paper not used' note to records in the isolated zip."""
    if not unused_records:
        return {"marked": 0, "records": [], "notes": []}
    work = Path(tempfile.mkdtemp(prefix="endnote-unused-"))
    try:
        with zipfile.ZipFile(zip_path) as archive:
            archive.extractall(work)
        sdb_files = list(work.rglob("sdb.eni"))
        if len(sdb_files) != 1:
            raise eh.HelperError(f"隔离库 ZIP 中应有且仅有 1 个 sdb.eni，实际 {len(sdb_files)} 个。")
        sdb = sdb_files[0]
        conn = sqlite3.connect(sdb, isolation_level=None)
        try:
            ddl = " ".join((row[0] or "") for row in conn.execute("SELECT sql FROM sqlite_master"))
            for coll in set(re.findall(r"COLLATE\s+([A-Za-z0-9_]+)", ddl, re.IGNORECASE)):
                conn.create_collation(coll, lambda a, b: (a > b) - (a < b))
            conn.create_function("EN_MAKE_SORT_KEY", 3, lambda a, b, c: "")
            ord_rows = list(conn.execute("SELECT * FROM refs_ord"))
            ord_cols = [row[1] for row in conn.execute("PRAGMA table_info(refs_ord)")]
            marker = f"[EndNote Helper] 当前论文未使用 — {paper_label}"
            marked: list[dict[str, Any]] = []
            conn.execute("BEGIN IMMEDIATE")
            try:
                for rec_id in unused_records:
                    row = conn.execute("SELECT title, notes FROM refs WHERE id=?", (int(rec_id),)).fetchone()
                    if row is None:
                        continue
                    title, old = row
                    old = old or ""
                    if marker in old:
                        new = old
                    else:
                        new = (old.rstrip() + "\r\n" if old.strip() else "") + marker
                        conn.execute("UPDATE refs SET notes=? WHERE id=?", (new, int(rec_id)))
                    marked.append({"record_number": int(rec_id), "title": (title or "").strip()[:300]})
                conn.execute("DELETE FROM refs_ord")
                conn.executemany(
                    "INSERT INTO refs_ord (" + ",".join(ord_cols) + ") VALUES (" + ",".join("?" for _ in ord_cols) + ")",
                    ord_rows,
                )
                conn.execute("COMMIT")
            except Exception:
                conn.execute("ROLLBACK")
                raise
            if conn.execute("PRAGMA quick_check").fetchone()[0] != "ok":
                raise eh.HelperError("未使用文献写入备注后，隔离库 quick_check 未通过。")
        finally:
            conn.close()
        tmp = zip_path.with_suffix(".tmp.zip")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as archive:
            for item in sorted(work.rglob("*")):
                if item.is_file():
                    archive.write(item, item.relative_to(work))
        os.replace(tmp, zip_path)
        return {"marked": len(marked), "records": marked, "marker": marker}
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _library_merge_key(record: dict[str, Any]) -> str:
    doi = eh.normalize_doi(record.get("doi") or "")
    if doi:
        return "doi:" + doi
    title = eh._fold_for_match(record.get("title") or "")
    if not title:
        return ""
    first_author = record.get("first_author") or {}
    return "text:" + title + "|" + eh._fold_for_match(first_author.get("surname") or "") + "|" + str(record.get("year") or "")


def merge_records_into_aggregate(
    aggregate_library: str | Path,
    source_library: str | Path,
    record_numbers: Iterable[int],
) -> dict[str, Any]:
    """Append cited records to an aggregate EndNote library without overwriting.

    Only the aggregate library's ``.Data/sdb/sdb.eni`` is modified (the .enl
    shell contains window state and stays untouched).  Records are deduplicated
    by normalized DOI, or by title + first-author surname + year when no DOI
    exists.  Existing record IDs are never reused; appended records get the
    next EndNote record number and copy the source's refs_ord sort keys.
    A transaction and quick_check guard the operation.
    """
    target_sdb = eh.find_sdb_path(Path(aggregate_library).expanduser().resolve())
    source_sdb = eh.find_sdb_path(Path(source_library).expanduser().resolve())
    wanted = [int(value) for value in dict.fromkeys(record_numbers)]
    source_records = {record["rec_number"]: record for record in eh.read_library(source_sdb)}
    target_records = eh.read_library(target_sdb)
    existing = {_library_merge_key(record) for record in target_records}
    existing.discard("")
    missing: list[int] = []
    duplicates: list[int] = []
    added: list[dict[str, Any]] = []
    skipped_no_key: list[int] = []

    src_conn = sqlite3.connect(source_sdb)
    src_conn.row_factory = sqlite3.Row
    target_conn = sqlite3.connect(target_sdb, isolation_level=None)
    try:
        ddl = " ".join((row[0] or "") for row in target_conn.execute("SELECT sql FROM sqlite_master"))
        for collation in set(re.findall(r"COLLATE\s+[\[\]\"`]?([A-Za-z0-9_]+)", ddl, re.IGNORECASE)):
            target_conn.create_collation(collation, lambda a, b: (a > b) - (a < b))
        target_conn.create_function("EN_MAKE_SORT_KEY", 3, lambda a, b, c: "")
        columns = [row[1] for row in target_conn.execute("PRAGMA table_info(refs)") if row[1] != "id"]
        next_id = max([record["rec_number"] for record in target_records] + [0]) + 1
        target_conn.execute("BEGIN IMMEDIATE")
        try:
            for rec_number in wanted:
                record = source_records.get(rec_number)
                if record is None:
                    missing.append(rec_number)
                    continue
                key = _library_merge_key(record)
                if not key:
                    skipped_no_key.append(rec_number)
                    continue
                if key in existing:
                    duplicates.append(rec_number)
                    continue
                row = src_conn.execute("SELECT * FROM refs WHERE id=?", (rec_number,)).fetchone()
                if row is None:
                    missing.append(rec_number)
                    continue
                values = [row[column] for column in columns]
                new_id = next_id
                next_id += 1
                target_conn.execute(
                    "INSERT INTO refs (id," + ",".join(columns) + ") VALUES (" + ",".join("?" for _ in range(len(columns) + 1)) + ")",
                    [new_id] + values,
                )
                source_order = src_conn.execute(
                    "SELECT ro_trash_state, ro_key_2, ro_key_3 FROM refs_ord WHERE ro_id=?", (rec_number,)
                ).fetchone()
                if source_order is not None:
                    target_conn.execute(
                        "UPDATE refs_ord SET ro_trash_state=?, ro_key_2=?, ro_key_3=? WHERE ro_id=?",
                        (source_order[0], source_order[1], source_order[2], new_id),
                    )
                existing.add(key)
                added.append(
                    {
                        "source_record_number": rec_number,
                        "new_record_number": new_id,
                        "title": record.get("title") or "",
                        "doi": record.get("doi") or "",
                    }
                )
            seq = target_conn.execute("SELECT seq FROM sqlite_sequence WHERE name='refs'").fetchone()
            if seq is None:
                target_conn.execute("INSERT INTO sqlite_sequence(name, seq) VALUES ('refs', ?)", (next_id - 1,))
            else:
                target_conn.execute("UPDATE sqlite_sequence SET seq=? WHERE name='refs'", (max(seq[0], next_id - 1),))
            target_conn.execute("COMMIT")
        except Exception:
            target_conn.execute("ROLLBACK")
            raise
        if target_conn.execute("PRAGMA quick_check").fetchone()[0] != "ok":
            raise eh.HelperError("自动入库后汇总库 quick_check 未通过。")
    finally:
        target_conn.close()
        src_conn.close()
    return {
        "ok": True,
        "aggregate_library": str(Path(aggregate_library).resolve()),
        "source_library": str(Path(source_library).resolve()),
        "requested": len(wanted),
        "added": added,
        "duplicates": duplicates,
        "missing": missing,
        "skipped_no_key": skipped_no_key,
        "before_records": len(target_records),
        "after_records": len(eh.read_library(target_sdb)),
    }


def run_native_workflow(
    document_path: str | Path,
    library_path: str | Path,
    output_dir: str | Path,
    *,
    paper_label: str | None = None,
    style_name: str | None = None,
    aggregate_library: str | Path | None = None,
) -> dict[str, Any]:
    """Analyze -> preview -> comment citations -> native -> unused notes."""
    source = Path(document_path).expanduser().resolve()
    out = Path(output_dir).expanduser().resolve()
    out.mkdir(parents=True, exist_ok=True)
    analysis, context = eh.analyze_document(source, library_path)
    stem = source.stem
    preview_path = out / f"{stem}.endnote-preview.docx"
    preview_info = eh.prepare_preview(source, analysis, preview_path, matches=context["matches"])
    analysis["preview"] = preview_info
    analysis["action"] = "native"

    comments = apply_comment_citations(preview_path, analysis, library_path)
    if style_name:
        set_document_style(preview_path, style_name)
    native = native_format(preview_path, library_path, analysis, out)
    analysis["native"] = native

    cited = {int(value) for value in re.findall(r"#(\d+)", " ".join(c["temp_citation"] for c in analysis["citations"]))}
    original_refs = analysis["references"]
    unused = [ref for ref in original_refs if ref.get("rec_number") not in cited]
    label = paper_label or stem
    unused_mark = mark_unused_in_library_zip(
        Path(native["native_library_zip"]),
        [ref["rec_number"] for ref in unused if ref.get("rec_number") is not None],
        label,
    )
    unused_path = out / f"{stem}.unused-references.json"
    unused_path.write_text(
        json.dumps({"paper": label, "unused": unused, "library_mark": unused_mark}, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    native["library_zip_sha256"] = eh.sha256_file(Path(native["native_library_zip"]))
    native["unused_references"] = len(unused)
    native["unused_mark_count"] = unused_mark["marked"]
    native["unused_references_file"] = str(unused_path)
    analysis["unused_references"] = [
        {
            "number": ref.get("number"),
            "rec_number": ref.get("rec_number"),
            "title": ref.get("record_title") or ref.get("title"),
            "raw": ref.get("raw"),
        }
        for ref in unused
    ]
    aggregate: dict[str, Any] | None = None
    if aggregate_library:
        try:
            aggregate = merge_records_into_aggregate(aggregate_library, library_path, sorted(cited))
            analysis["aggregate_ingest"] = aggregate
        except Exception as error:  # conversion already succeeded; report the merge failure visibly
            aggregate = {"ok": False, "error": f"{type(error).__name__}: {error}", "aggregate_library": str(aggregate_library)}
            analysis["aggregate_ingest"] = aggregate
    analysis["outputs"] = {
        "directory": str(out),
        "analysis_json": str(out / "analysis.json"),
        "report_md": str(out / "report.md"),
        "preview_docx": str(preview_path),
        "native_docx": native["native_docx"],
        "native_library_zip": native["native_library_zip"],
    }
    analysis["next_step"] = {
        "status": "native-complete",
        "native_fields_written": True,
        "native_docx": native["native_docx"],
    }
    (out / "analysis.json").write_text(
        json.dumps(eh._public_analysis(analysis), ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
    )
    eh.write_report(analysis, out / "report.md", preview_info)
    return {
        "ok": True,
        "analysis": analysis,
        "native": native,
        "comments": comments,
        "unused": unused,
        "aggregate": aggregate,
        "outputs": analysis["outputs"],
    }


def extract_text_from_file(path: str | Path) -> str:
    value = Path(path).expanduser().resolve()
    suffix = value.suffix.casefold()
    if suffix == ".docx":
        doc = Document(value)
        parts = [paragraph.text for paragraph in doc.paragraphs]
        for table in doc.tables:
            for row in table.rows:
                parts.extend(cell.text for cell in row.cells)
        return "\n".join(parts)
    if suffix == ".pdf":
        from pypdf import PdfReader

        reader = PdfReader(str(value))
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    if suffix == ".html" or suffix == ".htm":
        from lxml import html as lxml_html

        root = lxml_html.fromstring(value.read_bytes())
        for bad in root.xpath("//script|//style"):
            bad.drop_tree()
        title = root.xpath("string(//title)") or ""
        body = root.text_content() or ""
        return (title + "\n" + body).strip()
    return value.read_text(encoding="utf-8-sig", errors="replace")


def _compact_result(result: dict[str, Any]) -> dict[str, Any]:
    native = result["native"]
    unused = result["unused"]
    comments = result["comments"]
    return {
        "ok": True,
        "native": native,
        "comments": {
            "total": comments.get("total", 0),
            "accepted_count": comments.get("accepted_count", 0),
            "accepted": comments.get("accepted", []),
            "skipped": comments.get("skipped", []),
        },
        "unused": {
            "count": len(unused),
            "references": [
                {"number": ref.get("number"), "rec_number": ref.get("rec_number"), "title": ref.get("record_title") or ref.get("title")}
                for ref in unused
            ],
            "file": native.get("unused_references_file"),
            "library_mark_count": native.get("unused_mark_count"),
        },
        "aggregate": result.get("aggregate"),
        "outputs": result["outputs"],
    }


def main(argv: list[str] | None = None) -> int:
    import argparse

    parser = argparse.ArgumentParser()
    sub = parser.add_subparsers(dest="action", required=True)
    text_parser = sub.add_parser("extract-text")
    text_parser.add_argument("path")
    native_parser = sub.add_parser("native")
    native_parser.add_argument("--document", required=True)
    native_parser.add_argument("--library", required=True)
    native_parser.add_argument("--output", required=True)
    native_parser.add_argument("--style")
    native_parser.add_argument("--paper-label")
    native_parser.add_argument("--aggregate-library")
    args = parser.parse_args(argv)
    try:
        if args.action == "extract-text":
            print(json.dumps({"ok": True, "text": extract_text_from_file(args.path)}, ensure_ascii=False))
            return 0
        result = run_native_workflow(
            args.document,
            args.library,
            args.output,
            paper_label=args.paper_label,
            style_name=args.style,
            aggregate_library=args.aggregate_library,
        )
        print(json.dumps(_compact_result(result), ensure_ascii=False))
        return 0
    except eh.HelperError as error:
        print(json.dumps({"ok": False, "error": str(error)}, ensure_ascii=False))
        return 2
    except Exception as error:
        print(json.dumps({"ok": False, "error": f"{type(error).__name__}: {error}"}, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())

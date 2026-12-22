#!/usr/bin/env python3
"""Native Word/EndNote action for the DSH EndNote helper.

This module is imported only after endnote_helper is fully initialised.  It
keeps the deterministic analysis/preview code small and puts the Windows-only
Word COM + EndNote CWYW orchestration in one bounded place.
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any

from docx import Document
from lxml import etree

import endnote_helper as eh


W_NS = eh.W_NS
W_P = eh.W_P
W_FLDCHAR = eh.W_FLDCHAR
W_FLDCHARTYPE = eh.W_FLDCHARTYPE
W_INSTR = eh.W_INSTR
W_FLDDATA = "{%s}fldData" % W_NS
W_SECTPR = "{%s}sectPr" % W_NS
W_DRAWING = "{%s}drawing" % W_NS
W_PICT = "{%s}pict" % W_NS
W_OBJECT = "{%s}object" % W_NS
W_BR = "{%s}br" % W_NS
W_HYPERLINK = "{%s}hyperlink" % W_NS

WORDPROCESSES = ("WINWORD.EXE", "EndNote.exe", "EndNotechs.exe")
WORD_ONLY = ("WINWORD.EXE",)
ENDNOTE_ONLY = ("EndNote.exe", "EndNotechs.exe")
ZOTERO_SUFFIX = ".endnote-helper-temp-disabled"


def _ps1_path() -> Path:
    return Path(__file__).resolve().with_name("native_word.ps1")


def _powershell() -> str:
    candidate = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    if candidate.is_file():
        return str(candidate)
    found = shutil.which("powershell.exe")
    if found:
        return found
    raise eh.HelperError("找不到 Windows PowerShell，无法调用 Word COM 的原生 EndNote 格式化。")


def _tasklist_path() -> str:
    candidate = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "tasklist.exe"
    return str(candidate) if candidate.is_file() else (shutil.which("tasklist.exe") or "tasklist.exe")


def _taskkill_path() -> str:
    candidate = Path(os.environ.get("SystemRoot", r"C:\Windows")) / "System32" / "taskkill.exe"
    return str(candidate) if candidate.is_file() else (shutil.which("taskkill.exe") or "taskkill.exe")


def _process_ids(images: tuple[str, ...]) -> dict[str, list[int]]:
    """Return image-name (casefolded) -> active PIDs using tasklist."""
    output = subprocess.run(
        [_tasklist_path(), "/FO", "CSV", "/NH"],
        capture_output=True,
        text=True,
        encoding="mbcs",
        errors="replace",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        timeout=20,
    )
    wanted = {image.casefold() for image in images}
    found: dict[str, list[int]] = {}
    for line in output.stdout.splitlines():
        match = re.match(r'\s*"([^"]+\.exe)","(\d+)"', line, re.IGNORECASE)
        if match and match.group(1).casefold() in wanted:
            found.setdefault(match.group(1).casefold(), []).append(int(match.group(2)))
    return found


def _require_no_gui_processes() -> None:
    active = _process_ids(WORDPROCESSES)
    if active:
        names = ", ".join(sorted(active))
        raise eh.HelperError(
            "原生格式化需要先关闭已打开的 Word 和 EndNote，再调用 native。"
            f"当前仍在运行：{names}。为避免把用户文档或原始库作为应用状态操作，脚本不会结束已有进程。"
        )


def _kill_pids(pids: list[int]) -> None:
    if not pids:
        return
    subprocess.run(
        [_taskkill_path(), "/F", "/T", *sum((["/PID", str(pid)] for pid in pids), [])],
        capture_output=True,
        text=True,
        encoding="mbcs",
        errors="replace",
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        timeout=20,
    )


def _cleanup_new_words(before: set[int]) -> list[int]:
    current = set(_process_ids(WORD_ONLY).get("winword.exe", []))
    leftover = sorted(current - before)
    if leftover:
        _kill_pids(leftover)
    return leftover


def _find_endnote_exe() -> Path:
    candidates: list[Path] = []
    for key in ("DSH_ENDNOTE_EXE",):
        value = os.environ.get(key)
        if value:
            candidates.append(Path(value))
    for root_key in ("ProgramFiles(x86)", "ProgramFiles"):
        root = os.environ.get(root_key)
        if root:
            root_path = Path(root)
            candidates.extend(
                [
                    root_path / "EndNotechs.exe",
                    root_path / "EndNote.exe",
                    root_path / "EndNote" / "EndNote.exe",
                    root_path / "EndNotechs" / "EndNotechs.exe",
                ]
            )
    found = shutil.which("EndNotechs.exe") or shutil.which("EndNote.exe")
    if found:
        candidates.append(Path(found))
    for candidate in candidates:
        if candidate.is_file():
            return candidate.resolve()
    raise eh.HelperError(
        "找不到 EndNote 桌面程序。可设置环境变量 DSH_ENDNOTE_EXE 指向 EndNote.exe 或 EndNotechs.exe。"
    )


def _resolve_library_enl(value: str | Path) -> Path:
    raw = Path(value).expanduser().resolve()
    candidates: list[Path] = []
    if raw.is_file() and raw.suffix.casefold() == ".enl":
        candidates.append(raw)
    elif raw.is_dir() and raw.name.casefold().endswith(".data"):
        candidates.append(raw.with_name(raw.name[:-5] + ".enl"))
    elif raw.is_dir():
        candidates.extend(sorted(raw.glob("*.enl")))
    elif raw.is_file() and raw.name.casefold() == "sdb.eni":
        for ancestor in raw.parents:
            if ancestor.name.casefold().endswith(".data"):
                candidates.append(ancestor.with_name(ancestor.name[:-5] + ".enl"))
                break
    for candidate in candidates:
        if candidate.is_file():
            return candidate
    raise eh.HelperError(
        "原生 action 需要一个真实的 EndNote .enl 库文件（可传 .enl、它的 .Data 目录或 .Data/sdb/sdb.eni）。"
        f"无法从 {raw} 定位 .enl。"
    )


def _data_dir_for(enl: Path) -> Path:
    return enl.with_name(enl.name[:-4] + ".Data")


class _ZoteroTemplateGuard:
    """Temporarily move Zotero's Word startup template, then restore it.

    Word and the installed Zotero template conflict on this host: starting Word
    by COM crashes inside the add-in before a document can be opened.  The
    validated workaround is to move just that startup template for the native
    Word run; the user's template is restored in ``finally`` and its hash is
    verified.  Nothing is deleted.
    """

    def __init__(self) -> None:
        startup = Path(os.environ.get("APPDATA", "")) / "Microsoft" / "Word" / "STARTUP"
        self.source = startup / "Zotero.dotm"
        self.disabled = startup / ("Zotero.dotm" + ZOTERO_SUFFIX)
        self.moved = False
        self.ever_moved = False
        self.hash_before = ""

    @property
    def status(self) -> str:
        return "temporarily_moved_then_restored" if self.ever_moved else "not_present"

    def move(self) -> None:
        if not self.source.exists():
            return
        if self.disabled.exists():
            raise eh.HelperError(
                f"发现上次可能遗留的临时 Zotero 启动模板：{self.disabled}。"
                "请先确认并恢复它，再调用 native；脚本不会覆盖已有文件。"
            )
        self.hash_before = eh.sha256_file(self.source)
        self.source.rename(self.disabled)
        self.moved = True
        self.ever_moved = True

    def restore(self) -> None:
        if not self.moved:
            return
        if not self.disabled.exists():
            raise eh.HelperError(f"临时 Zotero 模板不在预期位置：{self.disabled}")
        self.disabled.replace(self.source)
        self.moved = False
        if eh.sha256_file(self.source) != self.hash_before:
            raise eh.HelperError("Zotero Word 启动模板已恢复，但 SHA-256 与移动前不一致；请人工核对。")


def _field_records(doc: Any) -> list[dict[str, Any]]:
    """Parse top-level Word fields, including nested EndNote DATA payloads.

    Word records a large merged EndNote citation as an outer EN.CITE field with
    a nested EN.CITE.DATA field.  The nested payload is stored as Base64 XML in
    w:fldData (usually twice, on the begin and end field characters).  Joining
    all instruction fragments at every depth, plus decoding fldData, gives the
    same traveling-library XML as the inline case.
    """
    fields: list[dict[str, Any]] = []
    depth = 0
    current: dict[str, Any] | None = None
    paragraph_elements = [paragraph._p for paragraph in doc.paragraphs]
    try:
        paragraph_elements.extend(info["element"] for info in eh._note_paragraphs(doc, len(paragraph_elements)))
    except Exception:
        pass
    for index, paragraph_element in enumerate(paragraph_elements):
        for element in paragraph_element.iter():
            if element.tag == W_FLDCHAR:
                kind = element.get(W_FLDCHARTYPE)
                if kind == "begin":
                    depth += 1
                    if depth == 1:
                        current = {"start_para": index, "end_para": None, "instr": [], "data": []}
                elif kind == "end":
                    if depth == 1 and current is not None:
                        current["end_para"] = index
                        fields.append(current)
                        current = None
                    depth -= 1
            elif element.tag == W_INSTR and depth >= 1 and current is not None:
                current["instr"].append(element.text or "")
            elif element.tag == W_FLDDATA and depth >= 1 and current is not None:
                encoded = (element.text or "").strip()
                if encoded:
                    try:
                        current["data"].append(base64.b64decode(encoded).decode("utf-8"))
                    except Exception:
                        current["data"].append("")
    for field in fields:
        field["code"] = "".join(field["instr"]).strip()
        if field["code"].startswith("ADDIN EN.CITE.DATA"):
            field["kind"] = "EN.CITE.DATA"
        elif field["code"].startswith("ADDIN EN.CITE"):
            field["kind"] = "EN.CITE"
        elif field["code"].startswith("ADDIN EN.REFLIST"):
            field["kind"] = "EN.REFLIST"
        else:
            field["kind"] = "other"
    return fields


def _field_payload(field: dict[str, Any]) -> str:
    raw = field["code"] if "<EndNote" in field["code"] else "".join(field["data"])
    match = re.search(r"<EndNote>.*?</EndNote>", raw, re.DOTALL)
    return match.group(0) if match else ""


def _link_stats(doc: Any) -> dict[str, int]:
    """Count hyperlinks whether Word stores them as fields or w:hyperlink."""
    fields = _field_records(doc)
    other_fields = [field for field in fields if field["kind"] == "other"]
    hyperlink_fields = sum(1 for field in other_fields if field["code"].upper().startswith("HYPERLINK"))
    return {
        "other_fields": len(other_fields),
        "other_nonhyperlink_fields": len(other_fields) - hyperlink_fields,
        "hyperlink_fields": hyperlink_fields,
        "hyperlink_elements": sum(1 for _ in doc.element.iter(W_HYPERLINK)),
    }


def _numbers_from_display(label: str) -> list[int] | None:
    match = re.search(r"\[\s*([0-9,;–—\-\s]+)\s*\]", label or "")
    if not match or not match.group(1).strip():
        return None
    pieces = [part.strip() for part in re.split(r"[,;]", match.group(1)) if part.strip()]
    numbers: list[int] = []
    for piece in pieces:
        if piece.isdigit():
            numbers.append(int(piece))
            continue
        ranged = re.fullmatch(r"(\d+)\s*[-–—]\s*(\d+)", piece)
        if not ranged:
            return None
        low, high = int(ranged.group(1)), int(ranged.group(2))
        if low > high or high - low > 500:
            return None
        numbers.extend(range(low, high + 1))
    return list(dict.fromkeys(numbers))


def _clear_if_plain_empty(paragraph: Any) -> bool:
    """True for an empty paragraph that carries no field/section/drawing."""
    if paragraph.text.strip():
        return False
    for tag in (W_SECTPR, W_FLDCHAR, W_DRAWING, W_PICT, W_OBJECT, W_BR):
        if paragraph._p.find(".//" + tag) is not None:
            return False
    return True


def _build_native_input(preview_path: Path, work_input: Path, analysis: dict[str, Any]) -> dict[str, Any]:
    """Remove the old static reference list (and a plain blank after it).

    The old entries must be top-level body paragraphs for this action; the
    preview (and sample source) has that shape.  The reference heading remains.
    Removing the plain separator after the list gives the moved bibliographic
    field's own closing paragraph the same place, keeping the surrounding
    document paragraph flow intact.
    """
    doc = Document(preview_path)
    infos = eh._iter_paragraphs(doc)
    section = eh.find_reference_section(infos)
    if section is None:
        raise eh.HelperError("无法在预览中定位编号参考文献表，原生 action 未执行。")
    if section.get("fallback_detection"):
        raise eh.HelperError(
            "原生 action 需要明确的 References/参考文献 标题，才能把 EndNote 书目放回原位置；"
            "本次只找到无标题的编号条目段，未继续。"
        )
    expected_numbers = [entry["number"] for entry in section["entries"]]
    if expected_numbers != [ref["number"] for ref in analysis["references"]]:
        raise eh.HelperError("预览中的参考文献编号与分析结果不一致，原生 action 未执行。")

    heading_info = infos[section["heading_index"]]
    heading = heading_info["element"]
    body = doc.element.body
    if heading.getparent() is not body:
        raise eh.HelperError(" References 标题不在文档正文顶层，当前原生 action 无法安全移动书目。")
    entries = [infos[entry["paragraph_index"]]["element"] for entry in section["entries"]]
    if any(entry.getparent() is not body for entry in entries):
        raise eh.HelperError("参考文献条目不是正文顶层段落（例如位于表格或文本框中），当前原生 action 不支持。")
    top_index_by_element = {id(p._p): i for i, p in enumerate(doc.paragraphs)}
    heading_top_index = top_index_by_element.get(id(heading))
    if heading_top_index is None:
        raise eh.HelperError("无法在顶层段落中定位 References 标题，原生 action 未执行。")

    after = entries[-1].getnext()
    after_info = next((info for info in infos if info["element"] is after), None)
    removed_blank_after_refs = False
    if after_info is not None and _clear_if_plain_empty(after_info["paragraph"]):
        after.getparent().remove(after)
        removed_blank_after_refs = True

    for entry in entries:
        entry.getparent().remove(entry)
    doc.save(work_input)
    result = {
        "heading_text": section["heading"],
        "heading_top_index": heading_top_index,
        "preformat_paragraphs": len(Document(work_input).paragraphs),
        "removed_entries": len(entries),
        "removed_plain_blank_after_refs": removed_blank_after_refs,
    }
    return result


def _stage_library(enl_path: Path, staging: Path) -> Path:
    data_dir = _data_dir_for(enl_path)
    if not data_dir.is_dir() or not (data_dir / "sdb" / "sdb.eni").is_file():
        raise eh.HelperError(f"EndNote 库缺少完整的 .Data/sdb/sdb.eni：{enl_path}")
    staging.mkdir(parents=True, exist_ok=True)
    staged_enl = staging / enl_path.name
    staged_data = staging / (enl_path.name[:-4] + ".Data")
    shutil.copy2(enl_path, staged_enl)
    shutil.copytree(data_dir, staged_data)
    if eh.sha256_file(staged_enl) != eh.sha256_file(enl_path):
        raise eh.HelperError("隔离库 .enl 复制校验失败，原生 action 未执行。")
    return staged_enl


def _run_word_format(work_input: Path, work_dir: Path, word_before: set[int]) -> dict[str, Any]:
    result_path = work_dir / "word-result.json"
    stdout_path = work_dir / "word.stdout.log"
    stderr_path = work_dir / "word.stderr.log"
    command = [
        _powershell(),
        "-NoLogo",
        "-NoProfile",
        "-NonInteractive",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(_ps1_path()),
        "-Docx",
        str(work_input),
        "-ResultPath",
        str(result_path),
    ]
    try:
        completed = subprocess.run(
            command,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=240,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except subprocess.TimeoutExpired as error:
        stdout_path.write_text(error.stdout or "", encoding="utf-8", errors="replace")
        stderr_path.write_text(error.stderr or "", encoding="utf-8", errors="replace")
        raise eh.HelperError(
            "Word/EndNote 原生格式化超过 240 秒未返回。通常是 EndNote 样式不可用、"
            "Word 弹出对话框或加载项冲突；已清理本次启动的 Word 进程。"
        ) from error
    finally:
        _cleanup_new_words(word_before)
    stdout_path.write_text(completed.stdout or "", encoding="utf-8", errors="replace")
    stderr_path.write_text(completed.stderr or "", encoding="utf-8", errors="replace")
    result: dict[str, Any] = {}
    if result_path.is_file():
        try:
            result = json.loads(result_path.read_text(encoding="utf-8-sig"))
        except Exception as error:
            raise eh.HelperError(f"Word 原生步骤的返回信息无法读取：{error}。日志：{stdout_path}") from error
    if completed.returncode != 0 or not result.get("ok"):
        detail = str(result.get("error") or completed.stderr or completed.stdout or "Word 原生步骤失败").strip()
        raise eh.HelperError(f"Word/EndNote 原生格式化失败：{detail[:700]}。日志：{stdout_path}")
    return result


def _launch_endnote(exe: Path, library: Path) -> subprocess.Popen[bytes]:
    process = subprocess.Popen(
        [str(exe), str(library)],
        cwd=str(library.parent),
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    deadline = time.time() + 9.0
    while time.time() < deadline:
        if process.poll() is not None:
            raise eh.HelperError(
                f"EndNote 启动后立即退出（退出码 {process.returncode}）。请确认它以当前桌面用户正常运行，"
                "当前 DSH 权限足以启动桌面应用，并且隔离库路径可打开。"
            )
        time.sleep(0.5)
    return process


def _stop_process(process: subprocess.Popen[bytes] | None) -> None:
    if process is None:
        return
    try:
        if process.poll() is None:
            process.terminate()
            try:
                process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait(timeout=5)
    except Exception:
        pass


def _clean_extra_paragraphs_before_reflist(doc: Any, expected_before: int) -> None:
    """Drop empty paragraphs EndNote introduced after the previous last one."""
    fields = [field for field in _field_records(doc) if field["kind"] == "EN.REFLIST"]
    if len(fields) != 1:
        raise eh.HelperError(f"原生格式化后应有 1 个 EN.REFLIST 字段，实际 {len(fields)} 个。")
    start = fields[0]["start_para"]
    paras = doc.paragraphs
    remove: list[int] = []
    cursor = start - 1
    while cursor >= expected_before and cursor >= 0 and not paras[cursor].text.strip():
        remove.append(cursor)
        cursor -= 1
    if remove:
        for index in sorted(remove, reverse=True):
            element = paras[index]._p
            element.getparent().remove(element)


def _bibliography_field(doc: Any) -> dict[str, Any]:
    fields = [field for field in _field_records(doc) if field["kind"] == "EN.REFLIST"]
    if len(fields) != 1:
        raise eh.HelperError(f"最终稿中应有 1 个 EN.REFLIST 字段，实际 {len(fields)} 个。")
    return fields[0]


def _move_bibliography_under_heading(doc: Any, heading_top_index: int, heading_text: str) -> None:
    paras = doc.paragraphs
    if heading_top_index >= len(paras) or eh._normalize_heading(paras[heading_top_index].text) != eh._normalize_heading(heading_text):
        raise eh.HelperError("格式化后 References 标题的段落位置或文字发生了变化，拒绝移动书目。")
    field = _bibliography_field(doc)
    start, end = field["start_para"], field["end_para"]
    block = [paras[index]._p for index in range(start, end + 1)]
    heading = paras[heading_top_index]._p
    for element in block:
        element.getparent().remove(element)
    anchor = heading
    for element in block:
        anchor.addnext(element)
        anchor = element


def _read_document_variables(path: Path) -> dict[str, str]:
    variables: dict[str, str] = {}
    with zipfile.ZipFile(path) as archive:
        try:
            root = etree.fromstring(archive.read("word/settings.xml"))
        except KeyError:
            return variables
    for element in root.iter("{%s}docVar" % W_NS):
        name = element.get("{%s}name" % W_NS)
        value = element.get("{%s}val" % W_NS)
        if name and value is not None:
            variables[name] = value
    return variables


def _layout_from_doc_vars(variables: dict[str, str]) -> dict[str, str]:
    result = {"style": "", "library": "", "db_id": ""}
    try:
        layout = etree.fromstring(variables.get("EN.Layout", ""))
        result["style"] = (layout.findtext("Style") or "").strip()
    except Exception:
        pass
    try:
        libraries = etree.fromstring(variables.get("EN.Libraries", ""))
        item = next((node for node in libraries.iter() if node.tag == "item"), None)
        if item is not None:
            result["db_id"] = item.get("db-id") or ""
            result["library"] = ((item.text or "").splitlines()[0]).strip()
    except Exception:
        pass
    return result


def _validate_citations(doc: Any, analysis: dict[str, Any]) -> dict[str, Any]:
    expected_groups = [
        [int(value) for value in re.findall(r"#(\d+)", citation.get("temp_citation") or "")]
        for citation in analysis["citations"]
    ]
    if not expected_groups or any(not group for group in expected_groups):
        raise eh.HelperError("存在没有临时引文的引文组，无法验证原生格式化。")
    fields = _field_records(doc)
    cite_fields = [field for field in fields if field["kind"] == "EN.CITE"]
    if len(cite_fields) != len(expected_groups):
        raise eh.HelperError(
            f"原生格式化产生了 {len(cite_fields)} 个顶层 EN.CITE 域，但应有 {len(expected_groups)} 个。"
        )

    problems: list[str] = []
    groups: list[list[int]] = []
    displays: list[str] = []
    display_matches = 0
    type_counts: Counter[str] = Counter()
    nested_data_fields = 0
    malformed_authors = 0
    missing_records = 0
    missing_payload = 0
    cite_count = 0
    for field_index, (field, expected) in enumerate(zip(cite_fields, expected_groups)):
        if "ADDIN EN.CITE.DATA" in field["code"]:
            nested_data_fields += 1
        payload = _field_payload(field)
        if not payload:
            missing_payload += 1
            groups.append([])
            displays.append("")
            problems.append(f"第 {field_index + 1} 组引文缺少 traveling library 数据")
            continue
        try:
            root = etree.fromstring(payload)
        except Exception as error:
            groups.append([])
            displays.append("")
            problems.append(f"第 {field_index + 1} 组引文 XML 无法解析：{error}")
            continue
        bits: list[int] = []
        display = ""
        for cite in root.findall("Cite"):
            cite_count += 1
            try:
                rec = int(cite.findtext("RecNum") or "")
            except ValueError:
                problems.append(f"第 {field_index + 1} 组引文缺少 RecNum")
                continue
            bits.append(rec)
            if not display:
                display = cite.findtext("DisplayText") or ""
            record = cite.find("record")
            if record is None:
                missing_records += 1
                continue
            ref_type = record.find("ref-type")
            type_counts[(ref_type.get("name") if ref_type is not None else "") or "(missing)"] += 1
            for author in record.findall("./contributors/authors/author"):
                text = author.text or ""
                if "\r" in text or "\n" in text:
                    malformed_authors += 1
        groups.append(bits)
        displays.append(display)
        if sorted(bits) != sorted(expected):
            problems.append(f"第 {field_index + 1} 组引文记录号 {bits} 与分析结果 {expected} 不一致")
        display_numbers = _numbers_from_display(display)
        if display_numbers is not None and sorted(display_numbers) == sorted(expected):
            display_matches += 1
    if missing_payload:
        problems.append(f"{missing_payload} 组引文缺少数据载荷")
    if missing_records:
        problems.append(f"{missing_records} 条引文缺少 record 数据")
    if malformed_authors:
        problems.append(
            f"{malformed_authors} 个作者字段包含换行符；EndNote 库的作者分隔符或参考类型很可能有误，"
            "会生成合并作者的错误书目（请用修正过的隔离库副本）"
        )
    if problems:
        raise eh.HelperError("原生格式化自检未通过：" + "；".join(problems[:6]) + (f" 等 {len(problems)} 项" if len(problems) > 6 else ""))
    return {
        "cite_fields": len(cite_fields),
        "nested_data_fields": nested_data_fields,
        "other_fields": sum(1 for field in fields if field["kind"] == "other"),
        "bibliography_fields": sum(1 for field in fields if field["kind"] == "EN.REFLIST"),
        "citation_cite_elements": cite_count,
        "record_occurrences": sum(len(bits) for bits in groups),
        "unique_records": len({value for bits in groups for value in bits}),
        "expected_unique_records": len({value for group in expected_groups for value in group}),
        "reference_type_counts": dict(sorted(type_counts.items())),
        "display_matches_source": display_matches == len(groups),
        "groups": groups,
        "displays": displays,
    }


def _validate_final_document(
    doc: Any,
    analysis: dict[str, Any],
    heading_top_index: int,
    original_preview_paragraphs: int,
    docx_path: Path,
) -> dict[str, Any]:
    stats = _validate_citations(doc, analysis)
    bibliography = _bibliography_field(doc)
    paras = doc.paragraphs
    if bibliography["start_para"] != heading_top_index + 1:
        raise eh.HelperError(
            "EndNote 书目没有紧跟在 References 标题后，原生 action 不会交付位置错误的文档。"
        )
    entries = [p for p in paras[bibliography["start_para"]:bibliography["end_para"] + 1] if p.text.strip()]
    if stats["unique_records"] != stats["expected_unique_records"]:
        raise eh.HelperError(
            f"原生引文包含 {stats['unique_records']} 个唯一记录号，但分析预期 {stats['expected_unique_records']} 个。"
        )
    # The final bibliography follows the citations, so references that are in
    # the static list but never cited are intentionally not counted here.
    expected_entries = stats["unique_records"]
    if len(entries) != expected_entries:
        raise eh.HelperError(
            f"EN.REFLIST 内有 {len(entries)} 条非空书目段落，预期 {expected_entries} 条。"
        )
    nums: list[int] = []
    for paragraph in entries:
        match = re.match(r"^\s*(\d+)[.)\t]", paragraph.text)
        if match:
            nums.append(int(match.group(1)))
    numbered_sequence = nums == list(range(1, expected_entries + 1))
    variables = _read_document_variables(docx_path)
    layout = _layout_from_doc_vars(variables)
    return {
        **stats,
        "bibliography_entries": len(entries),
        "bibliography_numbered_sequence": numbered_sequence,
        "final_paragraphs": len(paras),
        "preview_paragraphs": original_preview_paragraphs,
        "document_style": layout["style"],
        "document_library": layout["library"],
        "document_db_id": layout["db_id"],
    }


def _zip_library(staging: Path, target: Path) -> None:
    target.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as archive:
        for item in sorted(staging.rglob("*")):
            if item.is_file():
                archive.write(item, item.relative_to(staging))


def native_format(
    preview_path: Path,
    library_path: str | Path,
    analysis: dict[str, Any],
    output_dir: Path,
) -> dict[str, Any]:
    """Create a separate native-field DOCX from the prepared preview."""
    if sys.platform != "win32":
        raise eh.HelperError("native action 只支持 Windows + Microsoft Word + EndNote 桌面版。")
    if analysis["summary"]["matched_references"] != analysis["summary"]["references"]:
        raise eh.HelperError("仍有参考文献没有唯一匹配到 EndNote 记录，不能执行 native。")
    if any(not citation.get("temp_citation") for citation in analysis["citations"]):
        raise eh.HelperError("仍有引文无法生成 EndNote 临时引文，不能执行 native。")
    if analysis.get("reference_section", {}).get("fallback_detection"):
        raise eh.HelperError("native 需要明确的 References/参考文献 标题，不能使用无标题的备用识别结果。")

    enl = _resolve_library_enl(library_path)
    source_document = Path(analysis["document"]["path"])
    source_sdb = eh.find_sdb_path(library_path)
    source_document_hash = eh.sha256_file(source_document)
    source_library_hash = eh.sha256_file(source_sdb)
    endnote_exe = _find_endnote_exe()
    ps1 = _ps1_path()
    if not ps1.is_file():
        raise eh.HelperError(f"插件缺少 Word 原生格式化脚本：{ps1}")
    _require_no_gui_processes()
    word_before = set(_process_ids(WORD_ONLY).get("winword.exe", []))
    output_dir = output_dir.expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    stem = analysis["document"]["path"]
    stem = Path(stem).stem
    work_dir = Path(tempfile.mkdtemp(prefix=f".{stem}.endnote-native-", dir=output_dir))
    zotero = _ZoteroTemplateGuard()
    endnote_process: subprocess.Popen[bytes] | None = None
    success = False
    try:
        preview_document = Document(preview_path)
        original_preview_paragraphs = len(preview_document.paragraphs)
        link_stats_before = _link_stats(preview_document)

        input_info = _build_native_input(preview_path, work_dir / "native-input.docx", analysis)
        staged_dir = work_dir / "library"
        staged_enl = _stage_library(enl, staged_dir)
        zotero.move()
        endnote_process = _launch_endnote(endnote_exe, staged_enl)
        _run_word_format(work_dir / "native-input.docx", work_dir, word_before)
        _stop_process(endnote_process)
        endnote_process = None
        zotero.restore()

        doc = Document(work_dir / "native-input.docx")
        _clean_extra_paragraphs_before_reflist(doc, input_info["preformat_paragraphs"])
        prelim = _validate_citations(doc, analysis)
        if not prelim["bibliography_fields"]:
            raise eh.HelperError("Word 原生步骤没有生成 EN.REFLIST 书目域。")
        _move_bibliography_under_heading(doc, input_info["heading_top_index"], input_info["heading_text"])
        work_final = work_dir / "native-final.docx"
        doc.save(work_final)

        final_doc = Document(work_final)
        final_stats = _validate_final_document(
            final_doc, analysis, input_info["heading_top_index"], original_preview_paragraphs, work_final
        )
        link_stats_after = _link_stats(final_doc)
        if link_stats_after["other_nonhyperlink_fields"] != link_stats_before["other_nonhyperlink_fields"]:
            raise eh.HelperError(
                "原生稿的非 EndNote、非超链接域数量发生了变化"
                f"（{link_stats_before['other_nonhyperlink_fields']} → {link_stats_after['other_nonhyperlink_fields']}）。"
            )
        if link_stats_after["hyperlink_elements"] + link_stats_after["hyperlink_fields"] != (
            link_stats_before["hyperlink_elements"] + link_stats_before["hyperlink_fields"]
        ):
            raise eh.HelperError(
                "原生稿的超链接数量与原预览不一致"
                f"（{link_stats_before['hyperlink_fields'] + link_stats_before['hyperlink_elements']} → "
                f"{link_stats_after['hyperlink_fields'] + link_stats_after['hyperlink_elements']}）。"
            )
        final_path = output_dir / f"{stem}.endnote-native.docx"
        shutil.copy2(work_final, final_path)
        zip_path = output_dir / f"{stem}.endnote-native-library.zip"
        _zip_library(staged_dir, zip_path)
        if eh.sha256_file(source_document) != source_document_hash:
            raise eh.HelperError("原生 action 检测到输入论文在运行期间发生变化；不交付本次结果。")
        if eh.sha256_file(source_sdb) != source_library_hash:
            raise eh.HelperError("原生 action 检测到输入库数据库在运行期间发生变化；不交付本次结果。")
        success = True

        selected_style = final_stats.get("document_style") or ""
        warnings: list[str] = []
        if not final_stats["display_matches_source"] and not analysis.get("renumbered_expected"):
            warnings.append(
                "EndNote 当前输出样式显示的文字编号与源稿的 [n] 编号不同（可以正常更新，但请确认样式是否符合目标期刊）。"
            )
        return {
            "native_docx": str(final_path),
            "native_library_zip": str(zip_path),
            "library_name": staged_enl.stem,
            "selected_style": selected_style,
            "zotero_template_guard": zotero.status,
            "source_paragraphs": original_preview_paragraphs,
            "input_paragraphs": input_info["preformat_paragraphs"],
            "removed_reference_entries": input_info["removed_entries"],
            "removed_plain_blank_after_refs": input_info["removed_plain_blank_after_refs"],
            "other_nonhyperlink_fields_before": link_stats_before["other_nonhyperlink_fields"],
            "other_nonhyperlink_fields_after": link_stats_after["other_nonhyperlink_fields"],
            "hyperlink_fields_before": link_stats_before["hyperlink_fields"],
            "hyperlink_fields_after": link_stats_after["hyperlink_fields"],
            "hyperlink_elements_before": link_stats_before["hyperlink_elements"],
            "hyperlink_elements_after": link_stats_after["hyperlink_elements"],
            "native_sha256": eh.sha256_file(final_path),
            "library_zip_sha256": eh.sha256_file(zip_path),
            "input_document_unchanged": True,
            "input_library_unchanged": True,
            "warnings": warnings,
            **{key: value for key, value in final_stats.items() if key not in ("groups", "displays")},
        }
    except eh.HelperError as error:
        # Keep the work dir with logs for debugging.  It only contains copies
        # and generated files, never the source or original library.
        raise eh.HelperError(f"{error}。原生临时目录保留用于诊断：{work_dir}") from error
    except Exception as error:
        raise eh.HelperError(
            f"native action 未完成（{type(error).__name__}: {error}）。原生临时目录保留用于诊断：{work_dir}"
        ) from error
    finally:
        _stop_process(endnote_process)
        _cleanup_new_words(word_before)
        if zotero.moved:
            zotero.restore()
        if success:
            shutil.rmtree(work_dir, ignore_errors=True)

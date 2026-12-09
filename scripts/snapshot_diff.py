#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""snapshot_diff.py — 全局集中修订时间线快照库、多轮人机交替手改追踪、事实前置分流与一字不改核对锁（V0.2.2，零第三方依赖）。

子命令:
  save-snapshot     出稿时将底稿记入 revisions[] 时间线（>50MB 自动剥离音视频流；可选 --embed-doc-id 写入隐形编号）
  capture-human     AI 续改前自动检测并补抓用户磁盘上的最新手改快照
  diff              支持 latest（仅最新一轮增量）与 cumulative_human（跨多轮纯人工累计汇总），前置分流事实调整与 0~3 条规则候选
  mark-reviewed     推进用户已审核检查点，避免后续继续手改时重复报告旧改动
  history           查看某份文档的多轮修订时间线
  verify-text-lock  第3层“一字不改核对锁”：允许美观分段，但对数字/单位/金额/百分比/符号零容忍全等校验
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import sys
import uuid
import zipfile
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
except Exception:
    pass


NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "dc": "http://purl.org/dc/elements/1.1/",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
}

EMU_PER_PT = 12700.0
MEDIA_AV_EXTENSIONS = {".mp4", ".mov", ".avi", ".wmv", ".mkv", ".mp3", ".wav", ".m4a"}
DIAGRAM_PRST_SHAPES = {
    "roundRect",
    "rightArrow",
    "leftArrow",
    "downArrow",
    "upArrow",
    "chevron",
    "homePlate",
    "flowChartProcess",
    "flowChartDecision",
    "flowChartTerminator",
    "bentArrow",
    "curvedRightArrow",
}
DOC_ID_RE = re.compile(r"\[ppt-style-id:([A-Za-z0-9_-]+)\]")
NUMERIC_TOKEN_RE = re.compile(
    r"(?:[+\-±≥≤><≈]?\s*\d+(?:,\d{3})*(?:\.\d+)?\s*(?:%|‰|个百分点|万元|亿元|万美元|元|万|亿|倍|次|家|户|人|页|项|天|周|月|年|小时|分钟|秒|pt|磅)?)"
    r"|(?:[+\-±≥≤><])"
)


def default_ppt_style_home(override: str | None = None) -> Path:
    if override:
        return Path(override)
    env_home = os.environ.get("PPT_STYLE_HOME")
    if env_home:
        return Path(env_home)
    return Path.home() / ".ppt-style"


def _clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def _norm_text(text: str) -> str:
    return re.sub(r"[^0-9A-Za-z\u3400-\u9fff]+", "", text or "").lower()


def _bigrams(text: str) -> set[str]:
    n = _norm_text(text)
    if len(n) < 2:
        return {n} if n else set()
    return {n[i : i + 2] for i in range(len(n) - 1)}


def _jaccard(a: str, b: str) -> float:
    ba, bb = _bigrams(a), _bigrams(b)
    if not ba or not bb:
        return 0.0
    return len(ba & bb) / len(ba | bb)


def _posix_norm(base_dir: str, target: str) -> str:
    parts = (base_dir.rstrip("/") + "/" + target.lstrip("/")).split("/")
    out: list[str] = []
    for part in parts:
        if not part or part == ".":
            continue
        if part == "..":
            if out:
                out.pop()
        else:
            out.append(part)
    return "/".join(out)


def _read_xml(zf: zipfile.ZipFile, member: str) -> ET.Element | None:
    try:
        return ET.fromstring(zf.read(member))
    except Exception:
        return None


def _slide_paths_in_order(zf: zipfile.ZipFile) -> list[str]:
    pres = _read_xml(zf, "ppt/presentation.xml")
    rels = _read_xml(zf, "ppt/_rels/presentation.xml.rels")
    if pres is None or rels is None:
        return []
    rel_map: dict[str, str] = {}
    for rel in rels.findall(f"{{{NS['rel']}}}Relationship"):
        rid = rel.attrib.get("Id", "")
        target = rel.attrib.get("Target", "")
        if rid and target:
            rel_map[rid] = _posix_norm("ppt", target) if not target.startswith("/") else target.lstrip("/")
    out: list[str] = []
    for sld in pres.findall(f".//{{{NS['p']}}}sldIdLst/{{{NS['p']}}}sldId"):
        rid = sld.attrib.get(f"{{{NS['r']}}}id", "")
        if rid in rel_map:
            out.append(rel_map[rid])
    return out


def extract_doc_id(pptx_path: Path) -> str | None:
    """从 .pptx 内部属性读取隐形 doc_id。"""
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            core = _read_xml(zf, "docProps/core.xml")
            if core is None:
                return None
            desc = core.find(f"{{{NS['dc']}}}description")
            if desc is not None and desc.text:
                m = DOC_ID_RE.search(desc.text)
                if m:
                    return m.group(1)
    except Exception:
        return None
    return None


def ensure_doc_id(pptx_path: Path, doc_id: str | None = None) -> str:
    """零依赖向 .pptx 的 docProps/core.xml 写入隐形 [ppt-style-id:...]；若已存在则原样保留。"""
    existing = extract_doc_id(pptx_path)
    if existing:
        return existing

    assigned = doc_id or uuid.uuid4().hex[:12]
    for prefix, uri in (
        ("cp", NS["cp"]),
        ("dc", NS["dc"]),
        ("dcterms", "http://purl.org/dc/terms/"),
        ("dcmitype", "http://purl.org/dc/dcmitype/"),
        ("xsi", "http://www.w3.org/2001/XMLSchema-instance"),
    ):
        ET.register_namespace(prefix, uri)

    tmp_path = pptx_path.with_name(f".{pptx_path.stem}.{uuid.uuid4().hex[:8]}.tmp.pptx")
    try:
        with zipfile.ZipFile(pptx_path, "r") as zin:
            names = set(zin.namelist())
            has_core = "docProps/core.xml" in names
            with zipfile.ZipFile(tmp_path, "w") as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename == "docProps/core.xml":
                        root = ET.fromstring(data)
                        desc = root.find(f"{{{NS['dc']}}}description")
                        if desc is None:
                            desc = ET.SubElement(root, f"{{{NS['dc']}}}description")
                        cur = (desc.text or "").strip()
                        if "[ppt-style-id:" not in cur:
                            desc.text = (cur + f" [ppt-style-id:{assigned}]").strip()
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    zout.writestr(item, data, compress_type=item.compress_type)
                if not has_core:
                    core_root = ET.Element(f"{{{NS['cp']}}}coreProperties")
                    desc_el = ET.SubElement(core_root, f"{{{NS['dc']}}}description")
                    desc_el.text = f"[ppt-style-id:{assigned}]"
                    zout.writestr(
                        "docProps/core.xml",
                        ET.tostring(core_root, encoding="utf-8", xml_declaration=True),
                        compress_type=zipfile.ZIP_DEFLATED,
                    )
        os.replace(tmp_path, pptx_path)
    finally:
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)
    return assigned


@dataclass
class SemanticSlide:
    slide_no: int
    title: str
    paragraphs: list[str]
    full_text: str
    font_sizes: list[float]
    shape_boxes_pt: list[tuple[float, float, float, float]]
    table_count: int
    table_cells: list[str]
    diagram_shapes: int
    pic_hashes: list[str]
    notes_text: str


def extract_semantic_slides(pptx_path: Path) -> list[SemanticSlide]:
    """抽取忽略时间戳、忽略 <a:r> 碎片切分、量化坐标的语义幻灯片快照。"""
    slides: list[SemanticSlide] = []
    with zipfile.ZipFile(pptx_path, "r") as zf:
        slide_paths = _slide_paths_in_order(zf)
        for idx, sld_path in enumerate(slide_paths, 1):
            root = _read_xml(zf, sld_path)
            if root is None:
                continue

            parent, name = sld_path.rsplit("/", 1)
            rel_xml = _read_xml(zf, f"{parent}/_rels/{name}.rels")
            notes_path = ""
            media_targets: list[str] = []
            if rel_xml is not None:
                for rel in rel_xml.findall(f"{{{NS['rel']}}}Relationship"):
                    rt = rel.attrib.get("Type", "")
                    tg = rel.attrib.get("Target", "")
                    resolved = _posix_norm(parent, tg) if not tg.startswith("/") else tg.lstrip("/")
                    if rt.endswith("/notesSlide"):
                        notes_path = resolved
                    elif rt.endswith("/image"):
                        media_targets.append(resolved)

            title = ""
            paragraphs: list[str] = []
            font_sizes: set[float] = set()
            boxes: list[tuple[float, float, float, float]] = []
            table_count = 0
            table_cells: list[str] = []

            for sp in root.findall(f".//{{{NS['p']}}}sp"):
                ph = sp.find(f".//{{{NS['p']}}}ph")
                ph_type = ph.attrib.get("type", "") if ph is not None else ""
                xfrm = sp.find(f"./{{{NS['p']}}}spPr/{{{NS['a']}}}xfrm")
                if xfrm is not None:
                    off = xfrm.find(f"{{{NS['a']}}}off")
                    ext = xfrm.find(f"{{{NS['a']}}}ext")
                    if off is not None and ext is not None:
                        try:
                            boxes.append((
                                round(int(off.attrib.get("x", "0")) / EMU_PER_PT, 1),
                                round(int(off.attrib.get("y", "0")) / EMU_PER_PT, 1),
                                round(int(ext.attrib.get("cx", "0")) / EMU_PER_PT, 1),
                                round(int(ext.attrib.get("cy", "0")) / EMU_PER_PT, 1),
                            ))
                        except ValueError:
                            pass

                tx = sp.find(f"{{{NS['p']}}}txBody")
                if tx is None:
                    continue
                sp_paras: list[str] = []
                for p_el in tx.findall(f"{{{NS['a']}}}p"):
                    p_txt = _clean_text("".join(t.text or "" for t in p_el.findall(f".//{{{NS['a']}}}t")))
                    if p_txt:
                        sp_paras.append(p_txt)
                    for rpr in (*p_el.findall(f".//{{{NS['a']}}}rPr"), *p_el.findall(f".//{{{NS['a']}}}defRPr")):
                        if "sz" in rpr.attrib:
                            try:
                                font_sizes.add(round(int(rpr.attrib["sz"]) / 100.0 * 2) / 2.0)
                            except ValueError:
                                pass
                if sp_paras:
                    paragraphs.extend(sp_paras)
                    if ph_type in ("title", "ctrTitle") and not title:
                        title = sp_paras[0]

            if not title and paragraphs:
                title = paragraphs[0][:80]

            for tbl in root.findall(f".//{{{NS['a']}}}tbl"):
                table_count += 1
                for tc in tbl.findall(f".//{{{NS['a']}}}tc"):
                    for rpr in (*tc.findall(f".//{{{NS['a']}}}rPr"), *tc.findall(f".//{{{NS['a']}}}defRPr")):
                        if "sz" in rpr.attrib:
                            try:
                                font_sizes.add(round(int(rpr.attrib["sz"]) / 100.0 * 2) / 2.0)
                            except ValueError:
                                pass
                    ct = _clean_text("".join(t.text or "" for t in tc.findall(f".//{{{NS['a']}}}t")))
                    if ct:
                        table_cells.append(ct)
                        paragraphs.append(ct)

            pic_hashes: list[str] = []
            for m_path in sorted(set(media_targets)):
                try:
                    pic_hashes.append(hashlib.sha256(zf.read(m_path)).hexdigest()[:12])
                except Exception:
                    pass

            notes_text = ""
            if notes_path:
                n_xml = _read_xml(zf, notes_path)
                if n_xml is not None:
                    notes_parts = []
                    for sp in n_xml.findall(f".//{{{NS['p']}}}sp"):
                        ph = sp.find(f".//{{{NS['p']}}}ph")
                        if ph is not None and ph.attrib.get("type") == "body":
                            notes_parts.append(_clean_text("".join(t.text or "" for t in sp.findall(f".//{{{NS['a']}}}t"))))
                    notes_text = _clean_text(" ".join(p for p in notes_parts if p))

            auto_diagram_shapes = sum(
                1
                for prst in root.findall(f".//{{{NS['p']}}}sp/{{{NS['p']}}}spPr/{{{NS['a']}}}prstGeom")
                if prst.attrib.get("prst") in DIAGRAM_PRST_SHAPES
            )
            diagram_shapes = (
                len(root.findall(f".//{{{NS['p']}}}cxnSp"))
                + len(root.findall(f".//{{{NS['p']}}}grpSp"))
                + auto_diagram_shapes
            )
            slides.append(
                SemanticSlide(
                    slide_no=idx,
                    title=title,
                    paragraphs=paragraphs,
                    full_text=" | ".join(paragraphs),
                    font_sizes=sorted(font_sizes),
                    shape_boxes_pt=boxes,
                    table_count=table_count,
                    table_cells=table_cells,
                    diagram_shapes=diagram_shapes,
                    pic_hashes=pic_hashes,
                    notes_text=notes_text,
                )
            )
    return slides


def semantic_fingerprint(slides: list[SemanticSlide]) -> str:
    """计算完全脱离保存时间戳和 run 拆分的语义指纹。"""
    payload = [
        {
            "title": _norm_text(s.title),
            "paragraphs": [_norm_text(p) for p in s.paragraphs],
            "font_sizes": s.font_sizes,
            "boxes": [[round(v / 2.0) * 2 for v in b] for b in s.shape_boxes_pt],
            "tables": s.table_count,
            "pics": s.pic_hashes,
            "notes": _norm_text(s.notes_text),
        }
        for s in slides
    ]
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def _copy_snapshot_file(src: Path, dst: Path) -> bool:
    """复制底稿到快照库；仅当 >50MB 且实际包含音视频流时执行剥离。"""
    size_mb = src.stat().st_size / (1024 * 1024)
    if size_mb <= 50.0:
        shutil.copy2(src, dst)
        return False

    has_av = False
    with zipfile.ZipFile(src, "r") as zcheck:
        for item in zcheck.infolist():
            if item.filename.startswith("ppt/media/") and Path(item.filename).suffix.lower() in MEDIA_AV_EXTENSIONS:
                has_av = True
                break
    if not has_av:
        shutil.copy2(src, dst)
        return False

    stripped = False
    with zipfile.ZipFile(src, "r") as zin, zipfile.ZipFile(dst, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename.startswith("ppt/media/") and Path(item.filename).suffix.lower() in MEDIA_AV_EXTENSIONS:
                stripped = True
                continue
            zout.writestr(item, zin.read(item.filename))
    return stripped


def _load_index(index_path: Path) -> dict[str, Any]:
    if index_path.is_file():
        return json.loads(index_path.read_text(encoding="utf-8"))
    return {"docs": {}, "paths": {}}


def _save_index(index_path: Path, index: dict[str, Any]) -> None:
    index_path.parent.mkdir(parents=True, exist_ok=True)
    index_path.write_text(json.dumps(index, ensure_ascii=False, indent=2), encoding="utf-8")


def _ensure_revisions_migrated(doc_entry: dict[str, Any]) -> list[dict[str, Any]]:
    revs = doc_entry.get("revisions")
    if isinstance(revs, list) and revs:
        return revs
    if doc_entry.get("latest_snapshot"):
        migrated = [{
            "rev_id": "R1",
            "role": "ai_build",
            "snapshot_path": doc_entry["latest_snapshot"],
            "semantic_fingerprint": doc_entry.get("semantic_fingerprint", ""),
            "parent_rev_id": None,
            "source_path": doc_entry.get("source_path", ""),
            "source_label": doc_entry.get("source_label", "ai_generated"),
            "saved_at": doc_entry.get("saved_at", ""),
            "reviewed": False,
        }]
        doc_entry["revisions"] = migrated
        doc_entry["latest_rev_id"] = "R1"
        return migrated
    doc_entry["revisions"] = []
    return doc_entry["revisions"]


def _resolve_doc_id(src: Path | None, explicit_doc_id: str | None, index: dict[str, Any]) -> str | None:
    if explicit_doc_id and explicit_doc_id in index.get("docs", {}):
        return explicit_doc_id
    if src is not None and src.is_file():
        embedded = extract_doc_id(src)
        if embedded and embedded in index.get("docs", {}):
            return embedded
        by_path = index.get("paths", {}).get(str(src))
        if by_path and by_path in index.get("docs", {}):
            return by_path
    return explicit_doc_id or (extract_doc_id(src) if (src is not None and src.is_file()) else None)


def save_snapshot(
    pptx_path_str: str,
    snapshot_root: str | None = None,
    doc_id: str | None = None,
    source_label: str = "ai_generated",
    role: str = "ai_build",
    parent_rev_id: str | None = None,
    embed_doc_id: bool = False,
) -> dict[str, Any]:
    """保存只读快照到全局修订时间线，并登记文档隐形编号与原始路径索引。"""
    src = Path(pptx_path_str).resolve()
    if not src.is_file():
        return {"status": "ERROR", "message": f"找不到文件：{src}"}

    base_root = Path(snapshot_root) if snapshot_root else (default_ppt_style_home() / "snapshots")
    base_root.mkdir(parents=True, exist_ok=True)
    index_path = base_root / "index.json"
    index = _load_index(index_path)

    detected_id = doc_id or extract_doc_id(src) or index["paths"].get(str(src)) or uuid.uuid4().hex[:12]
    if embed_doc_id:
        detected_id = ensure_doc_id(src, detected_id)
    doc_dir = base_root / detected_id
    doc_dir.mkdir(parents=True, exist_ok=True)

    doc_entry = index["docs"].get(detected_id, {})
    revisions = _ensure_revisions_migrated(doc_entry) if doc_entry else []
    rev_id = f"R{len(revisions) + 1}"
    eff_parent = parent_rev_id if parent_rev_id is not None else doc_entry.get("latest_rev_id")

    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    snap_file = doc_dir / f"snap-{rev_id}-{ts}.pptx"
    stripped = _copy_snapshot_file(src, snap_file)

    slides = extract_semantic_slides(src)
    sem_fp = semantic_fingerprint(slides)
    now_iso = datetime.now().isoformat(timespec="seconds")

    rev_entry = {
        "rev_id": rev_id,
        "role": role,
        "snapshot_path": str(snap_file),
        "semantic_fingerprint": sem_fp,
        "parent_rev_id": eff_parent,
        "source_path": str(src),
        "source_label": source_label,
        "saved_at": now_iso,
        "reviewed": False,
    }
    revisions.append(rev_entry)

    meta = {
        "doc_id": detected_id,
        "latest_snapshot": str(snap_file),
        "latest_rev_id": rev_id,
        "reviewed_rev_id": doc_entry.get("reviewed_rev_id"),
        "source_path": str(src),
        "source_name": src.name,
        "source_label": source_label,
        "semantic_fingerprint": sem_fp,
        "slide_count": len(slides),
        "media_stripped": stripped,
        "saved_at": now_iso,
        "revisions": revisions,
    }
    index["docs"][detected_id] = meta
    index["paths"][str(src)] = detected_id
    _save_index(index_path, index)
    return {
        "status": "SAVED",
        "rev_id": rev_id,
        "parent_rev_id": eff_parent,
        "revision_count": len(revisions),
        **meta,
    }


def capture_human_revision_if_changed(
    pptx_path_str: str,
    snapshot_root: str | None = None,
    doc_id: str | None = None,
) -> dict[str, Any]:
    """在 AI 续改前检测文件是否已有手工修改；若有，先补抓一条 human_edit 快照。"""
    src = Path(pptx_path_str).resolve()
    if not src.is_file():
        return {"captured": False, "reason": "FILE_NOT_FOUND"}

    base_root = Path(snapshot_root) if snapshot_root else (default_ppt_style_home() / "snapshots")
    index_path = base_root / "index.json"
    if not index_path.is_file():
        return {"captured": False, "reason": "NO_INDEX"}

    index = _load_index(index_path)
    found_id = _resolve_doc_id(src, doc_id, index)
    if not found_id or found_id not in index.get("docs", {}):
        return {"captured": False, "reason": "NO_SNAPSHOT_FOUND"}

    doc_entry = index["docs"][found_id]
    _ensure_revisions_migrated(doc_entry)
    cur_fp = semantic_fingerprint(extract_semantic_slides(src))
    if cur_fp == doc_entry.get("semantic_fingerprint"):
        return {
            "captured": False,
            "doc_id": found_id,
            "latest_rev_id": doc_entry.get("latest_rev_id"),
        }

    saved = save_snapshot(
        str(src),
        snapshot_root=str(base_root),
        doc_id=found_id,
        source_label="human_edit_auto",
        role="human_edit",
        parent_rev_id=doc_entry.get("latest_rev_id"),
    )
    return {
        "captured": True,
        "doc_id": found_id,
        "rev_id": saved["rev_id"],
        "parent_rev_id": saved["parent_rev_id"],
        "snapshot_path": saved["latest_snapshot"],
    }


def mark_reviewed(
    pptx_path_str: str | None = None,
    doc_id: str | None = None,
    snapshot_root: str | None = None,
) -> dict[str, Any]:
    """推进已审核检查点，防止后续多轮手改重复报告已确认过的旧差异。"""
    base_root = Path(snapshot_root) if snapshot_root else (default_ppt_style_home() / "snapshots")
    index_path = base_root / "index.json"
    if not index_path.is_file():
        return {"status": "NO_SNAPSHOT_FOUND", "human_hint": "暂时没有找到底稿记录。"}

    src = Path(pptx_path_str).resolve() if pptx_path_str else None
    if src is not None and src.is_file():
        capture_human_revision_if_changed(str(src), snapshot_root=str(base_root), doc_id=doc_id)

    index = _load_index(index_path)
    found_id = _resolve_doc_id(src, doc_id, index)
    if not found_id or found_id not in index.get("docs", {}):
        return {"status": "NO_SNAPSHOT_FOUND", "human_hint": "没有找到对应的修订时间线记录。"}

    doc_entry = index["docs"][found_id]
    revs = _ensure_revisions_migrated(doc_entry)
    target_rev = None
    for rev in reversed(revs):
        if rev.get("role") == "human_edit":
            target_rev = rev
            break
    if target_rev is None and revs:
        target_rev = revs[-1]
    if target_rev is None:
        return {"status": "NO_REVISION_TO_MARK", "doc_id": found_id}

    target_rev["reviewed"] = True
    doc_entry["reviewed_rev_id"] = target_rev["rev_id"]
    _save_index(index_path, index)
    return {
        "status": "MARKED_REVIEWED",
        "doc_id": found_id,
        "reviewed_rev_id": target_rev["rev_id"],
    }


def get_history(
    pptx_path_str: str | None = None,
    doc_id: str | None = None,
    snapshot_root: str | None = None,
) -> dict[str, Any]:
    base_root = Path(snapshot_root) if snapshot_root else (default_ppt_style_home() / "snapshots")
    index_path = base_root / "index.json"
    if not index_path.is_file():
        return {"status": "NO_SNAPSHOT_FOUND", "revisions": []}
    index = _load_index(index_path)
    src = Path(pptx_path_str).resolve() if pptx_path_str else None
    found_id = _resolve_doc_id(src, doc_id, index)
    if not found_id or found_id not in index.get("docs", {}):
        return {"status": "NO_SNAPSHOT_FOUND", "revisions": []}
    doc_entry = index["docs"][found_id]
    revs = _ensure_revisions_migrated(doc_entry)
    return {
        "status": "OK",
        "doc_id": found_id,
        "latest_rev_id": doc_entry.get("latest_rev_id"),
        "reviewed_rev_id": doc_entry.get("reviewed_rev_id"),
        "revisions": revs,
    }


def _slide_similarity(a: SemanticSlide, h: SemanticSlide) -> float:
    if _norm_text(a.full_text) == _norm_text(h.full_text) and len(a.pic_hashes) == len(h.pic_hashes):
        return 1.0
    title_sim = 1.0 if (_norm_text(a.title) and _norm_text(a.title) == _norm_text(h.title)) else _jaccard(a.title, h.title)
    text_sim = _jaccard(a.full_text, h.full_text)
    pa, ph = set(a.pic_hashes), set(h.pic_hashes)
    img_sim = (len(pa & ph) / len(pa | ph)) if (pa or ph) else 0.0
    return 0.4 * title_sim + 0.45 * text_sim + 0.15 * img_sim


def _align_slides(base: list[SemanticSlide], edited: list[SemanticSlide]) -> list[tuple[int | None, int | None]]:
    m, n = len(base), len(edited)
    sim = [[_slide_similarity(base[i], edited[j]) for j in range(n)] for i in range(m)]
    dp = [[0.0] * (n + 1) for _ in range(m + 1)]
    back: list[list[tuple[int, int] | None]] = [[None] * (n + 1) for _ in range(m + 1)]
    for i in range(m + 1):
        for j in range(n + 1):
            if i < m and dp[i + 1][j] <= dp[i][j] - 0.15:
                dp[i + 1][j] = dp[i][j] - 0.15
                back[i + 1][j] = (i, j)
            if j < n and dp[i][j + 1] <= dp[i][j] - 0.15:
                dp[i][j + 1] = dp[i][j] - 0.15
                back[i][j + 1] = (i, j)
            if i < m and j < n:
                cand = dp[i][j] + sim[i][j] + 0.05
                if cand >= dp[i + 1][j + 1]:
                    dp[i + 1][j + 1] = cand
                    back[i + 1][j + 1] = (i, j)

    pairs: list[tuple[int | None, int | None]] = []
    ci, cj = m, n
    while ci > 0 or cj > 0:
        prev = back[ci][cj]
        if prev is None:
            break
        pi, pj = prev
        if pi == ci - 1 and pj == cj - 1:
            pairs.append((pi, pj))
        elif pi == ci - 1:
            pairs.append((pi, None))
        else:
            pairs.append((None, pj))
        ci, cj = pi, pj
    pairs.reverse()
    return pairs


def _count_shifted_boxes(boxes_a: list[tuple[float, float, float, float]], boxes_b: list[tuple[float, float, float, float]]) -> int:
    if len(boxes_a) != len(boxes_b):
        return 0
    return sum(1 for ba, bb in zip(boxes_a, boxes_b) if any(abs(x - y) > 1.0 for x, y in zip(ba, bb)))


def _has_title_struct(title: str) -> bool:
    return any(sep in (title or "") for sep in ("：", ":", "——"))


def _is_conclusion_slide(slide: SemanticSlide) -> bool:
    if slide.font_sizes and max(slide.font_sizes) >= 28.0:
        return True
    return "→" in slide.title or "→" in slide.full_text


def _is_major_font_change(base_sizes: list[float], hum_sizes: list[float]) -> bool:
    if not hum_sizes:
        return False
    if not base_sizes:
        return len(hum_sizes) >= 2
    max_delta = abs(max(hum_sizes) - max(base_sizes))
    min_delta = abs(min(hum_sizes) - min(base_sizes))
    added_tiers = len(set(hum_sizes) - set(base_sizes))
    removed_tiers = len(set(base_sizes) - set(hum_sizes))
    return max_delta >= 2.0 or min_delta >= 2.0 or added_tiers >= 2 or removed_tiers >= 2


def _diff_two_slides_lists(
    base_slides: list[SemanticSlide],
    hum_slides: list[SemanticSlide],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    aligned = _align_slides(base_slides, hum_slides)
    changes: list[dict[str, Any]] = []
    structural_deletions: list[dict[str, Any]] = []

    for bi, hi in aligned:
        if bi is None and hi is not None:
            hs = hum_slides[hi]
            is_conclusion = _is_conclusion_slide(hs)
            changes.append({
                "slide_ref": f"第 {hs.slide_no} 页（新增）",
                "ai_slide": None,
                "human_slide": hs.slide_no,
                "kind": "新增页面",
                "summary": f"新增了主题为《{hs.title or '无标题'}》的页面",
                "likely_category": "页面规划" if is_conclusion else "内容增补",
                "change_bucket": "rule_candidate" if is_conclusion else "factual_or_local",
                "filter_reason": "疑似新增总结或结论拆页结构" if is_conclusion else "单次业务内容增页",
                "detail": f"新增文本 {len(hs.paragraphs)} 块、字号 {hs.font_sizes}、图片 {len(hs.pic_hashes)} 张",
            })
        elif hi is None and bi is not None:
            bs = base_slides[bi]
            changes.append({
                "slide_ref": f"原第 {bs.slide_no} 页（已删）",
                "ai_slide": bs.slide_no,
                "human_slide": None,
                "kind": "删除页面",
                "summary": f"删除了原第 {bs.slide_no} 页《{bs.title or '无标题'}》",
                "likely_category": "页面规划",
                "change_bucket": "rule_candidate",
                "filter_reason": "整页删减或页面结构精简",
                "detail": "原页被整体删去",
            })
        elif bi is not None and hi is not None:
            bs, hs = base_slides[bi], hum_slides[hi]
            if _norm_text(bs.title) != _norm_text(hs.title):
                struct_changed = (_has_title_struct(bs.title) != _has_title_struct(hs.title)) or (_jaccard(bs.title, hs.title) < 0.45)
                changes.append({
                    "slide_ref": f"第 {hs.slide_no} 页",
                    "ai_slide": bs.slide_no,
                    "human_slide": hs.slide_no,
                    "kind": "修改标题",
                    "summary": f"将第 {hs.slide_no} 页标题调整为《{hs.title}》",
                    "likely_category": "内容组织" if struct_changed else "内容增补",
                    "change_bucket": "rule_candidate" if struct_changed else "factual_or_local",
                    "filter_reason": "标题表达结构调整" if struct_changed else "本页标题事实或措辞微调",
                    "detail": f"原标题《{bs.title[:28]}》→《{hs.title[:28]}》",
                })
            if _norm_text(bs.full_text) != _norm_text(hs.full_text):
                b_set = {_norm_text(p) for p in bs.paragraphs if _norm_text(p)}
                h_set = {_norm_text(p) for p in hs.paragraphs if _norm_text(p)}
                if b_set != h_set:
                    added_lines = [p for p in hs.paragraphs if _norm_text(p) and _norm_text(p) not in b_set]
                    removed_lines = [p for p in bs.paragraphs if _norm_text(p) and _norm_text(p) not in h_set]
                    detail_parts = []
                    if added_lines:
                        detail_parts.append("新增: " + " | ".join(x[:40] for x in added_lines[:3]))
                    if removed_lines:
                        detail_parts.append("删改: " + " | ".join(x[:40] for x in removed_lines[:3]))
                    changes.append({
                        "slide_ref": f"第 {hs.slide_no} 页",
                        "ai_slide": bs.slide_no,
                        "human_slide": hs.slide_no,
                        "kind": "正文增删改",
                        "summary": f"调整了第 {hs.slide_no} 页的正文内容或数据表述",
                        "likely_category": "内容增补",
                        "change_bucket": "factual_or_local",
                        "filter_reason": "单次正文事实、数据或口径改写",
                        "detail": "；".join(detail_parts) or "正文内容更新",
                    })
            if _norm_text(bs.notes_text) != _norm_text(hs.notes_text):
                b_note = _norm_text(bs.notes_text)
                h_note = _norm_text(hs.notes_text)
                if b_note and not h_note:
                    changes.append({
                        "slide_ref": f"第 {hs.slide_no} 页",
                        "ai_slide": bs.slide_no,
                        "human_slide": hs.slide_no,
                        "kind": "备注变化",
                        "summary": f"清空了第 {hs.slide_no} 页的底部讲者备注",
                        "likely_category": "备注习惯",
                        "change_bucket": "rule_candidate",
                        "filter_reason": "跨次讲者备注默认习惯候选",
                        "detail": "原有备注已被清空",
                    })
                elif not b_note and h_note:
                    changes.append({
                        "slide_ref": f"第 {hs.slide_no} 页",
                        "ai_slide": bs.slide_no,
                        "human_slide": hs.slide_no,
                        "kind": "备注变化",
                        "summary": f"新增了第 {hs.slide_no} 页的底部讲者备注",
                        "likely_category": "备注习惯",
                        "change_bucket": "rule_candidate",
                        "filter_reason": "跨次讲者备注默认习惯候选",
                        "detail": f"新增备注: {hs.notes_text[:60]}",
                    })
                else:
                    changes.append({
                        "slide_ref": f"第 {hs.slide_no} 页",
                        "ai_slide": bs.slide_no,
                        "human_slide": hs.slide_no,
                        "kind": "备注变化",
                        "summary": f"调整了第 {hs.slide_no} 页的讲者备注措辞",
                        "likely_category": "内容增补",
                        "change_bucket": "factual_or_local",
                        "filter_reason": "单次讲者备注内容微调",
                        "detail": "讲者备注措辞更新",
                    })
            if bs.font_sizes != hs.font_sizes and hs.font_sizes:
                major_font = _is_major_font_change(bs.font_sizes, hs.font_sizes)
                changes.append({
                    "slide_ref": f"第 {hs.slide_no} 页",
                    "ai_slide": bs.slide_no,
                    "human_slide": hs.slide_no,
                    "kind": "字号调整",
                    "summary": f"将第 {hs.slide_no} 页文字字号从 {bs.font_sizes} 调整为 {hs.font_sizes}",
                    "likely_category": "视觉样式",
                    "change_bucket": "rule_candidate" if major_font else "factual_or_local",
                    "filter_reason": "字号层级调整" if major_font else "本页局部字号微调",
                    "detail": f"字号集合 {bs.font_sizes} → {hs.font_sizes}",
                })
            shifted_cnt = _count_shifted_boxes(bs.shape_boxes_pt, hs.shape_boxes_pt)
            if shifted_cnt > 0:
                is_reorg = shifted_cnt >= 3
                changes.append({
                    "slide_ref": f"第 {hs.slide_no} 页",
                    "ai_slide": bs.slide_no,
                    "human_slide": hs.slide_no,
                    "kind": "版面位置移动",
                    "summary": f"重新调整了第 {hs.slide_no} 页内部区块的摆放位置或大小（{shifted_cnt} 处）",
                    "likely_category": "视觉样式",
                    "change_bucket": "rule_candidate" if is_reorg else "factual_or_local",
                    "filter_reason": "整页版面区块重排" if is_reorg else "本页局部防换行或留白微调",
                    "detail": f"位置或尺寸变化对象 {shifted_cnt} 个",
                })
            if bs.table_count > hs.table_count or bs.diagram_shapes > hs.diagram_shapes + 1:
                structural_deletions.append({
                    "slide_ref": f"第 {hs.slide_no} 页",
                    "ai_slide": bs.slide_no,
                    "human_slide": hs.slide_no,
                    "deleted_element": "表格" if bs.table_count > hs.table_count else "流程图/图形结构",
                    "follow_up_question": (
                        f"注意到你把第 {hs.slide_no} 页的"
                        f"{'表格' if bs.table_count > hs.table_count else '流程图结构'}整块删掉了，"
                        "这是因为以后尽量少用这类表达，还是觉得我这次画得不够好？"
                    ),
                })
            if bs.pic_hashes != hs.pic_hashes:
                changes.append({
                    "slide_ref": f"第 {hs.slide_no} 页",
                    "ai_slide": bs.slide_no,
                    "human_slide": hs.slide_no,
                    "kind": "配图变化",
                    "summary": f"替换或增删了第 {hs.slide_no} 页的配图（{len(bs.pic_hashes)}→{len(hs.pic_hashes)} 张）",
                    "likely_category": "素材调整",
                    "change_bucket": "factual_or_local",
                    "filter_reason": "单次配图或截图素材替换",
                    "detail": f"图片数量 {len(bs.pic_hashes)} → {len(hs.pic_hashes)}",
                })

    return changes, structural_deletions


def _summarize_factual_changes(factual_changes: list[dict[str, Any]]) -> list[str]:
    if not factual_changes:
        return []
    groups: dict[str, list[str]] = {}
    for ch in factual_changes:
        reason = ch.get("filter_reason") or "单次事实或局部微调"
        groups.setdefault(reason, [])
        ref = ch.get("slide_ref", "")
        if ref and ref not in groups[reason]:
            groups[reason].append(ref)
    summary_lines: list[str] = []
    for reason, refs in groups.items():
        cnt = sum(1 for c in factual_changes if (c.get("filter_reason") or "单次事实或局部微调") == reason)
        ref_txt = "、".join(refs[:4]) + ("等" if len(refs) > 4 else "")
        summary_lines.append(f"{reason}（涉及 {ref_txt}，共 {cnt} 项）")
        if len(summary_lines) >= 3:
            break
    return summary_lines


def partition_changes(
    changes: list[dict[str, Any]],
    structural_deletions: list[dict[str, Any]] | None = None,
    max_candidates: int = 3,
) -> dict[str, Any]:
    """将手改差异前置分流为「本次专属调整（默认仅留底账）」与「0~3 条可复用规则候选」。"""
    factual_or_local = [c for c in changes if c.get("change_bucket") != "rule_candidate"]
    raw_candidates = [c for c in changes if c.get("change_bucket") == "rule_candidate"]

    for sd in structural_deletions or []:
        raw_candidates.append({
            "slide_ref": sd["slide_ref"],
            "ai_slide": sd.get("ai_slide"),
            "human_slide": sd.get("human_slide"),
            "kind": "结构删改",
            "summary": f"删掉了{sd['slide_ref']}的{sd['deleted_element']}",
            "likely_category": "视觉样式",
            "change_bucket": "rule_candidate",
            "filter_reason": "整块图表或结构删除",
            "detail": sd.get("follow_up_question", ""),
        })

    deduped: list[dict[str, Any]] = []
    seen: set[tuple[str, str, str]] = set()
    for c in raw_candidates:
        key = (str(c.get("slide_ref", "")), str(c.get("kind", "")), str(c.get("summary", "")))
        if key in seen:
            continue
        seen.add(key)
        deduped.append(c)
        if len(deduped) >= max_candidates:
            break

    return {
        "factual_or_local_changes": factual_or_local,
        "rule_candidate_changes": deduped,
        "factual_summary": _summarize_factual_changes(factual_or_local),
        "no_rule_candidates": len(deduped) == 0,
    }


def _build_checklist(
    changes: list[dict[str, Any]],
    structural_deletions: list[dict[str, Any]] | None = None,
    max_candidates: int = 3,
) -> list[dict[str, Any]]:
    part = partition_changes(changes, structural_deletions=structural_deletions, max_candidates=max_candidates)
    checklist = [
        {
            "item_no": 0,
            "label": "0. 本次均为临时或本页专属调整，全部不记入长期风格",
            "default_selected": False,
        }
    ]
    for idx, ch in enumerate(part["rule_candidate_changes"], 1):
        checklist.append({
            "item_no": idx,
            "label": f"{idx}. [{ch['likely_category']}] {ch['summary']}（是否记为以后默认习惯？）",
            "slide_ref": ch["slide_ref"],
            "summary": ch["summary"],
            "kind": ch["kind"],
            "likely_category": ch["likely_category"],
        })
    return checklist


def compare_pair_files(
    base_path_str: str,
    human_path_str: str,
    focus_slides: set[int] | None = None,
    max_candidates: int = 3,
) -> dict[str, Any]:
    """直接比对两份 PPTX（基线稿 vs 收口稿），复用统一对齐、副作用过滤与两层分流判据。"""
    base_path = Path(base_path_str).resolve()
    hum_path = Path(human_path_str).resolve()
    if not base_path.is_file():
        return {"status": "ERROR", "message": f"找不到基线文件：{base_path}"}
    if not hum_path.is_file():
        return {"status": "ERROR", "message": f"找不到收口文件：{hum_path}"}

    base_slides = extract_semantic_slides(base_path)
    hum_slides = extract_semantic_slides(hum_path)
    aligned = _align_slides(base_slides, hum_slides)

    raw_changes, raw_deletions = _diff_two_slides_lists(base_slides, hum_slides)
    changed_pairs: set[tuple[int | None, int | None]] = set()
    filtered_changes: list[dict[str, Any]] = []
    filtered_deletions: list[dict[str, Any]] = []

    for ch in raw_changes:
        ai_s, hum_s = ch.get("ai_slide"), ch.get("human_slide")
        changed_pairs.add((ai_s, hum_s))
        if focus_slides and (hum_s not in focus_slides) and (ai_s not in focus_slides):
            continue
        filtered_changes.append(ch)

    for sd in raw_deletions:
        ai_s, hum_s = sd.get("ai_slide"), sd.get("human_slide")
        changed_pairs.add((ai_s, hum_s))
        if focus_slides and (hum_s not in focus_slides) and (ai_s not in focus_slides):
            continue
        filtered_deletions.append(sd)

    ignored_pages: list[int] = []
    for bi, hi in aligned:
        if bi is not None and hi is not None:
            bs, hs = base_slides[bi], hum_slides[hi]
            if focus_slides and (hs.slide_no not in focus_slides) and (bs.slide_no not in focus_slides):
                continue
            if (bs.slide_no, hs.slide_no) not in changed_pairs:
                ignored_pages.append(hs.slide_no)

    part = partition_changes(filtered_changes, structural_deletions=filtered_deletions, max_candidates=max_candidates)
    checklist = _build_checklist(filtered_changes, structural_deletions=filtered_deletions, max_candidates=max_candidates)

    if not filtered_changes and not filtered_deletions:
        return {
            "status": "NO_CHANGES_DETECTED",
            "mode": "pair",
            "ai_slides": len(base_slides),
            "human_slides": len(hum_slides),
            "ignored_save_side_effect_slides": ignored_pages,
            "total_changes": 0,
            "changes": [],
            "structural_deletions": [],
            "factual_or_local_changes": [],
            "rule_candidate_changes": [],
            "factual_summary": [],
            "no_rule_candidates": True,
            "confirmation_checklist": checklist,
            "human_hint": "对比后未发现实质文字、备注、字号或明显排版变化（仅保存格式微调），无需额外确认。",
        }

    return {
        "status": "CHANGES_DETECTED",
        "mode": "pair",
        "ai_slides": len(base_slides),
        "human_slides": len(hum_slides),
        "ignored_save_side_effect_slides": ignored_pages,
        "total_changes": len(filtered_changes),
        "changes": filtered_changes,
        "structural_deletions": filtered_deletions,
        **part,
        "confirmation_checklist": checklist,
        "human_hint": (
            "本轮改动均属单次事实、素材或本页局部微调，已默认归档，无需勾选长期规则。"
            if part["no_rule_candidates"]
            else f"已过滤单次事实/局部调整，仅提取 {len(part['rule_candidate_changes'])} 条可复用习惯候选供确认。"
        ),
    }


def diff_against_snapshot(
    human_path_str: str,
    base_snapshot_str: str | None = None,
    snapshot_root: str | None = None,
    mode: str = "latest",
    mark_reviewed_after: bool = False,
) -> dict[str, Any]:
    """对用户手改文件进行语义级差异提取：支持 latest 增量对比与 cumulative_human 多轮纯人工累计对比。"""
    hum_path = Path(human_path_str).resolve()
    if not hum_path.is_file():
        return {"status": "ERROR", "message": f"找不到文件：{hum_path}"}

    base_root = Path(snapshot_root) if snapshot_root else (default_ppt_style_home() / "snapshots")
    index_path = base_root / "index.json"
    index = _load_index(index_path)
    found_doc_id = _resolve_doc_id(hum_path, None, index)

    if mode == "cumulative_human":
        if not found_doc_id or found_id_missing(found_doc_id, index):
            return {
                "status": "NO_SNAPSHOT_FOUND",
                "human_hint": "没有找到这份 PPT 对应的多轮修订时间线，请告诉我原始初稿是哪一个文件，我帮你直接比对。",
            }
        # 确保当前终稿若未入链先自动补抓
        capture_human_revision_if_changed(str(hum_path), snapshot_root=str(base_root), doc_id=found_doc_id)
        index = _load_index(index_path)
        doc_entry = index["docs"][found_doc_id]
        revs = _ensure_revisions_migrated(doc_entry)
        rev_map = {r["rev_id"]: r for r in revs}

        rounds: list[dict[str, Any]] = []
        all_changes: list[dict[str, Any]] = []
        all_deletions: list[dict[str, Any]] = []
        excluded_ai: list[dict[str, Any]] = []

        for r in revs:
            if r.get("role") in ("ai_build", "ai_revise"):
                excluded_ai.append({"rev_id": r["rev_id"], "role": r["role"], "saved_at": r.get("saved_at", "")})
                continue
            if r.get("role") == "human_edit" and r.get("parent_rev_id") in rev_map:
                parent_r = rev_map[r["parent_rev_id"]]
                p_snap = Path(parent_r["snapshot_path"])
                c_snap = Path(r["snapshot_path"])
                if not p_snap.is_file() or not c_snap.is_file():
                    continue
                b_slides = extract_semantic_slides(p_snap)
                h_slides = extract_semantic_slides(c_snap)
                chs, dels = _diff_two_slides_lists(b_slides, h_slides)
                if chs or dels:
                    rounds.append({
                        "rev_id": r["rev_id"],
                        "from_rev_id": parent_r["rev_id"],
                        "saved_at": r.get("saved_at", ""),
                        "changes": chs,
                        "structural_deletions": dels,
                    })
                    all_changes.extend(chs)
                    all_deletions.extend(dels)

        if not all_changes and not all_deletions:
            return {
                "status": "NO_CHANGES_DETECTED",
                "mode": "cumulative_human",
                "doc_id": found_doc_id,
                "excluded_ai_revisions": excluded_ai,
                "factual_or_local_changes": [],
                "rule_candidate_changes": [],
                "factual_summary": [],
                "no_rule_candidates": True,
                "human_hint": "整条修订链上未发现纯人工改动，无需额外确认。",
            }

        part = partition_changes(all_changes, structural_deletions=all_deletions)
        return {
            "status": "CHANGES_DETECTED",
            "mode": "cumulative_human",
            "doc_id": found_doc_id,
            "human_rounds_count": len(rounds),
            "rounds": rounds,
            "excluded_ai_revisions": excluded_ai,
            "total_changes": len(all_changes),
            "changes": all_changes,
            "structural_deletions": all_deletions,
            **part,
            "confirmation_checklist": _build_checklist(all_changes, structural_deletions=all_deletions),
            "human_hint": (
                "多轮纯人工改动均属单次事实、素材或本页局部微调，已默认归档，无需勾选长期规则。"
                if part["no_rule_candidates"]
                else f"已过滤单次事实/局部调整，仅提取 {len(part['rule_candidate_changes'])} 条可复用习惯候选供确认。"
            ),
        }

    # mode == "latest"
    snap_path: Path | None = Path(base_snapshot_str) if base_snapshot_str else None
    base_rev_id: str | None = None
    revision_count = 0

    if snap_path is None and found_doc_id and found_doc_id in index.get("docs", {}):
        doc_entry = index["docs"][found_doc_id]
        revs = _ensure_revisions_migrated(doc_entry)
        revision_count = len(revs)
        reviewed_id = doc_entry.get("reviewed_rev_id")
        last_ai_idx = -1
        for i, r in enumerate(revs):
            if r.get("role") in ("ai_build", "ai_revise"):
                last_ai_idx = i
        rev_idx = next((i for i, r in enumerate(revs) if r.get("rev_id") == reviewed_id), -1)
        if reviewed_id and rev_idx >= last_ai_idx and rev_idx >= 0:
            snap_path = Path(revs[rev_idx]["snapshot_path"])
            base_rev_id = reviewed_id
        else:
            snap_path = Path(doc_entry["latest_snapshot"])
            base_rev_id = doc_entry.get("latest_rev_id")

    if snap_path is None or not snap_path.is_file():
        return {
            "status": "NO_SNAPSHOT_FOUND",
            "human_hint": "没有找到这份 PPT 对应的生成底稿记录，请告诉我原始初稿是哪一个文件，我帮你直接比对。",
        }

    base_slides = extract_semantic_slides(snap_path)
    hum_slides = extract_semantic_slides(hum_path)
    base_fp = semantic_fingerprint(base_slides)
    hum_fp = semantic_fingerprint(hum_slides)

    if base_fp == hum_fp:
        return {
            "status": "NO_CHANGES_DETECTED",
            "mode": "latest",
            "doc_id": found_doc_id,
            "base_rev_id": base_rev_id,
            "revision_count": revision_count,
            "human_hint": "还没有读到新的修改记录，请先确认在 PPT 软件里按了保存（Ctrl+S）后再告诉我。",
        }

    changes, structural_deletions = _diff_two_slides_lists(base_slides, hum_slides)
    if not changes and not structural_deletions:
        return {
            "status": "NO_CHANGES_DETECTED",
            "mode": "latest",
            "doc_id": found_doc_id,
            "base_rev_id": base_rev_id,
            "revision_count": revision_count,
            "factual_or_local_changes": [],
            "rule_candidate_changes": [],
            "factual_summary": [],
            "no_rule_candidates": True,
            "human_hint": "对比后未发现实质文字、备注、字号或明显排版变化（仅保存格式微调），无需额外确认。",
        }

    reviewed_rev_id = None
    if mark_reviewed_after and found_doc_id:
        mr = mark_reviewed(str(hum_path), doc_id=found_doc_id, snapshot_root=str(base_root))
        reviewed_rev_id = mr.get("reviewed_rev_id")

    part = partition_changes(changes, structural_deletions=structural_deletions)
    return {
        "status": "CHANGES_DETECTED",
        "mode": "latest",
        "doc_id": found_doc_id,
        "base_rev_id": base_rev_id,
        "reviewed_rev_id": reviewed_rev_id,
        "revision_count": revision_count,
        "snapshot_used": str(snap_path),
        "total_changes": len(changes),
        "changes": changes,
        "structural_deletions": structural_deletions,
        **part,
        "confirmation_checklist": _build_checklist(changes, structural_deletions=structural_deletions),
        "human_hint": (
            "本轮改动均属单次事实、素材或本页局部微调，已默认归档，无需勾选长期规则。"
            if part["no_rule_candidates"]
            else f"已过滤单次事实/局部调整，仅提取 {len(part['rule_candidate_changes'])} 条可复用习惯候选供确认。"
        ),
    }


def found_id_missing(doc_id: str | None, index: dict[str, Any]) -> bool:
    return not doc_id or doc_id not in index.get("docs", {})


def _extract_numeric_tokens(text: str) -> list[str]:
    tokens: list[str] = []
    for m in NUMERIC_TOKEN_RE.finditer(text):
        tok = re.sub(r"\s+", "", m.group(0))
        if tok:
            tokens.append(tok)
    return tokens


def verify_text_lock(
    source_texts: list[str],
    output_pptx_str: str,
    exempt_blocks: list[str] | None = None,
) -> dict[str, Any]:
    """第3层双通道一字不改核对锁：
    通道1：正文规范化一致性检查（允许为排版拆分成多行/多个框，严禁丢字改字）；
    通道2：全部数字、单位、金额、百分比与大小/正负号零容忍全等校验（代码块与公式白名单豁免）。
    """
    exempt_norm = {_norm_text(b) for b in (exempt_blocks or []) if _norm_text(b)}

    def _filter_exempt(items: list[str]) -> list[str]:
        out: list[str] = []
        for it in items:
            nt = _norm_text(it)
            if nt and any(ex in nt or nt in ex for ex in exempt_norm):
                continue
            out.append(it)
        return out

    src_filtered = _filter_exempt(source_texts)
    slides = extract_semantic_slides(Path(output_pptx_str))
    out_paras = [p for s in slides for p in s.paragraphs]
    out_filtered = _filter_exempt(out_paras)

    src_joined = _norm_text("".join(src_filtered))
    out_joined = _norm_text("".join(out_filtered))

    src_nums = _extract_numeric_tokens(" ".join(src_filtered))
    out_nums = _extract_numeric_tokens(" ".join(out_filtered))

    text_match = src_joined == out_joined
    numeric_match = src_nums == out_nums

    issues: list[str] = []
    if not text_match:
        issues.append("检测到定稿文字内容与排前原文不完全一致（存在增删或改写）。")
    if not numeric_match:
        issues.append(f"关键数字或单位/符号发生变动：排前 {src_nums} vs 排后 {out_nums}。")

    return {
        "ok": text_match and numeric_match,
        "text_channel_ok": text_match,
        "numeric_channel_ok": numeric_match,
        "exempt_count": len(exempt_norm),
        "issues": issues,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="PPT-style 全局修订时间线快照与手改比对工具")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_save = sub.add_parser("save-snapshot", help="保存底稿快照")
    p_save.add_argument("--pptx", required=True)
    p_save.add_argument("--snapshot-root", default=None)
    p_save.add_argument("--doc-id", default=None)
    p_save.add_argument("--label", default="ai_generated")
    p_save.add_argument("--role", choices=("ai_build", "human_edit", "ai_revise"), default="ai_build")
    p_save.add_argument("--embed-doc-id", action="store_true", help="将隐形 doc_id 写入 PPTX 内部属性以支持跨路径追踪")

    p_cap = sub.add_parser("capture-human", help="AI 续改前自动补抓用户磁盘上的最新手改快照")
    p_cap.add_argument("--pptx", required=True)
    p_cap.add_argument("--snapshot-root", default=None)
    p_cap.add_argument("--doc-id", default=None)

    p_diff = sub.add_parser("diff", help="比对原地或另存修改稿与底稿差异")
    p_diff.add_argument("--pptx", required=True, help="用户修改后的 PPTX 路径")
    p_diff.add_argument("--base", default=None, help="显式指定底稿路径（可选，默认按隐形编号找回）")
    p_diff.add_argument("--snapshot-root", default=None)
    p_diff.add_argument("--mode", choices=("latest", "cumulative_human"), default="latest")
    p_diff.add_argument("--mark-reviewed", action="store_true", help="对比确认后推进已审检查点")

    p_mark = sub.add_parser("mark-reviewed", help="把当前手改标记为已审检查点")
    p_mark.add_argument("--pptx", default=None)
    p_mark.add_argument("--doc-id", default=None)
    p_mark.add_argument("--snapshot-root", default=None)

    p_hist = sub.add_parser("history", help="查看多轮修订时间线")
    p_hist.add_argument("--pptx", default=None)
    p_hist.add_argument("--doc-id", default=None)
    p_hist.add_argument("--snapshot-root", default=None)

    p_lock = sub.add_parser("verify-text-lock", help="第3层定稿纯排版一字不改核对锁")
    p_lock.add_argument("--source-json", required=True, help="包含 source_texts 与可选 exempt_blocks 的 JSON")
    p_lock.add_argument("--pptx", required=True, help="排版输出后的 PPTX")

    args = parser.parse_args(argv)
    if args.cmd == "save-snapshot":
        res = save_snapshot(
            args.pptx,
            snapshot_root=args.snapshot_root,
            doc_id=args.doc_id,
            source_label=args.label,
            role=args.role,
            embed_doc_id=args.embed_doc_id,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res.get("status") == "SAVED" else 1

    if args.cmd == "capture-human":
        res = capture_human_revision_if_changed(args.pptx, snapshot_root=args.snapshot_root, doc_id=args.doc_id)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "diff":
        res = diff_against_snapshot(
            args.pptx,
            base_snapshot_str=args.base,
            snapshot_root=args.snapshot_root,
            mode=args.mode,
            mark_reviewed_after=args.mark_reviewed,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "mark-reviewed":
        res = mark_reviewed(args.pptx, doc_id=args.doc_id, snapshot_root=args.snapshot_root)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res.get("status") == "MARKED_REVIEWED" else 1

    if args.cmd == "history":
        res = get_history(args.pptx, doc_id=args.doc_id, snapshot_root=args.snapshot_root)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res.get("status") == "OK" else 1

    if args.cmd == "verify-text-lock":
        data = json.loads(Path(args.source_json).read_text(encoding="utf-8"))
        res = verify_text_lock(
            source_texts=data.get("source_texts", []),
            output_pptx_str=args.pptx,
            exempt_blocks=data.get("exempt_blocks", []),
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["ok"] else 2

    return 1


if __name__ == "__main__":
    raise SystemExit(main())

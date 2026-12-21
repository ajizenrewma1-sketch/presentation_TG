"""pptx_builder.py — Complete MLPR Monthly Report PowerPoint builder combining all approved sections."""
from __future__ import annotations

import copy
import shutil
import tempfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Inches

from animations import apply_auto_slide_animation
from data_loader_cost import load_qc_cost_data
from data_loader_mlpr import format_month_only_th, list_available_months, load_mlpr_qc_data
from data_loader_qc_team import load_qc_team_data
from data_loader_teams import load_main_team_data
from data_loader_temp import load_temp_data
from slides.slide_01_cover import build_cover_slide
from slides.slide_02_agenda import build_agenda_slide
from slides.slide_03_qc_section import build_qc_topic_slides
from slides.slide_04_team_perf import build_team_perf_slide
from slides.slide_05_temp_perf import build_temp_group_slide, build_temp_overview_slide
from slides.slide_06_temp_ranking import build_temp_ranking_slides
from slides.slide_06_tg_ranking import build_tg_ranking_slides
from slides.slide_07_error_ranking import build_error_ranking_slides
from slides.slide_08_qc_cost import build_qc_cost_slide
from slides.slide_09_qc_team import build_qc_team_slide

PROJECT_DIR = Path(__file__).resolve().parent
TEMPLATES_DIR = PROJECT_DIR / "templates" / "sources"
COVER_TEMPLATE = TEMPLATES_DIR / "01_cover.pptx"
AGENDA_TEMPLATE = TEMPLATES_DIR / "02_agenda.pptx"

DEFAULT_QC_TOPICS = ["T+7", "R1", "R2", "R3", "R4", "R5", "R6", "R7", "R8", "R9", "R10"]


def _clone_slide_from_pptx(dst_prs: Presentation, src_pptx_path: Path, src_index: int = 0):
    """Clone a slide (shapes, XML, and embedded media relationships) from another .pptx into dst_prs."""
    src_prs = Presentation(str(src_pptx_path))
    src_slide = src_prs.slides[src_index]
    blank_layout = dst_prs.slide_layouts[6] if len(dst_prs.slide_layouts) > 6 else dst_prs.slide_layouts[0]
    dst_slide = dst_prs.slides.add_slide(blank_layout)

    # Map source image rIds (including SVG!) -> newly added destination rIds
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    existing_names = {str(pt.partname) for pt in dst_prs.part.package.iter_parts()}
    rid_map: dict[str, str] = {}
    idx_counter = 100
    for rel_id, rel in src_slide.part.rels.items():
        if rel.reltype == RT.IMAGE or "svg" in str(rel.reltype).lower() or "image" in str(getattr(rel.target_part, "content_type", "")).lower():
            tp = rel.target_part
            ext = Path(str(tp.partname)).suffix or ".bin"
            while True:
                cand = f"/ppt/media/cloned_{idx_counter}{ext}"
                idx_counter += 1
                if cand not in existing_names:
                    break
            existing_names.add(cand)
            new_part = Part(PackURI(cand), tp.content_type, dst_prs.part.package, tp.blob)
            new_rid = dst_slide.part.relate_to(new_part, rel.reltype)
            rid_map[rel_id] = new_rid

    # Remove default empty placeholders from blank layout
    for shp in list(dst_slide.shapes):
        el = shp._element
        el.getparent().remove(el)

    # Deep-copy spTree children from source slide and remap r:embed / r:link attributes
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    src_sp_tree = src_slide.shapes._spTree
    dst_sp_tree = dst_slide.shapes._spTree
    for child in list(src_sp_tree):
        tag = child.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr"):
            continue
        new_child = copy.deepcopy(child)
        for el in new_child.iter():
            for attr in (f"{{{r_ns}}}embed", f"{{{r_ns}}}link"):
                old_rid = el.get(attr)
                if old_rid and old_rid in rid_map:
                    el.set(attr, rid_map[old_rid])
        dst_sp_tree.append(new_child)

    # Copy solid background if present
    try:
        if src_slide.background.fill.type is not None:
            src_bg = src_slide._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}cSld/{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
            dst_csld = dst_slide._element.find("{http://schemas.openxmlformats.org/presentationml/2006/main}cSld")
            if src_bg is not None and dst_csld is not None:
                old_bg = dst_csld.find("{http://schemas.openxmlformats.org/presentationml/2006/main}bg")
                if old_bg is not None:
                    dst_csld.remove(old_bg)
                dst_csld.insert(0, copy.deepcopy(src_bg))
    except Exception:
        pass

    return dst_slide


class _BytesIO:
    """Tiny wrapper supporting .seek/.read for python-pptx get_or_add_image_part."""
    def __init__(self, data: bytes):
        import io
        self._buf = io.BytesIO(data)
    def seek(self, *args, **kwargs):
        return self._buf.seek(*args, **kwargs)
    def read(self, *args, **kwargs):
        return self._buf.read(*args, **kwargs)
    def tell(self):
        return self._buf.tell()


def get_available_months_from_excel(xlsx_path: str | Path) -> list[str]:
    import openpyxl
    wb = openpyxl.load_workbook(str(xlsx_path), data_only=True, read_only=True)
    months = list_available_months(wb)
    wb.close()
    return months


def build_full_presentation(
    xlsx_path: str | Path,
    target_month: str,
    output_pptx_path: str | Path,
    include_sections: dict[str, bool] | None = None,
    qc_topics: list[str] | None = None,
    error_examples_map: dict[str, list[dict[str, Any]]] | None = None,
) -> dict[str, Any]:
    """Build complete MLPR Monthly Report PowerPoint deck covering all 9 approved sections."""
    xlsx_path = Path(xlsx_path)
    output_pptx_path = Path(output_pptx_path)
    output_pptx_path.parent.mkdir(parents=True, exist_ok=True)

    sec = {
        "cover": True,
        "agenda": True,
        "qc_topics": True,
        "teams": True,
        "temp_perf": True,
        "temp_ranking": True,
        "tg_ranking": True,
        "error_ranking": True,
        "qc_cost": True,
        "qc_team": True,
    }
    if include_sections:
        sec.update(include_sections)

    month_th = format_month_only_th(target_month)
    month_num = int(target_month.split("-")[1])
    ctx = {"month_num": month_num, "month_th": month_th}

    tmp_dir = Path(tempfile.mkdtemp(prefix="mlpr_build_"))
    summary: dict[str, Any] = {"target_month": target_month, "month_th": month_th, "sections": {}}

    try:
        # Start fresh presentation (20 × 11.25 in) — Cover & Agenda built with native vector shapes
        prs = Presentation()
        prs.slide_width = Inches(20.0)
        prs.slide_height = Inches(11.25)
        blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]

        if sec["cover"]:
            cov_slide = prs.slides.add_slide(blank_layout)
            build_cover_slide(cov_slide, ctx)
            summary["sections"]["cover"] = 1

        if sec["agenda"]:
            ag_slide = prs.slides.add_slide(blank_layout)
            build_agenda_slide(ag_slide, ctx)
            summary["sections"]["agenda"] = 1

        # Section 3: ผลประกอบการของ QC (T+7, R1–R10) — 3 slides per topic
        if sec["qc_topics"]:
            qc_data = load_mlpr_qc_data(xlsx_path, target_month)
            topics_to_build = qc_topics or list(qc_data.get("topics", DEFAULT_QC_TOPICS))
            if not topics_to_build:
                topics_to_build = DEFAULT_QC_TOPICS
            cnt = 0
            for tc in topics_to_build:
                ex = (error_examples_map or {}).get(tc)
                sl_list = build_qc_topic_slides(prs, qc_data, tc, tmp_dir / f"qc_{tc}", error_examples=ex)
                cnt += len(sl_list)
            summary["sections"]["qc_topics"] = cnt

        # Section 4: Performance พนักงานทีมหลัก (1 slide per team)
        teams_data = None
        if sec["teams"] or sec["tg_ranking"] or sec["error_ranking"]:
            teams_data = load_main_team_data(xlsx_path, target_month)
        if sec["teams"] and teams_data:
            for tname in teams_data["teams"]:
                build_team_perf_slide(prs, teams_data, tname, tmp_dir / f"team_{tname}")
            summary["sections"]["teams"] = len(teams_data["teams"])

        # Section 5: พนักงาน Temp (Overview + 3 workday groups)
        temp_data = None
        if sec["temp_perf"] or sec["temp_ranking"] or sec["error_ranking"]:
            temp_data = load_temp_data(xlsx_path, target_month)
        if sec["temp_perf"] and temp_data:
            build_temp_overview_slide(prs, temp_data, tmp_dir / "temp_ov")
            for gkey, glabel in temp_data["groups"]:
                build_temp_group_slide(prs, temp_data, gkey, glabel, tmp_dir / f"temp_{gkey}")
            summary["sections"]["temp_perf"] = 1 + len(temp_data["groups"])

        # Section 6 Part 1: จัดอันดับพนักงาน Temp (weighted 10/25/65, split 10+ vs 1–9 days)
        if sec["temp_ranking"] and temp_data:
            sl = build_temp_ranking_slides(prs, temp_data, tmp_dir / "rank_temp")
            summary["sections"]["temp_ranking"] = len(sl)

        # Section 6 Part 2: จัดอันดับทีม TG (Product / Day descending, no weights)
        if sec["tg_ranking"] and teams_data:
            sl = build_tg_ranking_slides(prs, teams_data, tmp_dir / "rank_tg")
            summary["sections"]["tg_ranking"] = len(sl)

        # Section 7: จัดอันดับยอดผิด (Temp qc_total desc + TG qc_err desc showing both & total err %)
        if sec["error_ranking"] and temp_data and teams_data:
            sl = build_error_ranking_slides(prs, temp_data, teams_data, tmp_dir / "rank_err")
            summary["sections"]["error_ranking"] = len(sl)

        # Section 8: ยอดค่าใช้จ่าย / มูลค่าที่ตรวจสอบได้ (T+7, R1-R7, SLA)
        if sec["qc_cost"]:
            cost_data = load_qc_cost_data(xlsx_path)
            build_qc_cost_slide(prs, cost_data, tmp_dir / "qc_cost")
            summary["sections"]["qc_cost"] = 1

        # Section 9: Performance ทีม QC
        if sec["qc_team"]:
            qc_team_data = load_qc_team_data(xlsx_path, target_month)
            build_qc_team_slide(prs, qc_team_data, tmp_dir / "qc_team")
            summary["sections"]["qc_team"] = 1

        # Apply smooth transitions & automatic staggered entrance animations on every slide
        for s_idx, sld in enumerate(prs.slides):
            tr_kind = "fade" if s_idx == 0 else "push"
            apply_auto_slide_animation(sld, transition=tr_kind, stagger_ms=80)

        prs.save(str(output_pptx_path))
        summary["total_slides"] = len(prs.slides)
        summary["output_path"] = str(output_pptx_path)
        return summary
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)

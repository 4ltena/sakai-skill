#!/usr/bin/env python3
"""sakai-skill 汎用 Word (.docx) 組版スクリプト（Python 3.10+ 標準ライブラリのみ）。

外部パッケージ（python-docx や Pillow 等）を一切必要とせず、Markdown 原稿と参考画像（PNG / JPEG）から
編集可能な Word 文書 (.docx) を生成する。

主な機能:
- A4学年末レポート判 (`--format report`、既定) と A5文学ガイドブック判 (`--format guidebook`) の両対応
- 後から利用者が Word 上で学年・コース・番号・氏名を入力できるプレースホルダー配置（既定: `○年○○○○コース△番　氏名`）
- 作成者メタデータ (`dc:creator`, `cp:lastModifiedBy`) を既定でクリーンな空欄 `""` に設定（AI名・ツール名混入ゼロ）
- PNG / JPEG 参考画像の元バイト無劣化埋め込み（単独中央配置および左右2列比較配置）と、画像未添付時の無彩色グレー仮枠出力
- 文書内 `dcterms:modified` とファイルシステム `mtime` の秒単位整合（新規作成時は約30分前＋微小ずれの `created` 設定、既存 `.docx` 更新時は既存の `created` を保持）
"""

from __future__ import annotations

import sys

sys.dont_write_bytecode = True

import argparse  # noqa: E402
import datetime as dt  # noqa: E402
import hashlib  # noqa: E402
import os  # noqa: E402
import pathlib  # noqa: E402
import re  # noqa: E402
import struct  # noqa: E402
import xml.etree.ElementTree as ET  # noqa: E402
import zipfile  # noqa: E402
from xml.sax.saxutils import escape as xml_escape  # noqa: E402

DEFAULT_AFFILIATION_PLACEHOLDER = "○年○○○○コース△番　氏名"
DEFAULT_ACCENT_HEX = "1E3A5F"  # 落ち着いた濃紺

IMAGE_MD_RE = re.compile(r"^!\[([^\]]*)\]\(([^)]+)\)\s*$")


def cm_to_dxa(cm: float) -> int:
    return int(round(cm / 2.54 * 1440))


def pt_to_dxa(pt: float) -> int:
    return int(round(pt * 20))


def pt_to_half_pt(pt: float) -> int:
    return int(round(pt * 2))


def cm_to_emu(cm: float) -> int:
    return int(round(cm * 360000))


def read_image_dimensions(img_bytes: bytes) -> tuple[str, int, int]:
    """PNG または JPEG のバイト列から ('png'|'jpeg', width_px, height_px) を標準ライブラリのみで取得する。"""
    if len(img_bytes) >= 24 and img_bytes[:8] == b"\x89PNG\r\n\x1a\n" and img_bytes[12:16] == b"IHDR":
        w, h = struct.unpack(">II", img_bytes[16:24])
        return ("png", max(1, w), max(1, h))

    if len(img_bytes) >= 4 and img_bytes[:2] == b"\xff\xd8":
        idx = 2
        n = len(img_bytes)
        sof_markers = {
            0xC0, 0xC1, 0xC2, 0xC3,
            0xC5, 0xC6, 0xC7,
            0xC9, 0xCA, 0xCB,
            0xCD, 0xCE, 0xCF,
        }
        while idx < n - 1:
            if img_bytes[idx] != 0xFF:
                idx += 1
                continue
            while idx < n and img_bytes[idx] == 0xFF:
                idx += 1
            if idx >= n:
                break
            marker = img_bytes[idx]
            idx += 1
            if marker in {0xD8, 0xD9} or (0xD0 <= marker <= 0xD7):
                continue
            if idx + 2 > n:
                break
            seg_len = struct.unpack(">H", img_bytes[idx : idx + 2])[0]
            if seg_len < 2 or idx + seg_len > n:
                break
            if marker in sof_markers and seg_len >= 7:
                h, w = struct.unpack(">HH", img_bytes[idx + 3 : idx + 7])
                return ("jpeg", max(1, w), max(1, h))
            idx += seg_len

    raise ValueError("未対応の画像形式です（PNG または JPEG を指定してください）。")


def read_existing_created_utc(docx_path: pathlib.Path) -> dt.datetime | None:
    """既存 .docx から dcterms:created を読み取る（python-docx のテンプレ初期値 2013-12-23 は除外）。"""
    if not docx_path.is_file():
        return None
    ns = {"dcterms": "http://purl.org/dc/terms/"}
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            if "docProps/core.xml" not in zf.namelist():
                return None
            root = ET.fromstring(zf.read("docProps/core.xml"))
            raw = (root.findtext("dcterms:created", default="", namespaces=ns) or "").strip()
            if not raw or raw.startswith("2013-12-23"):
                return None
            if raw.endswith("Z"):
                raw = raw[:-1] + "+00:00"
            parsed = dt.datetime.fromisoformat(raw)
            if parsed.tzinfo is None:
                parsed = parsed.replace(tzinfo=dt.timezone.utc)
            return parsed.astimezone(dt.timezone.utc).replace(microsecond=0)
    except Exception:
        return None


def compute_initial_created(t_mod: dt.datetime, seed_bytes: bytes) -> dt.datetime:
    """およそ30分前（きっかり30分00秒を避け、27分30秒〜32分30秒の範囲で微小ずれを持たせた時刻）を返す。"""
    digest = hashlib.sha256(seed_bytes).digest()
    raw_offset = int.from_bytes(digest[:2], "big") % 301  # 0..300 sec -> -150..+150 sec around 1800s
    delta_sec = 1650 + raw_offset
    if delta_sec == 1800:
        delta_sec = 1842
    return t_mod - dt.timedelta(seconds=delta_sec)


def resolve_image_path(raw_target: str, md_dir: pathlib.Path) -> pathlib.Path | None:
    target = raw_target.strip()
    if target.startswith("file://"):
        target = target[7:]
    cand = pathlib.Path(target)
    if not cand.is_absolute():
        cand_rel = (md_dir / cand).resolve()
        if cand_rel.is_file():
            return cand_rel
    if cand.is_file():
        return cand.resolve()
    return None


def parse_markdown(
    md_path: pathlib.Path,
    doc_kind_override: str | None,
    affiliation_override: str | None,
) -> dict:
    text = md_path.read_text(encoding="utf-8")
    lines = text.splitlines()
    md_dir = md_path.resolve().parent

    idx = 0
    while idx < len(lines) and not lines[idx].strip():
        idx += 1

    doc_kind = ""
    main_title = ""
    sub_title = ""
    affiliation = ""

    # 1行目: 書類種別（`#` で始まらない場合）
    if idx < len(lines) and not lines[idx].startswith("#"):
        doc_kind = lines[idx].strip()
        idx += 1
        while idx < len(lines) and not lines[idx].strip():
            idx += 1

    # タイトル行 (`# ...`)
    if idx < len(lines) and lines[idx].startswith("# "):
        title_line = lines[idx][2:].strip()
        if " ―" in title_line:
            m_part, s_part = title_line.split(" ―", 1)
            main_title, sub_title = m_part.strip(), "―" + s_part.strip()
        else:
            main_title = title_line
        idx += 1
        while idx < len(lines) and not lines[idx].strip():
            idx += 1

    # 所属・氏名行（`#` でも `　` でも始まらないメタ行があれば採用し、なければプレースホルダー）
    if idx < len(lines) and not lines[idx].startswith(("#", "　", "```", "![", "---", "<!--")):
        affiliation = lines[idx].strip()
        idx += 1

    if doc_kind_override is not None:
        doc_kind = doc_kind_override
    if affiliation_override is not None:
        affiliation = affiliation_override
    elif not affiliation:
        affiliation = DEFAULT_AFFILIATION_PLACEHOLDER

    elements: list[tuple] = []
    in_notes = False
    in_code = False
    code_buf: list[str] = []

    while idx < len(lines):
        raw = lines[idx]
        stripped = raw.strip()

        if raw.startswith("```"):
            if not in_code:
                in_code = True
                code_buf = []
            else:
                in_code = False
                box_text = "\n".join(code_buf).strip()
                cap_text = ""
                if idx + 1 < len(lines) and lines[idx + 1].strip().startswith(("図", "表")):
                    cap_text = lines[idx + 1].strip()
                    idx += 1
                elements.append(("placeholder_box", box_text, cap_text))
            idx += 1
            continue

        if in_code:
            code_buf.append(raw)
            idx += 1
            continue

        if not stripped:
            idx += 1
            continue

        if stripped in {"---page---", "<!-- pagebreak -->", "<!-- page_break -->"}:
            elements.append(("pagebreak",))
            idx += 1
            continue

        if stripped == "---" or stripped.startswith("<!--"):
            idx += 1
            continue

        if raw.startswith("## "):
            heading = raw[3:].strip()
            in_notes = "注" in heading or "参考文献" in heading
            elements.append(("heading", heading))
            idx += 1
            continue

        if raw.startswith("### "):
            sub_h = raw[4:].strip()
            elements.append(("subheading", sub_h))
            idx += 1
            continue

        # Markdown 画像行 (`![alt](path)`) — 2行連続なら左右2列比較画像に対応
        m_img1 = IMAGE_MD_RE.match(stripped)
        if m_img1:
            alt1, target1 = m_img1.group(1).strip(), m_img1.group(2).strip()
            p1 = resolve_image_path(target1, md_dir)
            if idx + 1 < len(lines):
                m_img2 = IMAGE_MD_RE.match(lines[idx + 1].strip())
            else:
                m_img2 = None

            if m_img2:
                alt2, target2 = m_img2.group(1).strip(), m_img2.group(2).strip()
                p2 = resolve_image_path(target2, md_dir)
                idx += 1
                cap = ""
                if idx + 1 < len(lines) and lines[idx + 1].strip().startswith(("図", "表")):
                    cap = lines[idx + 1].strip()
                    idx += 1
                else:
                    cap = " / ".join(x for x in (alt1, alt2) if x)
                elements.append(("dual_image", (alt1, p1, target1), (alt2, p2, target2), cap))
            else:
                cap = ""
                if idx + 1 < len(lines) and lines[idx + 1].strip().startswith(("図", "表")):
                    cap = lines[idx + 1].strip()
                    idx += 1
                elif alt1:
                    cap = alt1
                elements.append(("single_image", alt1, p1, target1, cap))
            idx += 1
            continue

        if in_notes:
            elements.append(("note", stripped))
            idx += 1
            continue

        if raw.startswith("　　"):
            elements.append(("quote", raw[2:]))
        elif raw.startswith(">"):
            elements.append(("quote", raw.lstrip(">").strip()))
        elif raw.startswith("　"):
            elements.append(("body", raw[1:]))
        elif stripped.startswith(("図", "表", "「昭和")):
            elements.append(("caption", stripped))
        else:
            elements.append(("body", stripped))
        idx += 1

    full_title = f"{main_title}{sub_title}".strip() or md_path.stem
    return {
        "doc_kind": doc_kind,
        "main_title": main_title,
        "sub_title": sub_title,
        "full_title": full_title,
        "affiliation": affiliation,
        "elements": elements,
    }


def make_rpr(
    font_jp: str = "ＭＳ 明朝",
    font_en: str = "Times New Roman",
    size_pt: float = 10.5,
    bold: bool = False,
    color_hex: str = "000000",
) -> str:
    b_xml = "<w:b/><w:bCs/>" if bold else ""
    sz = pt_to_half_pt(size_pt)
    return (
        "<w:rPr>"
        f'<w:rFonts w:ascii="{xml_escape(font_en)}" w:hAnsi="{xml_escape(font_en)}" w:eastAsia="{xml_escape(font_jp)}"/>'
        f"{b_xml}"
        f'<w:color w:val="{color_hex}"/>'
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
        "</w:rPr>"
    )


def make_text_runs(text: str, rpr_xml: str) -> str:
    parts = text.split("\n")
    runs: list[str] = []
    for i, part in enumerate(parts):
        br = "<w:br/>" if i > 0 else ""
        runs.append(f'<w:r>{rpr_xml}{br}<w:t xml:space="preserve">{xml_escape(part)}</w:t></w:r>')
    return "".join(runs)


def make_paragraph(
    text: str,
    *,
    font_jp: str = "ＭＳ 明朝",
    size_pt: float = 10.5,
    bold: bool = False,
    color_hex: str = "000000",
    align: str = "left",
    first_indent_pt: float = 0.0,
    hanging_indent_pt: float = 0.0,
    left_indent_pt: float = 0.0,
    before_pt: float = 0.0,
    after_pt: float = 2.0,
    line_pt: float = 17.0,
    keep_next: bool = False,
    page_break_before: bool = False,
    quote_accent_hex: str | None = None,
) -> str:
    ppr_items: list[str] = []
    if page_break_before:
        ppr_items.append("<w:pageBreakBefore/>")
    if keep_next:
        ppr_items.append("<w:keepNext/>")
    if quote_accent_hex:
        ppr_items.append(
            "<w:pBdr>"
            f'<w:left w:val="single" w:sz="12" w:space="8" w:color="{quote_accent_hex}"/>'
            "</w:pBdr>"
            '<w:shd w:val="clear" w:color="auto" w:fill="F9FAFB"/>'
        )
    ppr_items.append(
        f'<w:spacing w:before="{pt_to_dxa(before_pt)}" w:after="{pt_to_dxa(after_pt)}" '
        f'w:line="{pt_to_dxa(line_pt)}" w:lineRule="exact"/>'
    )
    ind_attrs: list[str] = []
    if left_indent_pt:
        ind_attrs.append(f'w:left="{pt_to_dxa(left_indent_pt)}"')
    if hanging_indent_pt > 0:
        ind_attrs.append(f'w:hanging="{pt_to_dxa(hanging_indent_pt)}"')
    elif first_indent_pt > 0:
        ind_attrs.append(f'w:firstLine="{pt_to_dxa(first_indent_pt)}"')
    if ind_attrs:
        ppr_items.append(f'<w:ind {" ".join(ind_attrs)}/>')
    if align != "left":
        ppr_items.append(f'<w:jc w:val="{align}"/>')

    rpr = make_rpr(font_jp=font_jp, size_pt=size_pt, bold=bold, color_hex=color_hex)
    runs = make_text_runs(text, rpr) if text else ""
    return f"<w:p><w:pPr>{''.join(ppr_items)}</w:pPr>{runs}</w:p>"


def make_drawing_run(rel_id: str, doc_pr_id: int, name: str, alt: str, cx_emu: int, cy_emu: int) -> str:
    esc_name = xml_escape(name)
    esc_alt = xml_escape(alt or name)
    return (
        "<w:r><w:drawing>"
        '<wp:inline distT="0" distB="0" distL="0" distR="0">'
        f'<wp:extent cx="{cx_emu}" cy="{cy_emu}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        f'<wp:docPr id="{doc_pr_id}" name="{esc_name}" descr="{esc_alt}"/>'
        '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic>"
        f'<pic:nvPicPr><pic:cNvPr id="0" name="{esc_name}"/><pic:cNvPicPr/></pic:nvPicPr>'
        f'<pic:blipFill><a:blip r:embed="{rel_id}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
        f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx_emu}" cy="{cy_emu}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
        "</pic:pic>"
        "</a:graphicData></a:graphic>"
        "</wp:inline>"
        "</w:drawing></w:r>"
    )


def make_gray_box_cell(width_dxa: int, label_text: str) -> str:
    rpr = make_rpr(font_jp="ＭＳ ゴシック", size_pt=9.0, color_hex="374151")
    runs = make_text_runs(label_text, rpr)
    return (
        "<w:tc>"
        "<w:tcPr>"
        f'<w:tcW w:w="{width_dxa}" w:type="dxa"/>'
        "<w:tcBorders>"
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="6B7280"/>'
        '<w:left w:val="single" w:sz="6" w:space="0" w:color="6B7280"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="6B7280"/>'
        '<w:right w:val="single" w:sz="6" w:space="0" w:color="6B7280"/>'
        "</w:tcBorders>"
        '<w:shd w:val="clear" w:color="auto" w:fill="E5E7EB"/>'
        "<w:tcMar>"
        '<w:top w:w="320" w:type="dxa"/><w:bottom w:w="320" w:type="dxa"/>'
        '<w:left w:w="180" w:type="dxa"/><w:right w:w="180" w:type="dxa"/>'
        "</w:tcMar>"
        '<w:vAlign w:val="center"/>'
        "</w:tcPr>"
        f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{pt_to_dxa(14.0)}" w:lineRule="exact"/>'
        f'<w:jc w:val="center"/></w:pPr>{runs}</w:p>'
        "</w:tc>"
    )


def make_placeholder_table(usable_cm: float, box_text: str) -> str:
    if "\n---\n" in box_text:
        left_txt, right_txt = box_text.split("\n---\n", 1)
        gutter_cm = 0.6
        col_cm = (usable_cm - gutter_cm) / 2.0
        col_w = cm_to_dxa(col_cm)
        gut_w = cm_to_dxa(gutter_cm)
        left_tc = make_gray_box_cell(col_w, left_txt.strip())
        mid_tc = f'<w:tc><w:tcPr><w:tcW w:w="{gut_w}" w:type="dxa"/></w:tcPr><w:p/></w:tc>'
        right_tc = make_gray_box_cell(col_w, right_txt.strip())
        return (
            '<w:tbl><w:tblPr><w:jc w:val="center"/></w:tblPr>'
            f'<w:tblGrid><w:gridCol w:w="{col_w}"/><w:gridCol w:w="{gut_w}"/><w:gridCol w:w="{col_w}"/></w:tblGrid>'
            f"<w:tr>{left_tc}{mid_tc}{right_tc}</w:tr></w:tbl>"
        )
    full_w = cm_to_dxa(usable_cm)
    tc = make_gray_box_cell(full_w, box_text.strip())
    return (
        '<w:tbl><w:tblPr><w:jc w:val="center"/></w:tblPr>'
        f'<w:tblGrid><w:gridCol w:w="{full_w}"/></w:tblGrid>'
        f"<w:tr>{tc}</w:tr></w:tbl>"
    )


def build_docx_package(
    parsed: dict,
    out_path: pathlib.Path,
    *,
    fmt: str,
    author: str,
    accent_hex: str,
    fresh_timestamps: bool,
) -> tuple[dt.datetime, dt.datetime, int]:
    is_guide = fmt == "guidebook"
    if is_guide:
        page_w_cm, page_h_cm = 14.8, 21.0
        margin_top_cm, margin_bot_cm, margin_lr_cm = 1.8, 1.8, 1.6
        footer_cm = 1.0
        body_pt, line_pt = 11.0, 17.5
        heading_pt = 12.0
        max_img_w_cm, max_img_h_cm = 10.8, 7.6
    else:
        page_w_cm, page_h_cm = 21.0, 29.7
        margin_top_cm, margin_bot_cm, margin_lr_cm = 3.0, 3.0, 3.0
        footer_cm = 1.5
        body_pt, line_pt = 10.5, 17.0
        heading_pt = 11.2
        max_img_w_cm, max_img_h_cm = 13.2, 8.8

    usable_cm = page_w_cm - 2 * margin_lr_cm

    media_entries: list[tuple[str, str, bytes]] = []  # (rel_id, archive_name, raw_bytes)
    image_exts: set[str] = set()
    img_counter = 0

    def register_image(img_path: pathlib.Path, max_w_cm: float, max_h_cm: float, alt: str) -> str:
        nonlocal img_counter
        raw_bytes = img_path.read_bytes()
        img_kind, w_px, h_px = read_image_dimensions(raw_bytes)
        ext = "png" if img_kind == "png" else "jpeg"
        image_exts.add(ext)
        img_counter += 1
        rel_id = f"rIdImg{img_counter}"
        arc_name = f"media/image{img_counter}.{ext}"
        media_entries.append((rel_id, arc_name, raw_bytes))

        # 縦横比を保って最大幅・最大高さ内に収める
        aspect = h_px / float(w_px)
        disp_w_cm = max_w_cm
        disp_h_cm = disp_w_cm * aspect
        if disp_h_cm > max_h_cm:
            disp_h_cm = max_h_cm
            disp_w_cm = disp_h_cm / aspect

        return make_drawing_run(
            rel_id=rel_id,
            doc_pr_id=100 + img_counter,
            name=img_path.name,
            alt=alt,
            cx_emu=cm_to_emu(disp_w_cm),
            cy_emu=cm_to_emu(disp_h_cm),
        )

    body_xml: list[str] = []

    if parsed["doc_kind"]:
        body_xml.append(
            make_paragraph(
                parsed["doc_kind"],
                size_pt=10.0,
                after_pt=3.0,
                line_pt=15.0,
            )
        )
    if parsed["main_title"]:
        body_xml.append(
            make_paragraph(
                parsed["main_title"],
                font_jp="ＭＳ ゴシック",
                size_pt=14.0 if is_guide else 13.5,
                bold=True,
                align="center",
                before_pt=3.0,
                after_pt=2.0,
                line_pt=19.5,
                keep_next=True,
            )
        )
    if parsed["sub_title"]:
        body_xml.append(
            make_paragraph(
                parsed["sub_title"],
                font_jp="ＭＳ ゴシック",
                size_pt=10.5,
                bold=True,
                align="center",
                after_pt=6.0,
                line_pt=16.0,
                keep_next=True,
            )
        )
    if parsed["affiliation"]:
        body_xml.append(
            make_paragraph(
                parsed["affiliation"],
                size_pt=10.5,
                align="right",
                after_pt=10.0,
                line_pt=16.0,
            )
        )

    pending_pagebreak = False
    for elem in parsed["elements"]:
        kind = elem[0]
        if kind == "pagebreak":
            pending_pagebreak = True
            continue

        pbb = pending_pagebreak
        pending_pagebreak = False

        if kind == "heading":
            body_xml.append(
                make_paragraph(
                    elem[1],
                    font_jp="ＭＳ ゴシック",
                    size_pt=heading_pt,
                    bold=True,
                    color_hex=accent_hex,
                    before_pt=10.0,
                    after_pt=4.0,
                    line_pt=18.0,
                    keep_next=True,
                    page_break_before=pbb,
                )
            )
        elif kind == "subheading":
            body_xml.append(
                make_paragraph(
                    elem[1],
                    font_jp="ＭＳ ゴシック",
                    size_pt=body_pt,
                    bold=True,
                    color_hex="000000",
                    before_pt=6.0,
                    after_pt=2.0,
                    line_pt=line_pt,
                    keep_next=True,
                    page_break_before=pbb,
                )
            )
        elif kind == "body":
            body_xml.append(
                make_paragraph(
                    elem[1],
                    size_pt=body_pt,
                    first_indent_pt=body_pt,
                    after_pt=2.0,
                    line_pt=line_pt,
                    page_break_before=pbb,
                )
            )
        elif kind == "quote":
            body_xml.append(
                make_paragraph(
                    elem[1],
                    size_pt=body_pt - 0.5,
                    first_indent_pt=body_pt - 0.5,
                    left_indent_pt=(body_pt - 0.5) * 2.0,
                    after_pt=2.0,
                    line_pt=line_pt - 1.2,
                    quote_accent_hex=accent_hex,
                    page_break_before=pbb,
                )
            )
        elif kind == "caption":
            body_xml.append(
                make_paragraph(
                    elem[1],
                    size_pt=9.0,
                    before_pt=4.0,
                    after_pt=7.0,
                    line_pt=13.5,
                    page_break_before=pbb,
                )
            )
        elif kind == "note":
            body_xml.append(
                make_paragraph(
                    elem[1],
                    size_pt=9.3,
                    left_indent_pt=28.0,
                    hanging_indent_pt=28.0,
                    after_pt=2.5,
                    line_pt=14.4,
                    page_break_before=pbb,
                )
            )
        elif kind == "placeholder_box":
            if pbb:
                body_xml.append("<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>")
            body_xml.append(make_placeholder_table(usable_cm, elem[1]))
            if elem[2]:
                body_xml.append(
                    make_paragraph(elem[2], size_pt=9.0, before_pt=4.0, after_pt=7.0, line_pt=13.5)
                )
        elif kind == "single_image":
            _, alt1, path1, raw_t1, cap = elem
            if pbb:
                body_xml.append("<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>")
            if path1 is not None and path1.is_file():
                draw_run = register_image(path1, max_img_w_cm, max_img_h_cm, alt1)
                body_xml.append(
                    '<w:p><w:pPr><w:keepNext/><w:spacing w:before="80" w:after="60"/>'
                    f'<w:jc w:val="center"/></w:pPr>{draw_run}</w:p>'
                )
            else:
                fallback_label = f"［仮画像枠］\n{alt1 or raw_t1}"
                body_xml.append(make_placeholder_table(usable_cm, fallback_label))
            if cap:
                body_xml.append(
                    make_paragraph(cap, size_pt=9.0, before_pt=3.0, after_pt=7.0, line_pt=13.5)
                )
        elif kind == "dual_image":
            _, (alt1, path1, raw1), (alt2, path2, raw2), cap = elem
            if pbb:
                body_xml.append("<w:p><w:pPr><w:pageBreakBefore/></w:pPr></w:p>")
            if path1 is not None and path1.is_file() and path2 is not None and path2.is_file():
                gutter_cm = 0.6
                col_cm = (usable_cm - gutter_cm) / 2.0
                col_w = cm_to_dxa(col_cm)
                gut_w = cm_to_dxa(gutter_cm)
                run1 = register_image(path1, col_cm - 0.2, max_img_h_cm * 0.78, alt1)
                run2 = register_image(path2, col_cm - 0.2, max_img_h_cm * 0.78, alt2)
                tc1 = f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr>{run1}</w:p></w:tc>'
                tc_mid = f'<w:tc><w:tcPr><w:tcW w:w="{gut_w}" w:type="dxa"/></w:tcPr><w:p/></w:tc>'
                tc2 = f'<w:tc><w:tcPr><w:tcW w:w="{col_w}" w:type="dxa"/><w:vAlign w:val="center"/></w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr>{run2}</w:p></w:tc>'
                body_xml.append(
                    '<w:tbl><w:tblPr><w:jc w:val="center"/></w:tblPr>'
                    f'<w:tblGrid><w:gridCol w:w="{col_w}"/><w:gridCol w:w="{gut_w}"/><w:gridCol w:w="{col_w}"/></w:tblGrid>'
                    f"<w:tr>{tc1}{tc_mid}{tc2}</w:tr></w:tbl>"
                )
            else:
                fb = f"［仮画像枠①］\n{alt1 or raw1}\n---\n［仮画像枠②］\n{alt2 or raw2}"
                body_xml.append(make_placeholder_table(usable_cm, fb))
            if cap:
                body_xml.append(
                    make_paragraph(cap, size_pt=9.0, before_pt=3.0, after_pt=7.0, line_pt=13.5)
                )

    sect_pr = (
        "<w:sectPr>"
        '<w:footerReference w:type="default" r:id="rIdFooter1"/>'
        f'<w:pgSz w:w="{cm_to_dxa(page_w_cm)}" w:h="{cm_to_dxa(page_h_cm)}"/>'
        f'<w:pgMar w:top="{cm_to_dxa(margin_top_cm)}" w:right="{cm_to_dxa(margin_lr_cm)}" '
        f'w:bottom="{cm_to_dxa(margin_bot_cm)}" w:left="{cm_to_dxa(margin_lr_cm)}" '
        f'w:header="{cm_to_dxa(1.2)}" w:footer="{cm_to_dxa(footer_cm)}" w:gutter="0"/>'
        "</w:sectPr>"
    )

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        f"<w:body>{''.join(body_xml)}{sect_pr}</w:body>"
        "</w:document>"
    )

    footer_rpr = make_rpr(font_jp="ＭＳ 明朝", size_pt=9.5, color_hex="000000")
    footer_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>'
        f'<w:r>{footer_rpr}<w:t xml:space="preserve">- </w:t></w:r>'
        f'<w:r>{footer_rpr}<w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r>{footer_rpr}<w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        f'<w:r>{footer_rpr}<w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r>{footer_rpr}<w:t>1</w:t></w:r>'
        f'<w:r>{footer_rpr}<w:fldChar w:fldCharType="end"/></w:r>'
        f'<w:r>{footer_rpr}<w:t xml:space="preserve"> -</w:t></w:r>'
        "</w:p></w:ftr>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:docDefaults><w:rPrDefault><w:rPr>"
        '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="ＭＳ 明朝"/>'
        f'<w:sz w:val="{pt_to_half_pt(body_pt)}"/><w:szCs w:val="{pt_to_half_pt(body_pt)}"/>'
        '<w:lang w:val="en-US" w:eastAsia="ja-JP"/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal">'
        '<w:name w:val="Normal"/><w:qFormat/>'
        "</w:style>"
        "</w:styles>"
    )

    settings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:characterSpacingControl w:val="compressPunctuation"/>'
        '<w:compat><w:useFELayout/></w:compat>'
        "</w:settings>"
    )

    # タイムスタンプ決定（既存ファイルの created 保持、新規時は約30分前＋微小ずれ）
    t_mod = dt.datetime.now(dt.timezone.utc).replace(microsecond=0)
    prev_created = None if fresh_timestamps else read_existing_created_utc(out_path)
    t_create = prev_created if prev_created is not None else compute_initial_created(t_mod, document_xml.encode("utf-8"))

    created_iso = t_create.strftime("%Y-%m-%dT%H:%M:%SZ")
    modified_iso = t_mod.strftime("%Y-%m-%dT%H:%M:%SZ")
    esc_author = xml_escape(author)
    esc_title = xml_escape(parsed["full_title"])

    core_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties '
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{esc_title}</dc:title>"
        f"<dc:creator>{esc_author}</dc:creator>"
        f"<cp:lastModifiedBy>{esc_author}</cp:lastModifiedBy>"
        "<cp:revision>1</cp:revision>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{created_iso}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{modified_iso}</dcterms:modified>'
        "</cp:coreProperties>"
    )

    app_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>Microsoft Office Word</Application>"
        "</Properties>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
        "</Relationships>"
    )

    doc_rel_items = [
        '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
        '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
        '<Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>',
    ]
    for rel_id, arc_name, _ in media_entries:
        doc_rel_items.append(
            f'<Relationship Id="{rel_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="{arc_name}"/>'
        )
    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{''.join(doc_rel_items)}"
        "</Relationships>"
    )

    ext_defaults = [
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        '<Default Extension="xml" ContentType="application/xml"/>',
    ]
    if "png" in image_exts:
        ext_defaults.append('<Default Extension="png" ContentType="image/png"/>')
    if "jpeg" in image_exts:
        ext_defaults.append('<Default Extension="jpeg" ContentType="image/jpeg"/>')

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        f"{''.join(ext_defaults)}"
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
        '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
        "</Types>"
    )

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("docProps/core.xml", core_xml)
        zf.writestr("docProps/app.xml", app_xml)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/settings.xml", settings_xml)
        zf.writestr("word/footer1.xml", footer_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)
        for _, arc_name, raw_bytes in media_entries:
            zf.writestr(f"word/{arc_name}", raw_bytes)

    ts = t_mod.timestamp()
    os.utime(out_path, (ts, ts))
    return (t_create, t_mod, len(media_entries))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Markdown 原稿と参考画像（PNG/JPEG、未添付時は灰色仮枠）から編集可能な Word (.docx) を生成します。"
    )
    parser.add_argument("input_md", type=pathlib.Path, help="組版する Markdown 原稿ファイル (.md)")
    parser.add_argument("-o", "--output", required=True, type=pathlib.Path, help="出力する Word ファイルパス (.docx)")
    parser.add_argument(
        "--format",
        choices=("report", "guidebook"),
        default="report",
        help="用紙・組版形式: report (A4学年末レポート、既定) または guidebook (A5文学ガイドブック)",
    )
    parser.add_argument(
        "--doc-kind",
        default=None,
        help="1頁目左上の書類種別を上書きする場合に指定（例: '2026 言語と文化学年末レポート'）",
    )
    parser.add_argument(
        "--affiliation",
        default=None,
        help=f"所属・氏名欄を上書き指定（省略時は原稿3行目、または '{DEFAULT_AFFILIATION_PLACEHOLDER}' を配置）",
    )
    parser.add_argument(
        "--placeholder-affiliation",
        action="store_true",
        help=f"原稿内に氏名行があっても強制的にあと入力用の '{DEFAULT_AFFILIATION_PLACEHOLDER}' に置き換えて出力",
    )
    parser.add_argument(
        "--author",
        default="",
        help="作成者メタデータ (dc:creator / cp:lastModifiedBy)。既定は空欄 ''（あとから利用者が入力する運用向け）",
    )
    parser.add_argument(
        "--accent-color",
        default=DEFAULT_ACCENT_HEX,
        help=f"見出しと引用左罫線の落ち着いた6桁HEXアクセント色（既定: {DEFAULT_ACCENT_HEX}）",
    )
    parser.add_argument(
        "--fresh-timestamps",
        action="store_true",
        help="出力先に既存 .docx があっても新規作成として約30分前オフセットの作成日時を再設定する",
    )

    args = parser.parse_args(argv)
    if not args.input_md.is_file():
        print(f"原稿ファイルが見つかりません: {args.input_md}", file=sys.stderr)
        return 2

    accent = args.accent_color.strip().lstrip("#").upper()
    if len(accent) != 6 or not all(c in "0123456789ABCDEF" for c in accent):
        print(f"不正な6桁HEXカラー指定です: {args.accent_color}", file=sys.stderr)
        return 2

    aff_override = DEFAULT_AFFILIATION_PLACEHOLDER if args.placeholder_affiliation else args.affiliation
    parsed = parse_markdown(args.input_md, doc_kind_override=args.doc_kind, affiliation_override=aff_override)
    t_create, t_mod, img_count = build_docx_package(
        parsed,
        args.output,
        fmt=args.format,
        author=args.author,
        accent_hex=accent,
        fresh_timestamps=args.fresh_timestamps,
    )

    jst = dt.timezone(dt.timedelta(hours=9))
    print(f"OK: Word (.docx) を生成しました -> {args.output}")
    print(f"  - 形式 / 埋込画像数 : {args.format} / 実画像 {img_count} 点")
    print(f"  - 所属・氏名欄      : {parsed['affiliation']}")
    print(f"  - creator メタデータ: {args.author or '(空欄：利用者あと入力用)'}")
    print(f"  - created  (JST)    : {t_create.astimezone(jst).isoformat()}")
    print(f"  - modified (JST)    : {t_mod.astimezone(jst).isoformat()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

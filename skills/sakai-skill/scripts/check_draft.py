#!/usr/bin/env python3
"""sakai-skill 原稿・提出物点検スクリプト（Python 3.10+ 標準ライブラリのみ）。

Markdown / テキスト原稿および Word (.docx) ファイルを対象に、以下を点検する:
1. sakai の0点回避規則・章別の文字数目安・注1の使用テキスト明記
2. 学生レポートとして避けたい難解な批評理論用語、および和語・漢語の偏り（漢語の詰まり・空疎な硬い漢語・官庁調名詞化）
3. yomiyasu 等の日本語推敲ルール（敬体混入・話し言葉・形式名詞漢字・曖昧語・AI調比喩・不要読点）
4. homework-glowup 統合ルール（不要なAI利用申告文、.docx の有彩色数・ネオン系カラー・作成者メタデータのAI名混入・タイムスタンプ整合）
"""

from __future__ import annotations

import argparse
import datetime as dt
import pathlib
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

SPOKEN_PATTERNS = [
    ("spoken_connective", re.compile(r"(?:^|[。、　 ])(なので|ですが|だけど)"), "話し言葉の接続表現（「そのため」「したがって」「しかし」等へ）"),
    ("spoken_adverb", re.compile(r"(やっぱり|すごく|ちょっと|いろんな)"), "話し言葉の副詞・連体詞（「やはり」「非常に」「やや」「さまざまな」等へ）"),
    ("spoken_aux", re.compile(r"(じゃなかった|しなきゃ|なきゃいけない|マシになる)"), "話し言葉の助動詞・俗語"),
]

POLITE_END_RE = re.compile(r"(です|ます|でした|ました|でしょう)[。！（]")

KANJI_OPEN_PATTERNS = [
    ("kanji_koto", re.compile(r"(する|した|できる|ない|ある|いう)事(?![件柄実業情態変故])"), "形式名詞「事」はひらがな「こと」を検討"),
    ("kanji_tame", re.compile(r"(する|した|の|が|る)為"), "形式名詞「為」はひらがな「ため」を検討"),
    ("kanji_dekiru", re.compile(r"出来(る|た|ない|ず)"), "補助動詞・可能の「出来る」はひらがな「できる」を検討"),
]

PROHIBITED_SOURCE_RE = re.compile(r"(Wikipedia|wikipedia\.org|ウィキペディア|いらすとや)", re.I)

UNSOLICITED_AI_RE = re.compile(
    r"(生成AIを使用|AIを使用して作成|AIを活用して執筆|ChatGPTを使用|Claudeを使用|Codexを使用|Geminiを使用)",
    re.I,
)

SCHOLAR_JARGON_RE = re.compile(
    r"(表象文化論|ヘテロトピア|エクリチュール|ポリフォニー|シニフィアン|シニフィエ|"
    r"メタフィクション|規律権力|身体論的|空間的編成|他者性|脱構築|止揚)"
)

WAGO_KANGO_PATTERNS = [
    (
        "empty_kango",
        re.compile(r"(多角的|包括的|網羅的|当該|収斂|醸成)"),
        "中身の見えにくい硬い漢語候補（具体的な観点・対象・自然な和語や標準漢語へ開けるか確認）",
    ),
    (
        "stiff_nominalization",
        re.compile(r"(を担保する|に資する|の実施により|することが可能)"),
        "官庁調の名詞化・硬い言い回し候補（自然な動詞文で言えないか確認）",
    ),
    (
        "kanji_cluster",
        re.compile(r"[一-龥]{9,}"),
        "漢字9字以上の連続（固有名詞・書名以外で助詞を落とした漢語の詰まりでないか確認）",
    ),
]

SLOP_PATTERNS = [
    ("vague_word", re.compile(r"(独特の雰囲気|〜らしさ|とても印象的|すごい表現|いろいろ心配)"), "ふわっとした表現（本文の語句・現地の距離・資料の事実へ具体化を検討）"),
    ("ai_metaphor", re.compile(r"(効いてくる|刺さる|時間を溶かす|解像度|言語化|落とし込む|肌感|温度感|熱量|主役|両輪|勝ち筋|判断軸)"), "AI調の比喩・曖昧語（平易で具体的な語へ）"),
    ("hollow_hyperbole", re.compile(r"(と言っても過言ではない|圧倒的な|革命的な)"), "根拠抜きの空疎な誇張定型でないか確認（小説の作風評価・感想として意図した文芸的熟語は許容）"),
    ("filler_intro", re.compile(r"(結論から言うと|重要なのは、|見るべきは|それでは見ていきましょう|深掘りしていきます|いかがでしたでしょうか|と言えるでしょう)"), "不要な前置き・定型の結び"),
    ("naku_comma", re.compile(r"(?<!わけ)(?<!から)ではなく、"), "「AではなくB」の「なく」直後の読点（節の切れ目以外なら外せるか検討）"),
    ("four_no", re.compile(r"[^、。]{1,12}の[^、。]{1,12}の[^、。]{1,12}の[^、。]{1,12}の[^、。]{1,12}"), "「の」の4連続候補（動詞や別の助詞でほどけるか確認）"),
]

PAUSE_COMMA_RE = re.compile(r"(?:^|[。　])([^、。　「『（]{1,5}(?:は|が|を|も))、")
KEEP_TOPICS = {"では", "には", "とは", "または", "あるいは", "さらには", "つぎに", "次に", "一方"}

AI_AGENT_NAME_RE = re.compile(r"\b(claude|codex|chatgpt|openai|anthropic|gemini|antigravity|copilot|cursor)\b", re.I)


def strip_urls(line: str) -> str:
    return re.sub(r"https?://\S+", "", line)


def check_prose_line(
    label: str,
    raw: str,
    in_notes: bool,
    errors: list[str],
    warnings: list[str],
    infos: list[str],
) -> None:
    stripped = raw.strip()
    clean = strip_urls(raw)

    if "，" in clean or "．" in clean:
        errors.append(f"{label} [punctuation] 「，．」が含まれています（「、。」に統一）: {stripped[:50]}")

    if PROHIBITED_SOURCE_RE.search(raw):
        errors.append(f"{label} [prohibited_source] 使用禁止の情報源・素材（Wikipedia・いらすとや等）: {stripped[:50]}")

    if UNSOLICITED_AI_RE.search(raw):
        warnings.append(f"{label} [ai_disclosure] AI利用申告らしき記述があります（課題で指定されていない場合は削除）: {stripped[:50]}")

    if in_notes or raw.startswith("　　"):
        return

    prose_only = re.sub(r"「[^」]*」|『[^』]*』", "「引用」", clean)

    if POLITE_END_RE.search(prose_only):
        warnings.append(f"{label} [style_mix] 地の文に敬体（です・ます調）の候補があります（常体「だ・である」に統一）: {stripped[:50]}")

    for code, pat, msg in SPOKEN_PATTERNS:
        m = pat.search(prose_only)
        if m:
            warnings.append(f"{label} [{code}] {msg}（「{m.group(0).strip()}」）")

    m_jargon = SCHOLAR_JARGON_RE.search(prose_only)
    if m_jargon:
        infos.append(
            f"{label} [scholar_jargon] 学者風の難解な批評用語候補（「{m_jargon.group(0)}」→ 平易で具体的な学生考察の言葉へ言い換えを検討）"
        )

    for code, pat, msg in WAGO_KANGO_PATTERNS:
        m = pat.search(prose_only)
        if m:
            infos.append(f"{label} [{code}] {msg}（「{m.group(0)}」）")

    for code, pat, msg in KANJI_OPEN_PATTERNS:
        m = pat.search(prose_only)
        if m:
            infos.append(f"{label} [{code}] {msg}（「{m.group(0)}」）")

    for code, pat, msg in SLOP_PATTERNS:
        m = pat.search(prose_only)
        if m:
            infos.append(f"{label} [{code}] {msg}（「{m.group(0)}」）")

    for m in PAUSE_COMMA_RE.finditer(prose_only):
        phrase = m.group(1)
        if phrase not in KEEP_TOPICS and not phrase.endswith(("では", "には", "とは")):
            infos.append(f"{label} [pause_comma] 短い主語・主題直後の読点候補（「{phrase}、」）")


def print_section_counts(sections: list[tuple[str, int]]) -> None:
    print("\n[章・節ごとの文字数（字下げ空白・見出し・図キャプションを除く）]")
    analysis_total = 0
    for name, count in sections:
        if name == "冒頭" or count == 0 or "注" in name or "参考文献" in name:
            continue
        note = ""
        if name == "はじめに":
            note = "  [目安: 250〜400字]" + (" -> OK" if 250 <= count <= 400 else " -> 要確認")
        elif name.startswith(("1章", "１章")):
            note = "  [目安: 300〜400字]" + (" -> OK" if 300 <= count <= 400 else " -> 要確認")
        elif "おわりに" in name:
            note = "  [目安: 字数自由]"
        elif any(k in name for k in ("結論", "考察", "4章", "４章", "最終章")):
            note = "  [目安: 400字以上]" + (" -> OK" if count >= 400 else " -> 要確認")
        else:
            analysis_total += count
            note = "  [調査・分析章]"
        print(f"  - {name}: {count}字{note}")
    if analysis_total > 0:
        status = "OK" if analysis_total >= 800 else "要確認"
        print(f"  * 調査・分析章 合計: {analysis_total}字  [目安: 800字以上 -> {status}]")


def inspect_markdown(path: pathlib.Path) -> int:
    text = path.read_text(encoding="utf-8")
    lines = text.split("\n")

    errors: list[str] = []
    warnings: list[str] = []
    infos: list[str] = []

    in_code = False
    in_notes = False
    sections: list[tuple[str, int]] = []
    cur_sec = "冒頭"
    cur_chars = 0

    for idx, raw in enumerate(lines, 1):
        if raw.startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            continue

        if raw.startswith("#"):
            if cur_sec != "冒頭" or cur_chars > 0:
                sections.append((cur_sec, cur_chars))
            cur_sec = raw.lstrip("#").strip()
            cur_chars = 0
            in_notes = "注" in cur_sec or "参考文献" in cur_sec
            if "、" in cur_sec:
                infos.append(f"L{idx} [heading_comma] 見出しに読点があります: {cur_sec}")
            if cur_sec.endswith("について"):
                infos.append(f"L{idx} [heading_about] 見出し末尾の「〜について」は簡潔な項目名を検討: {cur_sec}")
            continue

        stripped = raw.strip()
        if not stripped or stripped.startswith("|") or stripped.startswith("---"):
            continue

        if not in_notes and re.match(r"^(\s*[-*+] |\s*\d+\. )", raw):
            warnings.append(f"L{idx} [bullet_body] 本文に箇条書きがあります（段落文章への書き直しを確認）: {stripped[:50]}")
            continue

        if not in_notes:
            is_caption = stripped.startswith(("図", "表", "「昭和"))
            is_header_meta = idx <= 5 and not raw.startswith("　")
            if not is_caption and not is_header_meta:
                if not raw.startswith("　"):
                    warnings.append(f"L{idx} [indent] 段落冒頭が全角1字下げ（またはブロック引用2字下げ）になっていません: {stripped[:40]}")
                cur_chars += len(raw.lstrip("　"))

        check_prose_line(f"L{idx}", raw, in_notes, errors, warnings, infos)

    sections.append((cur_sec, cur_chars))

    note_lines = [l.strip() for l in lines if re.match(r"^[（(［\[]?注?\s*1[）)］\]]", l.strip())]
    if note_lines and "使用テキスト" not in note_lines[0] and "底本" not in note_lines[0]:
        warnings.append("注の先頭（注1）に「使用テキスト（底本）」の明記が見当たりません。")

    print(f"=== sakai-skill 原稿点検: {path.name} ===")
    print_section_counts(sections)
    return print_summary(errors, warnings, infos)


def classify_hex_color(val: str) -> tuple[str, str]:
    """6桁16進カラーを ('neutral' | 'chromatic' | 'neon', 正規化HEX) に分類する。"""
    v = val.strip().upper()
    if v in {"AUTO", "NONE", "NIL", ""}:
        return ("neutral", v)
    if len(v) == 6 and all(c in "0123456789ABCDEF" for c in v):
        r, g, b = int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16)
        max_c, min_c = max(r, g, b), min(r, g, b)
        spread = max_c - min_c
        # 純白・純黒・無彩色グレー（Tailwind gray-700 #374151 等の微差スレートグレーを含む）
        if spread <= 28:
            return ("neutral", v)
        # 蛍光緑・蛍光シアン・蛍光マゼンタ・蛍光黄・ホットピンク等のネオン系高彩度・高輝度色
        if max_c >= 225 and spread >= 180 and (
            g >= 195 or b >= 195 or (r >= 235 and b >= 140 and g <= 60)
        ):
            return ("neon", v)
        return ("chromatic", v)
    return ("neutral", v)


def parse_iso_utc(value: str | None) -> dt.datetime | None:
    if not value:
        return None
    cleaned = value.strip()
    if cleaned.endswith("Z"):
        cleaned = cleaned[:-1] + "+00:00"
    try:
        parsed = dt.datetime.fromisoformat(cleaned)
    except ValueError:
        return None
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=dt.timezone.utc)
    return parsed.astimezone(dt.timezone.utc)


def inspect_docx(path: pathlib.Path, max_colors: int = 3, allow_neon: bool = False) -> int:
    errors: list[str] = []
    warnings: list[str] = []
    infos: list[str] = []

    ns = {
        "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        "dc": "http://purl.org/dc/elements/1.1/",
        "dcterms": "http://purl.org/dc/terms/",
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    }

    print(f"=== sakai-skill DOCX 提出物点検: {path.name} ===")

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())

        # 1. 作成者メタデータとタイムスタンプ検査
        if "docProps/core.xml" in names:
            core_root = ET.fromstring(zf.read("docProps/core.xml"))
            creator = (core_root.findtext("dc:creator", default="", namespaces=ns) or "").strip()
            last_mod_by = (core_root.findtext("cp:lastModifiedBy", default="", namespaces=ns) or "").strip()
            created_raw = core_root.findtext("dcterms:created", default="", namespaces=ns)
            modified_raw = core_root.findtext("dcterms:modified", default="", namespaces=ns)

            print("\n[メタデータ・タイムスタンプ]")
            print(f"  - creator       : {creator or '(未設定)'}")
            print(f"  - lastModifiedBy: {last_mod_by or '(未設定)'}")
            print(f"  - created       : {created_raw or '(未設定)'}")
            print(f"  - modified      : {modified_raw or '(未設定)'}")

            if not creator:
                warnings.append("[metadata] creator（作成者）が空です。確認済みの人間の氏名を設定してください。")
            for field_name, field_val in (("creator", creator), ("lastModifiedBy", last_mod_by)):
                if AI_AGENT_NAME_RE.search(field_val):
                    errors.append(f"[metadata] {field_name} に AI エージェント／モデル名が含まれています: {field_val}")

            created_dt = parse_iso_utc(created_raw)
            modified_dt = parse_iso_utc(modified_raw)
            fs_mtime = dt.datetime.fromtimestamp(path.stat().st_mtime, tz=dt.timezone.utc)
            print(f"  - filesystem mtime (UTC): {fs_mtime.strftime('%Y-%m-%dT%H:%M:%SZ')}")

            if modified_dt is not None:
                diff_sec = abs((fs_mtime - modified_dt).total_seconds())
                if diff_sec > 120:
                    warnings.append(
                        f"[timestamp] 文書内 modified とファイルシステム mtime が {int(diff_sec)} 秒ずれています（最終保存時刻に揃えてください）。"
                    )
            else:
                warnings.append("[timestamp] 文書内 modified（更新日時）が読み取れません。")

            if created_dt is not None and modified_dt is not None:
                span_min = (modified_dt - created_dt).total_seconds() / 60.0
                print(f"  - created -> modified 差: {span_min:.2f} 分")
                if span_min < 0:
                    errors.append("[timestamp] created が modified より後の時刻になっています。")
        else:
            warnings.append("[metadata] docProps/core.xml が見つかりません。")

        # 2. 配色（落ち着いた有彩色数色まで許容・ネオン系回避）と本文検査（実使用の document.xml を検査）
        chromatic_hexes: set[str] = set()
        neon_found: set[str] = set()
        if "word/document.xml" in names:
            doc_root = ET.fromstring(zf.read("word/document.xml"))
            for elem in doc_root.iter():
                tag = elem.tag.split("}")[-1]
                if tag == "color":
                    for attr_k, attr_v in elem.attrib.items():
                        if attr_k.endswith("val"):
                            kind, hex_v = classify_hex_color(attr_v)
                            if kind in {"chromatic", "neon"}:
                                chromatic_hexes.add(f"#{hex_v}")
                            if kind == "neon":
                                neon_found.add(f"文字色 #{hex_v}")
                elif tag == "shd":
                    for attr_k, attr_v in elem.attrib.items():
                        if attr_k.endswith(("fill", "color")):
                            kind, hex_v = classify_hex_color(attr_v)
                            if kind in {"chromatic", "neon"}:
                                chromatic_hexes.add(f"#{hex_v}")
                            if kind == "neon":
                                neon_found.add(f"網掛け #{hex_v}")

            if neon_found and not allow_neon:
                warnings.append(
                    "[neon_color] ネオン系（高彩度・高輝度）の色が使われています（課題や利用者の指示がない限り落ち着いた色調への変更を検討。指示がある場合は --allow-neon 指定可）: "
                    + ", ".join(sorted(neon_found))
                )
            if len(chromatic_hexes) > max_colors:
                warnings.append(
                    f"[color_count] 有彩色が {len(chromatic_hexes)} 色使われています（既定目安は {max_colors} 色以下。課題や利用者の指定がある場合は --max-colors で調整可）: "
                    + ", ".join(sorted(chromatic_hexes))
                )

            in_notes = False
            for p_idx, p_elem in enumerate(doc_root.findall(".//w:body/w:p", namespaces=ns), 1):
                texts = [t.text for t in p_elem.findall(".//w:t", namespaces=ns) if t.text]
                para = "".join(texts)
                stripped = para.strip()
                if not stripped:
                    continue
                if stripped in {"注", "参考文献", "注・参考文献"} or stripped.startswith("注・参考文献"):
                    in_notes = True
                    continue
                # 左インデント付きのブロック引用段落は原文保護のため表現検査から除外
                ind_elem = p_elem.find("./w:pPr/w:ind", namespaces=ns)
                is_block_quote = False
                if ind_elem is not None:
                    for attr_k, attr_v in ind_elem.attrib.items():
                        if attr_k.endswith("left") and attr_v.lstrip("-").isdigit() and int(attr_v) > 0:
                            is_block_quote = True
                if is_block_quote:
                    continue
                check_prose_line(f"P{p_idx}", para, in_notes, errors, warnings, infos)

    return print_summary(errors, warnings, infos)


def print_summary(errors: list[str], warnings: list[str], infos: list[str]) -> int:
    print(f"\n[点検結果] 必須修正(ERROR): {len(errors)}件 / 警告(WARN): {len(warnings)}件 / 推敲候補(INFO): {len(infos)}件")
    for item in errors:
        print("  ERROR:", item)
    for item in warnings:
        print("  WARN :", item)
    for item in infos:
        print("  INFO :", item)
    return 1 if errors else 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="sakai-skill の規則に基づいて日本語レポート原稿 (.md/.txt) または Word 文書 (.docx) を点検します。"
    )
    parser.add_argument("file", type=pathlib.Path, help="点検する原稿 (.md/.txt) または Word (.docx) ファイル")
    parser.add_argument(
        "--max-colors",
        type=int,
        default=3,
        help=".docx で許容する有彩色の色数目安（既定: 3。課題や利用者の指定がある場合に増やせます）",
    )
    parser.add_argument(
        "--allow-neon",
        action="store_true",
        help="課題や利用者からの明示指示がある場合にネオン系カラーの警告を抑止します",
    )
    args = parser.parse_args()
    if not args.file.is_file():
        print(f"ファイルが見つかりません: {args.file}", file=sys.stderr)
        return 2
    if args.file.suffix.lower() == ".docx":
        return inspect_docx(args.file, max_colors=args.max_colors, allow_neon=args.allow_neon)
    return inspect_markdown(args.file)


if __name__ == "__main__":
    raise SystemExit(main())

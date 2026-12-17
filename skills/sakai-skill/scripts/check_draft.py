#!/usr/bin/env python3
"""sakai-skill 原稿・前後差分・提出物点検スクリプト（Python 3.10+ 標準ライブラリのみ）。

外部通信を行わず、__pycache__ を生成しない。以下の3モードを備える:
  1. lint (既定) : 単独の原稿 (.md/.txt) または組版済み Word (.docx) を点検する
  2. run         : 推敲前 (--source) と最終稿 (--final)、調査資料 (--material) を比較し、
                   lint + 意味変化リスク（引用改変・注番号・数値・否定反転・未確定消失）
                   + 慎重表現の減少 + 文体の硬化 + 読点増加 + 資料照合を実行して記録を残す
  3. verify      : 提出直前に最終稿の SHA-256 ハッシュを直近の run 記録と照合する（読み取り専用）
"""

from __future__ import annotations

import sys

sys.dont_write_bytecode = True

import argparse  # noqa: E402
import datetime as dt  # noqa: E402
import difflib  # noqa: E402
import hashlib  # noqa: E402
import json  # noqa: E402
import pathlib  # noqa: E402
import re  # noqa: E402
import xml.etree.ElementTree as ET  # noqa: E402
import zipfile  # noqa: E402
from dataclasses import dataclass, field  # noqa: E402

SPOKEN_PATTERNS = [
    ("spoken_connective", re.compile(r"(?:^|[。、　 ])(なので|ですが|だけど)"), "話し言葉の接続表現（「そのため」「したがって」「しかし」等へ）"),
    ("spoken_adverb", re.compile(r"(やっぱり|すごく|ちょっと|いろんな)"), "話し言葉の副詞・連体詞（「やはり」「非常に」「やや」「さまざまな」等へ）"),
    ("spoken_aux", re.compile(r"(じゃなかった|しなきゃ|なきゃいけない|マシになる)"), "話し言葉の助動詞・俗語"),
]

RA_NUKI_RE = re.compile(
    r"(見|出|着|寝|起き|食べ|考え|調べ|述べ|触れ|受け|避け|開け|付け|続け|まとめ|比べ|確かめ|信じ|感じ)れ(る|た|ない|て|ば)"
)

POLITE_END_RE = re.compile(r"(です|ます|でした|ました|でしょう)[。！（]")

KANJI_OPEN_PATTERNS = [
    ("kanji_koto", re.compile(r"(する|した|できる|ない|ある|いう)事(?![件柄実業情態変故])"), "形式名詞「事」はひらがな「こと」を検討"),
    ("kanji_tame", re.compile(r"(する|した|の|が|る)為"), "形式名詞「為」はひらがな「ため」を検討"),
    ("kanji_dekiru", re.compile(r"出来(る|た|ない|ず)"), "補助動詞・可能の「出来る」はひらがな「できる」を検討"),
    ("kanji_toki", re.compile(r"(する|した|ない|ある|いる)時(?![代間刻期点差計])"), "形式名詞「時」はひらがな「とき」を検討"),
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

RENYO_NOUN_RE = re.compile(
    r"(?:の|その|この)(確かめ|直し|比べ|測り|補い|決め|選び|集め|探し|捜し|整え|揃え|そろえ|"
    r"重ね|外し|戻し|削り|消し|残し|伏せ|伝え|預け|並べ|分け|混ぜ|減らし|増やし|広げ|縮め|"
    r"終え|続け|動かし|移し|貼り|挙げ|数え|改め)(?![親母父に])"
)

WAGO_KANGO_PATTERNS = [
    (
        "empty_kango",
        re.compile(r"(多角的|包括的|網羅的|当該|収斂|醸成)"),
        "中身の見えにくい硬い漢語候補（具体的な観点・対象・自然な語へ開けるか確認）",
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

CALQUE_PATTERNS = [
    (
        "calque",
        re.compile(
            r"(静かに壊れ|黙って(?:無視|失敗|破棄|捨)|理解の入口|議論の出口|考察の土台|"
            r"議論を接続|章に接続|足すものがない|を指している)"
        ),
        "直訳調・場所比喩の候補（誰が何をどうするかを自然な日本語で書けるか確認）",
    ),
]

SLOP_PATTERNS = [
    ("vague_word", re.compile(r"(独特の雰囲気|〜らしさ|とても印象的|すごい表現|いろいろ心配)"), "ふわっとした表現（本文の語句・現地の距離・資料の事実へ具体化を検討）"),
    ("metaphor_verb", re.compile(r"(?<!薬が)(?<!ブレーキが)(効いてくる|刺さる|時間を溶かす|側に倒す|数字で殴る)"), "AI調の比喩動詞（何がどう働くのか具体的に記述）"),
    ("ai_phrase", re.compile(r"(解像度|言語化|落とし込む|肌感|温度感|熱量|主役|両輪|勝ち筋|判断軸|思考のOS|意思決定OS)"), "AI調の比喩・流行語（平易で具体的な語へ）"),
    ("hollow_hyperbole", re.compile(r"(と言っても過言ではない|圧倒的な|革命的な|画期的な|究極の)"), "根拠抜きの誇張定型でないか確認（小説読解・感想の文芸的熟語は許容）"),
    ("filler_intro", re.compile(r"(結論から言うと|重要なのは、|見るべきは|それでは見ていきましょう|深掘りしていきます|いかがでしたでしょうか)"), "不要な前置き・定型の結び"),
    ("say_hedge", re.compile(r"と言える(?:でしょう|だろう)"), "文末の付け足し「と言えるでしょう／だろう」（根拠に応じた「と考えられる」等を検討）"),
    ("mochiron_short", re.compile(r"(?:^|[。　])もちろん、[^。]{1,14}。"), "文頭の「もちろん、」＋短文（「もちろん、」を外せるか確認）"),
    ("thin_evaluation", re.compile(r"(質感が上質|視認性が高い|利便性が高い|使い勝手がよい|可読性が高い)"), "名詞の評価を述語で繰り返す薄い評価文（具体的な事実へ寄せられるか確認）"),
    ("katakana_term", re.compile(r"(ソリューション|アジェンダ|マイルストーン|シナジー|ブラッシュアップ|ディープダイブ|アライン)"), "文学レポートに不要なビジネスカタカナ語候補"),
    ("naku_comma", re.compile(r"(?<!わけ)(?<!から)ではなく、"), "「AではなくB」の「なく」直後の読点（節の切れ目以外なら外せるか検討）"),
    ("two_sentence_neg", re.compile(r"ではない。[^。「『]{1,45}(?:だ|である)。"), "2文に分かれた否定対比候補（「〜ではなく〜である。」の1文にまとめられるか確認）"),
    ("four_no", re.compile(r"[^、。]{1,12}の[^、。]{1,12}の[^、。]{1,12}の[^、。]{1,12}の[^、。]{1,12}"), "「の」の4連続候補（動詞や別の助詞でほどけるか確認）"),
    ("em_dash", re.compile(r"(?:——|──|――|—)"), "地の文のダッシュ記号（句読点と助詞でつなげるか確認）"),
]

EMOJI_RE = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u27BF]")
BOLD_BROKEN_RE = re.compile(r"[^\s*](\*\*[「『（][^*\n]+?[」』）]\*\*)[^\s*]")
BOLD_LABEL_BULLET_RE = re.compile(r"^\s*(?:[-*+]|\d+\.)\s+\*\*[^*]+\*\*\s*[:：]")

PAUSE_COMMA_RE = re.compile(r"(?:^|[。　])([^、。　「『（]{1,5}(?:は|が|を|も))、")
KEEP_TOPICS = {"では", "には", "とは", "または", "あるいは", "さらには", "つぎに", "次に", "一方"}

DOUBLED_JOSHI_RE = re.compile(r"[一-龥ァ-ヶー]{1,10}(は|が)[一-龥ァ-ヶー]{1,10}\1(?![はも])")

HEDGES = (
    "と考えられる",
    "と思われる",
    "可能性がある",
    "示唆する",
    "推測される",
    "の範囲では",
    "かもしれない",
    "のように読める",
)

NOMINALIZATION_PATTERNS: list[tuple[str, re.Pattern[str]]] = [
    ("が可能", re.compile(r"が可能(?:です|でした|だ|である|となり|となる|となっ|になり|になる|になっ|な|に|で|。|、)")),
    ("することが可能", re.compile(r"することが可能")),
    ("の実施", re.compile(r"の実施")),
    ("を実施", re.compile(r"を実施(?:し|す|さ)")),
    ("を担保", re.compile(r"を担保")),
    ("を図る", re.compile(r"を図(?:る|り|っ|ら|れ)")),
    ("に資する", re.compile(r"に資(?:する|し|さ)")),
    ("につながる", re.compile(r"につなが(?:る|り|っ|ら)")),
    ("の観点から", re.compile(r"の観点(?:から|で|では)")),
    ("に関して", re.compile(r"に関(?:して|し|する)")),
    ("を行う", re.compile(r"を行(?:う|い|っ|わ|え)")),
    ("不可能", re.compile(r"(?:は|が)不可能")),
]

KANJI_NO_CHAIN_RE = re.compile(r"[一-龥]{2,}の[一-龥]{2,}の[一-龥]{2,}")
TENTATIVE_STATUS_RE = re.compile(r"(未定|未確認|調査中|検討中|撮影予定|選定予定|仮枠|要確認)")
NOTE_REF_RE = re.compile(r"[（(]注\s*(\d+)[）)]")
NOTE_DEF_RE = re.compile(r"^[（(［\[]?注?\s*(\d+)[）)］\]]")
NUMBER_TOKEN_RE = re.compile(
    r"\d+(?:\.\d+)?(?:年|月|日|頁|ページ|字|行|m|km|%|割|倍|人|冊|軒|丁|間)?"
    r"|[一二三四五六七八九十百千]+(?:年|月|日|丁|間|尺|寸|軒|冊)"
)
NEGATION_RE = re.compile(r"(ない|なかっ|ず|ぬ|ではなく|ではない|ありません|ません)")
AI_AGENT_NAME_RE = re.compile(
    r"\b(claude|codex|chatgpt|openai|anthropic|gemini|antigravity|copilot|cursor|python-docx)\b",
    re.I,
)
KANJI_CHAR_RE = re.compile(r"[一-龥々〆ヵヶ]")
CONNECTIVE_HEAD_RE = re.compile(r"^(さらに|また|これにより|そして|加えて)、")


@dataclass
class LintReport:
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    infos: list[str] = field(default_factory=list)
    sections: list[tuple[str, int]] = field(default_factory=list)
    prose_sentences: list[str] = field(default_factory=list)
    quotes: list[str] = field(default_factory=list)
    body_note_nums: list[int] = field(default_factory=list)
    defined_note_nums: list[int] = field(default_factory=list)
    kanji_ratio: float = 0.0


def strip_urls_and_code(line: str) -> str:
    no_url = re.sub(r"https?://\S+", "", line)
    return re.sub(r"`[^`]+`", "", no_url)


def split_sentences(text: str) -> list[str]:
    parts = re.findall(r"[^。！？\n]+[。！？]?", text)
    return [p.strip() for p in parts if p.strip()]


def extract_inline_quotes(line: str) -> list[str]:
    return re.findall(r"「[^」]+」|『[^』]+』", line)


def check_prose_line(
    label: str,
    raw: str,
    in_notes: bool,
    errors: list[str],
    warnings: list[str],
    infos: list[str],
) -> str:
    """1行の点検を行い、引用を除いた地の文文字列を返す（ブロック引用や注では空文字）。"""
    stripped = raw.strip()
    clean = strip_urls_and_code(raw)

    if "，" in clean or "．" in clean:
        errors.append(f"{label} [punctuation] 「，．」が含まれています（「、。」に統一）: {stripped[:50]}")

    if PROHIBITED_SOURCE_RE.search(raw):
        errors.append(f"{label} [prohibited_source] 使用禁止の情報源・素材（Wikipedia・いらすとや等）: {stripped[:50]}")

    if UNSOLICITED_AI_RE.search(raw):
        warnings.append(f"{label} [ai_disclosure] AI利用申告らしき記述があります（課題で指定されていない場合は削除）: {stripped[:50]}")

    if BOLD_BROKEN_RE.search(raw):
        infos.append(f"{label} [bold_not_rendered] Markdownの太字（**）が括弧と接して表示崩れする恐れがあります: {stripped[:45]}")

    if BOLD_LABEL_BULLET_RE.match(raw):
        infos.append(f"{label} [bold_label_list] 太字ラベル＋コロンの箇条書きです（段落文章へなじませるか太字を外せるか確認）")

    if EMOJI_RE.search(clean):
        infos.append(f"{label} [emoji] 絵文字が含まれています（学術レポート・ガイドブックでは削除を検討）")

    if in_notes or raw.startswith("　　"):
        return ""

    prose_only = re.sub(r"「[^」]*」|『[^』]*』", "「引用」", clean)

    if POLITE_END_RE.search(prose_only):
        warnings.append(f"{label} [style_mix] 地の文に敬体（です・ます調）の候補があります（常体「だ・である」に統一）: {stripped[:50]}")

    for code, pat, msg in SPOKEN_PATTERNS:
        m = pat.search(prose_only)
        if m:
            warnings.append(f"{label} [{code}] {msg}（「{m.group(0).strip()}」）")

    m_ranuki = RA_NUKI_RE.search(prose_only)
    if m_ranuki:
        warnings.append(f"{label} [ra_nuki] ら抜き言葉の候補（「{m_ranuki.group(0)}」→「{m_ranuki.group(1)}られ{m_ranuki.group(2)}」）")

    m_jargon = SCHOLAR_JARGON_RE.search(prose_only)
    if m_jargon:
        infos.append(
            f"{label} [scholar_jargon] 学者風の難解な批評用語候補（「{m_jargon.group(0)}」→ 平易で具体的な学生考察の言葉へ言い換えを検討）"
        )

    m_renyo = RENYO_NOUN_RE.search(prose_only)
    if m_renyo:
        infos.append(
            f"{label} [renyo_noun] 他動詞連用形の名詞化候補（「{m_renyo.group(0)}」→ 動詞文または定着した漢語名詞を検討）"
        )

    for code, pat, msg in WAGO_KANGO_PATTERNS:
        m = pat.search(prose_only)
        if m:
            infos.append(f"{label} [{code}] {msg}（「{m.group(0)}」）")

    for code, pat, msg in KANJI_OPEN_PATTERNS:
        m = pat.search(prose_only)
        if m:
            infos.append(f"{label} [{code}] {msg}（「{m.group(0)}」）")

    for code, pat, msg in CALQUE_PATTERNS:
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
            infos.append(f"{label} [pause_comma] 短い主語・主題・目的語直後の読点候補（「{phrase}、」）")

    m_joshi = DOUBLED_JOSHI_RE.search(prose_only)
    if m_joshi:
        infos.append(f"{label} [doubled_joshi] 同一助詞「{m_joshi.group(1)}」の近接重複候補（「{m_joshi.group(0)}」）")

    # 1文内の読点過多・同一文末3連続・同一接続詞連続
    sents = split_sentences(prose_only.lstrip("　"))
    prev_end = ""
    end_streak = 0
    prev_conn = ""
    for s in sents:
        comma_cnt = s.count("、")
        if comma_cnt >= 5:
            infos.append(f"{label} [max_ten] 1文に読点が{comma_cnt}個あります（係り先が曖昧なら文の分割や読点整理を検討）: {s[:36]}…")

        end_m = re.search(r"(である。|だった。|ていた。|考える。|られる。|た。)$", s)
        cur_end = end_m.group(1) if end_m else ""
        if cur_end and cur_end == prev_end:
            end_streak += 1
            if end_streak == 3:
                infos.append(f"{label} [sentence_end_rep] 同じ文末「〜{cur_end}」が3文以上連続しています（推量の強さを変えずに文のまとめ方を検討）")
        else:
            prev_end = cur_end
            end_streak = 1 if cur_end else 0

        conn_m = CONNECTIVE_HEAD_RE.match(s)
        cur_conn = conn_m.group(1) if conn_m else ""
        if cur_conn and cur_conn == prev_conn:
            infos.append(f"{label} [connective_rep] 文頭の接続詞「{cur_conn}、」が連続しています（実際の論理関係を確認）")
        prev_conn = cur_conn

    return prose_only


def analyze_markdown_text(text: str) -> LintReport:
    rep = LintReport()
    lines = text.split("\n")

    in_code = False
    in_notes = False
    cur_sec = "冒頭"
    cur_chars = 0
    prose_accum: list[str] = []

    for idx, raw in enumerate(lines, 1):
        if raw.startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            continue

        if raw.startswith("#"):
            if cur_sec != "冒頭" or cur_chars > 0:
                rep.sections.append((cur_sec, cur_chars))
            cur_sec = raw.lstrip("#").strip()
            cur_chars = 0
            in_notes = "注" in cur_sec or "参考文献" in cur_sec
            if "、" in cur_sec:
                rep.infos.append(f"L{idx} [heading_comma] 見出しに読点があります: {cur_sec}")
            if cur_sec.endswith("について"):
                rep.infos.append(f"L{idx} [heading_about] 見出し末尾の「〜について」は簡潔な項目名を検討: {cur_sec}")
            continue

        stripped = raw.strip()
        if (
            not stripped
            or stripped.startswith("|")
            or stripped.startswith("---")
            or stripped.startswith("<!--")
            or stripped.startswith("![")
        ):
            continue

        if in_notes:
            m_def = NOTE_DEF_RE.match(stripped)
            if m_def:
                rep.defined_note_nums.append(int(m_def.group(1)))
            check_prose_line(f"L{idx}", raw, True, rep.errors, rep.warnings, rep.infos)
            continue

        # 本文中の注番号・引用抽出
        for m_ref in NOTE_REF_RE.finditer(raw):
            rep.body_note_nums.append(int(m_ref.group(1)))
        if raw.startswith("　　"):
            rep.quotes.append(raw.strip())
        else:
            rep.quotes.extend(extract_inline_quotes(raw))

        if re.match(r"^(\s*[-*+] |\s*\d+\. )", raw):
            rep.warnings.append(f"L{idx} [bullet_body] 本文に箇条書きがあります（段落文章への書き直しを確認）: {stripped[:50]}")
            check_prose_line(f"L{idx}", raw, False, rep.errors, rep.warnings, rep.infos)
            continue

        is_caption = stripped.startswith(("図", "表", "「昭和"))
        is_header_meta = idx <= 5 and not raw.startswith("　")
        if not is_caption and not is_header_meta:
            if not raw.startswith("　"):
                rep.warnings.append(f"L{idx} [indent] 段落冒頭が全角1字下げ（またはブロック引用2字下げ）になっていません: {stripped[:40]}")
            cur_chars += len(raw.lstrip("　"))

        prose_line = check_prose_line(f"L{idx}", raw, False, rep.errors, rep.warnings, rep.infos)
        if prose_line and not is_caption and not is_header_meta:
            prose_accum.append(prose_line)
            rep.prose_sentences.extend(split_sentences(prose_line.lstrip("　")))

    rep.sections.append((cur_sec, cur_chars))

    # 注1の使用テキスト確認と1対1対応確認
    note_lines = [l.strip() for l in lines if re.match(r"^[（(［\[]?注?\s*1[）)］\]]", l.strip())]
    if note_lines and "使用テキスト" not in note_lines[0] and "底本" not in note_lines[0]:
        rep.warnings.append("[note1_text] 注の先頭（注1）に「使用テキスト（底本）」の明記が見当たりません。")

    if rep.defined_note_nums or rep.body_note_nums:
        body_set = set(rep.body_note_nums)
        def_set = set(rep.defined_note_nums)
        missing_defs = sorted(body_set - def_set)
        unused_defs = sorted(def_set - body_set)
        if missing_defs:
            rep.warnings.append(f"[note_mismatch] 本文にある注番号に対応する注リスト項目がありません: 注{', 注'.join(map(str, missing_defs))}")
        if unused_defs:
            rep.infos.append(f"[note_unused] 注リストにある番号が本文中で参照されていません: 注{', 注'.join(map(str, unused_defs))}")

    # 地の文の漢字率算出
    joined_prose = re.sub(r"\s+|「引用」|[（(]注\d+[）)]", "", "".join(prose_accum))
    if len(joined_prose) >= 20:
        kanji_cnt = len(KANJI_CHAR_RE.findall(joined_prose))
        rep.kanji_ratio = (kanji_cnt / len(joined_prose)) * 100.0
    if len(joined_prose) >= 100:
        if rep.kanji_ratio > 43.0:
            rep.infos.append(
                f"[kanji_ratio] 地の文の漢字率が {rep.kanji_ratio:.1f}% と高めです（目安25〜38%。漢語の詰まりや名詞化を和語でほぐせるか確認）"
            )
        elif rep.kanji_ratio < 18.0:
            rep.infos.append(
                f"[kanji_ratio] 地の文の漢字率が {rep.kanji_ratio:.1f}% と低めです（目安25〜38%。ひらがなの開きすぎがないか確認）"
            )

    return rep


def print_section_counts(sections: list[tuple[str, int]], kanji_ratio: float = 0.0) -> None:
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
    if kanji_ratio > 0:
        print(f"  * 地の文の漢字率: {kanji_ratio:.1f}%  [目安: 25〜38%]")


def inspect_markdown(path: pathlib.Path) -> int:
    rep = analyze_markdown_text(path.read_text(encoding="utf-8"))
    print(f"=== sakai-skill 原稿点検 (lint): {path.name} ===")
    print_section_counts(rep.sections, rep.kanji_ratio)
    return print_summary(rep.errors, rep.warnings, rep.infos)


def count_nominalizations(sentences: list[str]) -> tuple[int, int]:
    nom_total = 0
    kno_total = 0
    for s in sentences:
        spans: list[tuple[int, int]] = []
        for _, pat in NOMINALIZATION_PATTERNS:
            for m in pat.finditer(s):
                st, en = m.span()
                if not any(not (en <= a or st >= b) for a, b in spans):
                    spans.append((st, en))
        nom_total += len(spans)
        kno_total += len(KANJI_NO_CHAIN_RE.findall(s))
    return nom_total, kno_total


def count_hedges(text_or_sents: list[str]) -> dict[str, int]:
    joined = "\n".join(text_or_sents)
    return {h: joined.count(h) for h in HEDGES}


def extract_number_tokens(sentences: list[str]) -> list[str]:
    joined = "\n".join(sentences)
    no_notes = NOTE_REF_RE.sub("", joined)
    return NUMBER_TOKEN_RE.findall(no_notes)


def find_state_file(state_dir: pathlib.Path | None, target_path: pathlib.Path) -> pathlib.Path:
    if state_dir is not None:
        return state_dir / "last-run.json"
    cur = target_path.resolve().parent
    for parent in [cur, *cur.parents]:
        if (parent / ".git").exists():
            return parent / ".sakai-check" / "last-run.json"
    return pathlib.Path.cwd() / ".sakai-check" / "last-run.json"


def sha256_file(path: pathlib.Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def run_comparison(
    final_path: pathlib.Path,
    source_path: pathlib.Path | None,
    material_path: pathlib.Path | None,
    state_dir: pathlib.Path | None,
    no_record: bool,
    fail_on_meaning_risk: bool,
) -> int:
    final_text = final_path.read_text(encoding="utf-8")
    final_rep = analyze_markdown_text(final_text)
    mode = "revise" if source_path is not None else "compose"

    meaning_risks: list[str] = []
    hedge_warnings: list[str] = []
    stiffness_notes: list[str] = []
    comma_notes: list[str] = []
    material_notes: list[str] = []
    diff_previews: list[str] = []

    src_rep: LintReport | None = None
    if source_path is not None:
        src_text = source_path.read_text(encoding="utf-8")
        src_rep = analyze_markdown_text(src_text)

        # 0. 変更箇所の要約（最大8組）
        src_lines = [l for l in src_text.splitlines() if l.strip()]
        fin_lines = [l for l in final_text.splitlines() if l.strip()]
        sm_lines = difflib.SequenceMatcher(a=src_lines, b=fin_lines)
        for tag, i1, i2, j1, j2 in sm_lines.get_opcodes():
            if tag == "equal":
                continue
            before_snip = " / ".join(s.strip()[:42] for s in src_lines[i1:i2]) or "(なし)"
            after_snip = " / ".join(s.strip()[:42] for s in fin_lines[j1:j2]) or "(削除)"
            if len(diff_previews) < 8:
                diff_previews.append(f"[{tag}] 元: {before_snip}  =>  後: {after_snip}")

        # 1. 引用文字列の改変検査（最重要）
        if src_rep.quotes != final_rep.quotes:
            missing_q = [q for q in src_rep.quotes if q not in final_rep.quotes]
            added_q = [q for q in final_rep.quotes if q not in src_rep.quotes]
            for q in missing_q[:5]:
                meaning_risks.append(f"[quote_changed] 原文にあった直接引用・ブロック引用が変化または消失しています: {q[:48]}")
            for q in added_q[:5]:
                meaning_risks.append(f"[quote_added] 最終稿で新しい引用が追加または変更されています（底本と一字一句照合）: {q[:48]}")

        # 2. 注番号の変化検査
        if src_rep.body_note_nums != final_rep.body_note_nums:
            meaning_risks.append(
                f"[citation_changed] 本文中の注番号の並びが変化しています: 元 {src_rep.body_note_nums} -> 後 {final_rep.body_note_nums}"
            )

        # 3. 数値・年号・距離の変化検査
        src_nums = extract_number_tokens(src_rep.prose_sentences)
        fin_nums = extract_number_tokens(final_rep.prose_sentences)
        if sorted(src_nums) != sorted(fin_nums):
            removed_n = sorted(set(src_nums) - set(fin_nums))
            added_n = sorted(set(fin_nums) - set(src_nums))
            if removed_n or added_n:
                meaning_risks.append(
                    f"[number_changed] 地の文の数値・年号・距離表記が変化しています（消えた値: {removed_n or 'なし'} / 増えた値: {added_n or 'なし'}）"
                )

        # 4. 未確定状態の消失検査
        src_statuses = set(TENTATIVE_STATUS_RE.findall(src_text))
        fin_statuses = set(TENTATIVE_STATUS_RE.findall(final_text))
        lost_statuses = sorted(src_statuses - fin_statuses)
        if lost_statuses:
            meaning_risks.append(
                f"[status_lost] 原文にあった未確定・仮置き表示 {lost_statuses} が最終稿から消えています（未実施の調査を確定事実にしていないか確認）"
            )

        # 5. 対応文の否定反転・読点増加検査
        for s_old in src_rep.prose_sentences:
            best_ratio = 0.0
            best_new = ""
            for s_new in final_rep.prose_sentences:
                if s_old == s_new:
                    best_ratio = 1.0
                    best_new = s_new
                    break
                r = difflib.SequenceMatcher(a=s_old, b=s_new).ratio()
                if r > best_ratio:
                    best_ratio = r
                    best_new = s_new
            if 0.52 <= best_ratio < 1.0 and best_new:
                old_neg = bool(NEGATION_RE.search(s_old))
                new_neg = bool(NEGATION_RE.search(best_new))
                if old_neg != new_neg:
                    meaning_risks.append(
                        f"[negation_changed] 文の肯定・否定が変化した可能性があります:\n      元: {s_old[:52]}\n      後: {best_new[:52]}"
                    )
                if best_new.count("、") - s_old.count("、") >= 2 and len(comma_notes) < 5:
                    comma_notes.append(f"読点 +{best_new.count('、') - s_old.count('、')}: {best_new[:56]}")

        # 6. 慎重表現（hedges）の減少検査
        src_hedges = count_hedges(src_rep.prose_sentences)
        fin_hedges = count_hedges(final_rep.prose_sentences)
        for h in HEDGES:
            if fin_hedges[h] < src_hedges[h]:
                hedge_warnings.append(
                    f"慎重表現「{h}」が {src_hedges[h]}件 -> {fin_hedges[h]}件 に減っています（推量を断定に変えていないか確認）"
                )

        # 7. 文体の硬化（漢字率・名詞化・漢語の「の」連続）検査
        src_nom, src_kno = count_nominalizations(src_rep.prose_sentences)
        fin_nom, fin_kno = count_nominalizations(final_rep.prose_sentences)
        if final_rep.kanji_ratio - src_rep.kanji_ratio >= 2.5:
            stiffness_notes.append(
                f"地の文の漢字率が上昇しています: {src_rep.kanji_ratio:.1f}% -> {final_rep.kanji_ratio:.1f}%"
            )
        if fin_nom > src_nom:
            stiffness_notes.append(f"名詞化の言い回しが増加しています: {src_nom}件 -> {fin_nom}件")
        if fin_kno > src_kno:
            stiffness_notes.append(f"「漢語＋の」3連続が増加しています: {src_kno}件 -> {fin_kno}件")

        # 8. 文書全体の読点増加検査（yomiyasu v2.5 基準: 総数 +3 以上かつ 1文平均 +0.30 以上）
        src_commas = sum(s.count("、") for s in src_rep.prose_sentences)
        fin_commas = sum(s.count("、") for s in final_rep.prose_sentences)
        src_avg_c = src_commas / max(1, len(src_rep.prose_sentences))
        fin_avg_c = fin_commas / max(1, len(final_rep.prose_sentences))
        if not (fin_commas - src_commas >= 3 and fin_avg_c - src_avg_c >= 0.30):
            comma_notes.clear()
        else:
            comma_notes.insert(
                0,
                f"地の文の読点が増えています: {src_commas}個（平均{src_avg_c:.2f}/文） -> {fin_commas}個（平均{fin_avg_c:.2f}/文）",
            )

    # 9. 調査資料（--material）との照合
    if material_path is not None:
        mat_text = material_path.read_text(encoding="utf-8")
        fin_nums = sorted(set(extract_number_tokens(final_rep.prose_sentences)))
        ungrounded_nums = [
            n for n in fin_nums if n not in mat_text and not re.fullmatch(r"[1-9](?:章|節|つ)?", n)
        ]
        if ungrounded_nums:
            material_notes.append(
                f"[material_numbers] 渡された資料ファイル内に見当たらない数値・年号・距離があります（原典・使用テキストで確認）: {ungrounded_nums[:12]}"
            )
        mat_statuses = set(TENTATIVE_STATUS_RE.findall(mat_text))
        fin_statuses = set(TENTATIVE_STATUS_RE.findall(final_text))
        dropped_mat_status = sorted(mat_statuses - fin_statuses)
        if dropped_mat_status:
            material_notes.append(
                f"[material_status] 資料にあった未確定語 {dropped_mat_status} が最終稿にありません（確認済みなら問題なし）"
            )

    final_hash = sha256_file(final_path)
    tool_hash = sha256_file(pathlib.Path(__file__).resolve())

    if not no_record:
        rec_file = find_state_file(state_dir, final_path)
        rec_file.parent.mkdir(parents=True, exist_ok=True)
        record = {
            "version": 1,
            "mode": mode,
            "timestamp_utc": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
            "final_path": str(final_path.resolve()),
            "final_sha256": final_hash,
            "source_path": str(source_path.resolve()) if source_path else None,
            "material_path": str(material_path.resolve()) if material_path else None,
            "tool_sha256": tool_hash,
            "counts": {
                "errors": len(final_rep.errors),
                "warnings": len(final_rep.warnings),
                "infos": len(final_rep.infos),
                "meaning_risks": len(meaning_risks),
                "hedge_drops": len(hedge_warnings),
                "stiffness": len(stiffness_notes),
            },
        }
        rec_file.write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    # 出力（yomiyasu_check 互換の案内＋状態行＋各検査節）
    if final_rep.errors or meaning_risks:
        next_action = "必須修正(ERROR)または「■ 意味が変わる恐れ」の候補があります。原文・底本と照合して確認してください。"
    elif final_rep.warnings or hedge_warnings or stiffness_notes or comma_notes:
        next_action = "警告または硬化・慎重表現・読点増加の候補があります。必要な箇所のみ1回整え、再度 run を実行してください。"
    else:
        next_action = "重大な指摘はありません。見直し候補(INFO)を文脈で確認し、提出前に verify を実行してください。"

    print(next_action)
    print(
        f"sakai-check: run mode={mode} errors={len(final_rep.errors)} warnings={len(final_rep.warnings)} "
        f"meaning_risks={len(meaning_risks)} info={len(final_rep.infos)} sha256={final_hash[:12]}"
    )
    print(f"硬化の検査: {'候補' + str(len(stiffness_notes)) + '件（参考）' if stiffness_notes else '候補なし'}")
    print(f"慎重表現の検査: {'候補' + str(len(hedge_warnings)) + '件' if hedge_warnings else '候補なし'}")
    if src_rep is not None:
        src_cand = len(src_rep.errors) + len(src_rep.warnings) + len(src_rep.infos)
        fin_cand = len(final_rep.errors) + len(final_rep.warnings) + len(final_rep.infos)
        print(f"見直し候補: 原文 {src_cand}件 → 最終稿 {fin_cand}件（件数は点数ではない。増減は読みやすさの良し悪しを示さない）")
    else:
        fin_cand = len(final_rep.errors) + len(final_rep.warnings) + len(final_rep.infos)
        print(f"見直し候補: 最終稿 {fin_cand}件（件数は点数ではない）")

    print_section_counts(final_rep.sections, final_rep.kanji_ratio)

    if diff_previews:
        print("\n■ 直した箇所（先頭要約）")
        for line in diff_previews:
            print(" ", line)

    if meaning_risks:
        print("\n■ 意味が変わる恐れ（原文・底本と必ず照合）")
        for item in meaning_risks:
            print("  RISK :", item)

    if hedge_warnings:
        print("\n■ 慎重な言い方の減少")
        for item in hedge_warnings:
            print("  HEDGE:", item)

    if stiffness_notes:
        print("\n■ 文体の硬化（参考：自然な和語を無理に硬い漢語・名詞化へ変えていないか）")
        for item in stiffness_notes:
            print("  STIFF:", item)

    if comma_notes:
        print("\n■ 読点の増加")
        for item in comma_notes:
            print("  COMMA:", item)

    if material_notes:
        print("\n■ 資料との照合")
        for item in material_notes:
            print("  MAT  :", item)

    rc = print_summary(final_rep.errors, final_rep.warnings, final_rep.infos)
    if fail_on_meaning_risk and meaning_risks:
        return 1
    return rc


def verify_final(final_path: pathlib.Path, state_dir: pathlib.Path | None) -> int:
    rec_file = find_state_file(state_dir, final_path)
    if not rec_file.is_file():
        print(f"NG: 検査記録が見つかりません ({rec_file})。先に `run --final` を実行してください。")
        print("sakai-check: unverified reason=no_record")
        return 1

    try:
        rec = json.loads(rec_file.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        print(f"NG: 検査記録を読み込めません ({exc})。")
        print("sakai-check: unverified reason=corrupt_record")
        return 1

    cur_hash = sha256_file(final_path)
    cur_tool = sha256_file(pathlib.Path(__file__).resolve())
    if rec.get("tool_sha256") != cur_tool:
        print("NG: 検査スクリプトが更新されています。もう一度 `run --final` を実行してください。")
        print(f"sakai-check: unverified reason=tool_changed sha256={cur_hash[:12]}")
        return 1
    if rec.get("final_sha256") != cur_hash:
        print("NG: 最終稿が最後の `run` 実行時から変更されています。`run` をやり直してから verify してください。")
        print(
            f"sakai-check: unverified reason=hash_mismatch recorded={str(rec.get('final_sha256', ''))[:12]} current={cur_hash[:12]}"
        )
        return 1

    counts = rec.get("counts", {})
    print("OK: ハッシュが記録と合いました。最終稿は最後に検査した内容と一致しています。")
    print(
        f"sakai-check: verified sha256={cur_hash[:12]} mode={rec.get('mode', 'unknown')} "
        f"errors={counts.get('errors', 0)} warnings={counts.get('warnings', 0)} "
        f"meaning_risks={counts.get('meaning_risks', 0)}"
    )
    return 0


def classify_hex_color(val: str) -> tuple[str, str]:
    """6桁16進カラーを ('neutral' | 'chromatic' | 'neon', 正規化HEX) に分類する。"""
    v = val.strip().upper()
    if v in {"AUTO", "NONE", "NIL", ""}:
        return ("neutral", v)
    if len(v) == 6 and all(c in "0123456789ABCDEF" for c in v):
        r, g, b = int(v[0:2], 16), int(v[2:4], 16), int(v[4:6], 16)
        max_c, min_c = max(r, g, b), min(r, g, b)
        spread = max_c - min_c
        if spread <= 28:
            return ("neutral", v)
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

        if "docProps/core.xml" in names:
            core_root = ET.fromstring(zf.read("docProps/core.xml"))
            creator = (core_root.findtext("dc:creator", default="", namespaces=ns) or "").strip()
            last_mod_by = (core_root.findtext("cp:lastModifiedBy", default="", namespaces=ns) or "").strip()
            created_raw = core_root.findtext("dcterms:created", default="", namespaces=ns)
            modified_raw = core_root.findtext("dcterms:modified", default="", namespaces=ns)

            print("\n[メタデータ・タイムスタンプ]")
            print(f"  - creator       : {creator or '(空欄：利用者あと入力用)'}")
            print(f"  - lastModifiedBy: {last_mod_by or '(空欄：利用者あと入力用)'}")
            print(f"  - created       : {created_raw or '(未設定)'}")
            print(f"  - modified      : {modified_raw or '(未設定)'}")

            for field_name, field_val in (("creator", creator), ("lastModifiedBy", last_mod_by)):
                if AI_AGENT_NAME_RE.search(field_val):
                    errors.append(f"[metadata] {field_name} に AI エージェント名またはツール既定名が含まれています: {field_val}")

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


def run_single_file(path: pathlib.Path, max_colors: int, allow_neon: bool) -> int:
    if not path.is_file():
        print(f"ファイルが見つかりません: {path}", file=sys.stderr)
        return 2
    if path.suffix.lower() == ".docx":
        return inspect_docx(path, max_colors=max_colors, allow_neon=allow_neon)
    return inspect_markdown(path)


def main(argv: list[str] | None = None) -> int:
    args_list = list(sys.argv[1:] if argv is None else argv)

    # 後方互換: 第1引数がサブコマンドでない場合は `lint <file> ...` として扱う
    subcommands = {"lint", "run", "verify", "-h", "--help"}
    if args_list and args_list[0] not in subcommands:
        args_list = ["lint", *args_list]

    parser = argparse.ArgumentParser(
        description="sakai-skill の原稿点検 (lint)・推敲前後差分と意味保持検査 (run)・提出前ハッシュ照合 (verify) を実行します。"
    )
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_lint = sub.add_parser("lint", help="単独の原稿 (.md/.txt) または Word (.docx) を点検します（サブコマンド省略時の既定）")
    p_lint.add_argument("file", type=pathlib.Path, help="点検対象ファイル (.md/.txt/.docx)")
    p_lint.add_argument("--max-colors", type=int, default=3, help=".docx で許容する有彩色の色数目安（既定: 3）")
    p_lint.add_argument("--allow-neon", action="store_true", help="明示指示がある場合に .docx のネオン系カラー警告を抑止")

    p_run = sub.add_parser("run", help="推敲前 (--source) と最終稿 (--final)、調査資料 (--material) の差分・意味変化リスク・硬化・慎重表現を検査します")
    p_run.add_argument("--final", required=True, type=pathlib.Path, help="推敲後の最終稿ファイル (.md/.txt)")
    p_run.add_argument("--source", type=pathlib.Path, help="推敲前の原稿ファイル (.md/.txt)")
    p_run.add_argument("--material", type=pathlib.Path, help="調査メモ・原文抜き書き資料ファイル (.md/.txt)")
    p_run.add_argument("--state-dir", type=pathlib.Path, help="検査記録の保存先フォルダ（省略時は .sakai-check/）")
    p_run.add_argument("--no-record", action="store_true", help="検査記録ファイルを保存しない")
    p_run.add_argument("--fail-on-meaning-risk", action="store_true", help="意味が変わる恐れが1件以上ある場合に終了コード1を返す")

    p_ver = sub.add_parser("verify", help="最終稿ファイルが直近の run 検査時と一致するかを SHA-256 ハッシュで照合します")
    p_ver.add_argument("--final", required=True, type=pathlib.Path, help="提出直前の最終稿ファイル (.md/.txt)")
    p_ver.add_argument("--state-dir", type=pathlib.Path, help="検査記録の保存先フォルダ（省略時は .sakai-check/）")

    parsed = parser.parse_args(args_list)

    if parsed.cmd == "lint":
        return run_single_file(parsed.file, max_colors=parsed.max_colors, allow_neon=parsed.allow_neon)

    if parsed.cmd == "run":
        for label, fp in (("final", parsed.final), ("source", parsed.source), ("material", parsed.material)):
            if fp is not None and not fp.is_file():
                print(f"{label} ファイルが見つかりません: {fp}", file=sys.stderr)
                return 2
        return run_comparison(
            final_path=parsed.final,
            source_path=parsed.source,
            material_path=parsed.material,
            state_dir=parsed.state_dir,
            no_record=parsed.no_record,
            fail_on_meaning_risk=parsed.fail_on_meaning_risk,
        )

    if parsed.cmd == "verify":
        if not parsed.final.is_file():
            print(f"final ファイルが見つかりません: {parsed.final}", file=sys.stderr)
            return 2
        return verify_final(final_path=parsed.final, state_dir=parsed.state_dir)

    return 2


if __name__ == "__main__":
    raise SystemExit(main())

# 自動検査・前後差分・最終照合ガイド（`yomiyasu` 検査機能の統合）

`sakai-skill` に同梱された [check_draft.py](../scripts/check_draft.py) は、`sakai` の配点0点回避ルール・`homework-glowup` の `.docx` 仕上げ検査に加え、[yomiyasu](https://github.com/nanaism/yomiyasu) の3段階検査アーキテクチャ（**単独 `lint` → 推敲前後の `run` 差分・意味変化リスク・硬化・慎重表現・資料照合検査 → 提出直前の `verify` ハッシュ照合**）を文学レポート向けに統合している。

> **検査結果の扱いに関する大原則（`yomiyasu` 共通）**
> スクリプトが出す `INFO`（見直し候補）は「文脈に照らして確かめる箇所」であり、**点数や合否スコアではない**。候補件数を0件にするためだけに自然な文を不自然に言い換えたり、小説読解に必要な文芸的熟語や慎重表現を削ったりしてはならない。推敲後の手直しは原則1回にとどめ、直したあとは必ず再実行して意味が変わっていないことを確かめる。

---

## 1. 実行コマンドの3モード

スクリプトは Python 3.10 以上の標準ライブラリのみで動作し、外部通信や `__pycache__` の生成を行わない。

### モードA: 単独ファイルの点検（`lint` / 既定モード）
執筆直後の原稿（`.md` / `.txt`）や、組版後の Word ファイル（`.docx`）を単独で点検する。

```bash
# Markdown / テキスト原稿の点検（サブコマンド省略可）
python3 <path-to-sakai-skill>/scripts/check_draft.py draft.md
python3 <path-to-sakai-skill>/scripts/check_draft.py lint draft.md

# Word (.docx) 提出物の点検（本文＋有彩色数・ネオン系・作成者メタデータ・タイムスタンプ）
python3 <path-to-sakai-skill>/scripts/check_draft.py report.docx
python3 <path-to-sakai-skill>/scripts/check_draft.py lint report.docx --max-colors 4
```

### モードB: 推敲前後の比較・資料照合・検査記録の保存（`run`）
草稿（`--source`）を推敲して最終稿（`--final`）を作ったとき、または調査メモ・抜き書き資料（`--material`）から原稿を起こしたときに実行する。`lint` に加えて前後差分・意味変化リスク・慎重表現の減少・文体の硬化・読点の増加・資料照合を一括実行し、検査記録（既定は作業フォルダの `.sakai-check/last-run.json`、`--no-record` で保存抑止可）を残す。

```bash
# 推敲前後の比較（lint + diff + 意味変化リスク + 硬化 + 慎重表現 + 読点増加）
python3 <path-to-sakai-skill>/scripts/check_draft.py run --source draft_before.md --final draft_final.md

# 調査メモ・原文抜き書き資料（--material）も突き合わせる場合
python3 <path-to-sakai-skill>/scripts/check_draft.py run --source draft_before.md --final draft_final.md --material research_notes.md

# 新規作成原稿を調査資料と照合する場合（--source なし）
python3 <path-to-sakai-skill>/scripts/check_draft.py run --final draft_final.md --material research_notes.md
```

### モードC: 提出直前の最終ハッシュ照合（`verify`）
提出・組版出力の直前に、最終稿ファイルが最後に `run` で検査した内容と1バイトも違わないか（検査後に無検証の編集が入っていないか）を SHA-256 ハッシュで照合する。`verify` のあとに1字でも編集した場合は、`run` と `verify` をやり直す。

```bash
python3 <path-to-sakai-skill>/scripts/check_draft.py verify --final draft_final.md
```

### モードD: 参考画像の埋め込みと編集可能な Word（`.docx`）組版出力（`build_docx.py`）
`verify` を通過した最終稿 Markdown から、後から利用者が学年・コース・番号・氏名を入力できる編集可能な Word 文書（`.docx`）を生成する。Python 3.10 以上の標準ライブラリのみで動作し、PNG / JPEG 画像の元画素と縦横比を保った埋め込み（未添付箇所は自動で灰色仮枠にフォールバック）、落ち着いた濃紺アクセント（`#1E3A5F`）付きの引用左罫線、クリーンな作成者メタデータ（既定は空欄 `""`）、タイムスタンプ整合（内部 `modified` と `mtime` の一致、新規作成時のみ約30分前＋微小ずれの `created` 設定、既存 `.docx` 上書き時は既存 `created` 保持）を一括で行う。

```bash
# 既定：A4学年末レポート判、1頁目に「○年○○○○コース△番　氏名」、creator 空欄
python3 <path-to-sakai-skill>/scripts/build_docx.py draft_final.md -o report.docx

# A5文学ガイドブック判（14.8cm × 21.0cm）で出力する場合（---page--- で改頁可）
python3 <path-to-sakai-skill>/scripts/build_docx.py guidebook_final.md -o guidebook.docx --format guidebook

# 利用者から所属・氏名が明示指定されている場合のみ引数で設定可
python3 <path-to-sakai-skill>/scripts/build_docx.py draft_final.md -o report.docx \
  --affiliation "4年○○○○コース1番　○○○○" --author "○○○○"
```

Markdown 原稿内の画像指定は以下の両方に対応する。
- **実画像の埋め込み**：`![図1　キャプション文](images/map.png)`（2行連続で `![左](photo1.jpg)` と `![右](photo2.jpg)` を書き直後に `図2　共通キャプション` を置くと、左右2列の比較写真として自動配置される）
- **未添付時の灰色仮枠**：` ```text ` コードブロック内に仮枠説明を書き（`---` で区切ると左右2列仮枠）、直後の行に `図1　キャプション文` を置くと、`#E5E7EB` 塗り＋`#6B7280` 枠線の仮画像枠として組版される。

出力後は必ず `python3 <path-to-sakai-skill>/scripts/check_draft.py lint report.docx` を実行し、メタデータ・配色・タイムスタンプに警告がないことを確認する。

---

## 2. 各検査セクションの見方と対処基準

### ■ 章・節ごとの文字数と注番号の1対1対応（`sakai` 基準）
- **文字数集計**：見出し・字下げ空白・図表キャプション・注を除いた純粋な本文文字数を章ごとに集計し、学年末レポートの目安（はじめに250〜400字、1章300〜400字、調査分析章合計800字以上、最終考察章400字以上）を満たしているか表示する。
- **注番号の整合（`note_mismatch`）**：本文中の `（注1）`、`（注2）`……と、末尾の注リストの番号に抜け・重複・対応漏れがないか、および `（注1）` に使用テキスト（底本）が明記されているかを検査する。

### ■ 意味が変わる恐れ（`meaning_risk`：`run` モード）
推敲前後で以下の変化が見つかった場合は、意図した事実訂正でない限り**推敲前の表現へ戻す**。
1. **直接引用・ブロック引用の文字列変化（`quote_changed`）**：かぎ括弧「　」『　』または行頭2字下げブロック引用の中身が1字でも変わった・消えた箇所。小説本文や文献の引用改変を防ぐ最重要項目。
2. **注番号の変化・移動（`citation_changed`）**：`（注N）` の番号が変わったり消えたりした箇所。どの主張をどの資料が支えるかが変わってしまうため元の位置を保つ。
3. **数値・年号・距離表記の変化（`number_changed`）**：西暦・元号・ページ数・「五間」「二丁」「十丁」などの漢数字距離が変わった・増減した箇所。
4. **否定・認否の変化（`negation_changed`）**：対応する文で否定（「〜ない」「〜ず」「〜ではなく」）が消えた、または新しく足された箇所。「AではなくB」を直した際にAが肯定側へ反転していないかも確かめる。
5. **未確定状態の消失（`status_lost`）**：原文にあった `未定`、`未確認`、`調査中`、`撮影予定`、`選定予定`、`仮枠` などの留保表現が消え、実施済みの事実であるかのように書き換わった箇所。

### ■ 慎重な言い方の減少（`hedges`：`run` モード）
`と考えられる`、`と思われる`、`可能性がある`、`示唆する`、`推測される`、`の範囲では`、`かもしれない`、`のように読める` の件数が推敲後に減った箇所を表示する。根拠の範囲に合わせて書いた推量や限定を、語尾散らしのために断定（「〜である」）へ変えてしまっていたら元に戻す。

### ■ 文体の硬化の検査（`stiffness`：`run` モード）
推敲前後で以下が増えた場合に参考表示する。
- 地の文の**漢字率**（目安は25〜38%前後。大幅に上昇した場合は漢語過多を疑う）
- **名詞化の言い回し12種**（`が可能`、`することが可能`、`の実施`、`を実施`、`を担保`、`を図る`、`に資する`、`につながる`、`の観点から`、`に関して`、`を行う`、`不可能`）
- **「漢語＋の」の3連続以上**
元の自然な和語動詞文をわざわざ硬い漢語・名詞化に書き換えていたら元の言い回しに戻す（ただし不自然な連用形名詞 `結果の確かめ` を定着した漢語 `結果の確認` に直した箇所はそのままでよい）。

### ■ 読点の増加検査（`comma_increase`：`run` モード）
最終稿の地の文の読点が推敲前より**3個以上増え、かつ1文あたりの平均読点数が0.3個以上増えた**ときに警告し、読点が増えた文を並べて表示する。誤読防止・長い節の切れ目・並列・接続語直後以外の「間を作るだけの読点」が紛れ込んでいれば外す。

### ■ 資料との照合（`material_grounding`：`--material` 指定時）
渡された調査メモや原文抜き書き（`--material`）に含まれない数値・年号が最終稿に現れた場合や、資料側にあった未確定語（`未確認`、`要確認`、`予定`）が最終稿から消えている場合に確認候補として表示する。

### ■ 表現・書式の見直し候補（`lint` 項目）
引用ブロックとかぎ括弧内の原文を保護したうえで、地の文に対して以下を検出する。
- **必須修正（`ERROR`）**：句読点「，．」の混入、使用禁止情報源（Wikipedia・いらすとや）、`.docx` 作成者メタデータへのAIエージェント名混入、不正なタイムスタンプ順序。
- **警告（`WARN`）**：地の文の敬体（です・ます）混入、話し言葉・ら抜き言葉、段落冒頭1字下げ漏れ、本文の箇条書き化、注番号の不一致・注1の使用テキスト欠落、求められていないAI利用申告文、`.docx` のネオン系カラー・有彩色数超過・`mtime` ずれ。
- **文脈確認候補（`INFO`）**：
  - `scholar_jargon`（学者風の難解批評語）
  - `empty_kango` / `kanji_cluster`（空疎な硬い漢語・漢字9字以上の連続）
  - `renyo_noun`（`結果の確かめ` 等の不自然な他動詞連用形名詞）
  - `kanji_koto` / `kanji_tame` / `kanji_dekiru`（形式名詞・補助動詞の漢字表記）
  - `calque`（直訳調5型：非生物の人動作・場所比喩・英語直訳句など）
  - `metaphor_verb` / `ai_phrase` / `vague_word` / `thin_evaluation` / `katakana_term`（AI調比喩動詞・曖昧語・同語反復評価・不要なビジネスカタカナ語）
  - `pause_comma` / `naku_comma` / `two_sentence_neg` / `max_ten`（短い主語・目的語直後の読点、「なく、」、2文否定対比、1文読点5個以上）
  - `four_no` / `doubled_joshi` / `sentence_end_rep` / `connective_rep`（「の」4連続、助詞の近接重複、同一文末3連続、同一接続詞の連続）
  - `bold_not_rendered` / `bold_label_list` / `em_dash` / `emoji`（表示崩れ太字、太字ラベル箇条書き、装飾ダッシュ、絵文字）

---

## 3. 環境に `yomiyasu` 本体が導入されている場合の連携

利用者の環境に [yomiyasu](https://github.com/nanaism/yomiyasu) の `yomiyasu_check.py` がインストールされている場合は、`check_draft.py`（`sakai` 固有規則・引用保護・注1検査・`.docx` メタデータ検査）に加えて、`--doc-type paper` を指定して `yomiyasu_check.py` を併用してもよい。

```bash
python3 <path-to-yomiyasu>/scripts/yomiyasu_check.py run --source draft_before.md --final draft_final.md --doc-type paper --fact-gaps
python3 <path-to-yomiyasu>/scripts/yomiyasu_check.py verify --final draft_final.md
```

併用時の注意点として、`yomiyasu` 側で `美学`・`宿命`・`凝縮`・`冷徹`・`深淵` などの文芸的熟語が見直し候補に挙がった場合でも、小説作品の作風分析や読後感として文脈・根拠に合っている箇所は**無理に日常語へ書き換えず**、「文学作品の読解・感想として意図して残した表現」として保持する。

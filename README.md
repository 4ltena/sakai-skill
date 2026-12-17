# sakai-skill

近畿圏を舞台とする近代日本文学の現地調査レポート（A4学年末レポート）、A5文学ガイドブック（10頁完成版／4頁抜粋版）、短編読解レポートを、`sakai` の評価基準に沿って設計・調査・執筆・組版・点検するためのAgent Skillです。

## できること

- **最小入力からの一気通貫作成と Word（`.docx`）既定出力**：「作品名（またはタイトル案）と参考画像（現地写真・地図画像。未添付時は無彩色グレーの仮枠）」だけを渡せば、底本確認・画像読み取り・文献調査・執筆・推敲・検査から編集可能な `.docx` 出力まで一貫して仕上げます。本人情報が未指定のときは1頁目（または表紙）に `○年○○○○コース△番　氏名` の記入欄を配置し、作成者メタデータもAI名を含まない空欄にするため、後から Word 上でそのまま学年・コース・番号・氏名を入力できます。
- **青空文庫を第一優先とする底本・初出確認と5段階の論証設計**：まず青空文庫の「図書カード」と作品本文を調べに行き、正確な引用原文・底本・初出を確定させたうえで、現地踏査（写真）・旧版地形図や現代地図の照合・書籍1冊以上の調査を一本の線でつなぐ5段階の論証を設計します。
- **「少しハイレベルな学生の考察」水準**：学者レベルの難解な批評理論用語を避け、本文の言葉・自分の足や画像で確かめた距離や地形・書籍から得た当時の暮らしを結びつけた自然な考察に整えます。
- **[imozuru](https://github.com/MaryCache/imozuru) の探索原則を統合**：論点の先行設定、芋づる式6方向の文献追跡、一次出典への遡及、反証確認、原文との逐語照合を行います（[imozuru-research.md](skills/sakai-skill/references/imozuru-research.md)）。
- **主流の日本語推敲スキル・校正ルール群の統合**：[yomiyasu](https://github.com/nanaism/yomiyasu) を中核に、[natural-japanese](https://github.com/coji/natural-japanese)・[tsuzuri](https://github.com/MaryCache/tsuzuri)・[humanizer-ja](https://github.com/makotofalcon/humanizer-ja)（および [gonta223/humanizer-ja](https://github.com/gonta223/humanizer-ja)）・[textlint-rule-preset-ja-technical-writing](https://github.com/textlint-ja/textlint-rule-preset-ja-technical-writing) / [textlint-rule-preset-ai-writing](https://github.com/textlint-ja/textlint-rule-preset-ai-writing) の要点を統合し、意味保持の6点確認、定着した漢語としなやかな和語の使い分け、一文ごとの文機能と連接の整理を行いつつ、小説の読解や感想に合う文芸的な熟語は平板化せず保持します（[prose-refinement.md](skills/sakai-skill/references/prose-refinement.md)）。
- **[yomiyasu](https://github.com/nanaism/yomiyasu) の3段階検査アーキテクチャを統合**：単独ファイルの `lint` に加え、推敲前後の差分・意味変化リスク（直接引用の改変、注番号のずれ、数値・年号・距離の変化、否定反転、未確定表示の消失）・慎重表現の減少・文体の硬化・読点増加・調査資料照合を行う `run`、提出直前の SHA-256 ハッシュ照合 `verify` を実行できます（[inspection-guide.md](skills/sakai-skill/references/inspection-guide.md)）。
- **[homework-glowup](https://github.com/4ltena/homework-glowup) の仕上げ基準を統合・調整**：白背景（`#FFFFFF`）・黒文字（`#000000`）・無彩色グレーを基調に、落ち着いた有彩色を数色程度（既定目安3色、指定時は追加可）まで許容し、指示のないネオン系カラーを避けます（現地写真や古地図など元画像の色彩は保持）。ファイル名照合、不要なAI利用申告の不記載、AI名を除いた作成者メタデータ、文書内更新日時と `mtime` の一致（新規作成時のみ約30分前＋微小ずれの作成日時設定。実測の作業履歴ではなくメタデータ上の取り決め）、作業用チェックシート（[verification-checklist.md](skills/sakai-skill/templates/verification-checklist.md)）への記録を行います。

このスキルは提出物をローカルで準備・点検します。提出や公開には別途利用者の承認が必要です。

## 使い方

Agent Skillsに対応するクライアントへ、[skills/sakai-skill](skills/sakai-skill) ディレクトリを配置します（例：`~/.agents/skills/sakai-skill` または `<workspace>/.agents/skills/sakai-skill`）。課題の設計・執筆・組版・点検時に `$sakai-skill` を指定します。

同梱の検査スクリプトと Word 組版スクリプトは、どちらも **Python 3.10以上の標準ライブラリのみ**で動作します。

```bash
# 1. 推敲前後の比較・意味変化リスク・硬化・慎重表現・資料照合と、ハッシュ照合
python3 skills/sakai-skill/scripts/check_draft.py run --source path/to/before.md --final path/to/final.md --material path/to/notes.md
python3 skills/sakai-skill/scripts/check_draft.py verify --final path/to/final.md

# 2. 参考画像（PNG/JPEG、未添付時は灰色仮枠）を埋め込み、氏名あと入力用の Word (.docx) を生成
python3 skills/sakai-skill/scripts/build_docx.py path/to/final.md -o path/to/report.docx
python3 skills/sakai-skill/scripts/build_docx.py path/to/guidebook.md -o path/to/guidebook.docx --format guidebook

# 3. 生成された .docx の配色・メタデータ・タイムスタンプ点検
python3 skills/sakai-skill/scripts/check_draft.py lint path/to/report.docx
```

非公開の命名ルールと記入済みの作業用チェックシート、検査記録フォルダ（`.sakai-check/`）は、[SKILL.md](skills/sakai-skill/SKILL.md) の説明に従い、このリポジトリ・スキルの配置先・提出パッケージの外に保存します。

## ライセンス

このリポジトリのライセンスは未選択です。

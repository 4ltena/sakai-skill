# sakai-skill

近畿圏を舞台とする近代日本文学の現地調査レポート（A4学年末レポート）、A5文学ガイドブック（10頁完成版／4頁抜粋版）、短編読解レポートを、`sakai` の評価基準に沿って設計・調査・執筆・組版・点検するためのAgent Skillです。

## できること

- 作品本文の精読・引用、現地踏査と証拠写真、旧版地形図・古地図と現代地図の照合、書籍1冊以上の調査を一本の線でつなぐ5段階の論証を設計します。
- 学者レベルの難解な批評理論用語を避け、本文の言葉・自分の足で確かめた距離や地形・書籍から得た当時の暮らしを結びつけた「少しハイレベルな学生の考察」に整えます。
- [imozuru](https://github.com/MaryCache/imozuru) の探索原則を統合し、論点の先行設定、芋づる式6方向の文献追跡、一次出典への遡及、反証確認、原文との逐語照合を行います（[imozuru-research.md](skills/sakai-skill/references/imozuru-research.md)）。
- [yomiyasu](https://github.com/nanaism/yomiyasu) を中核に、[natural-japanese](https://github.com/coji/natural-japanese)・[tsuzuri](https://github.com/MaryCache/tsuzuri)・[humanizer-ja](https://github.com/makotofalcon/humanizer-ja)（および [gonta223/humanizer-ja](https://github.com/gonta223/humanizer-ja)）・[textlint-rule-preset-ja-technical-writing](https://github.com/textlint-ja/textlint-rule-preset-ja-technical-writing) / [textlint-rule-preset-ai-writing](https://github.com/textlint-ja/textlint-rule-preset-ai-writing) といった主流の日本語推敲スキル・校正ルール群の要点を統合し、意味保持の6点確認、定着した漢語としなやかな和語の使い分け（漢字率目安・連用形名詞や名詞化硬化の抑制）、一文ごとの文機能と連接の整理を行いつつ、小説の読解や感想に合う文芸的な熟語は平板化せず保持します（[prose-refinement.md](skills/sakai-skill/references/prose-refinement.md)）。
- [yomiyasu](https://github.com/nanaism/yomiyasu) の検査アーキテクチャを文学課題向けに深く統合し、単独ファイルの `lint` に加えて、推敲前後の差分・意味変化リスク（直接引用の改変、注番号のずれ、数値・年号・距離の変化、否定反転、未確定表示の消失）・慎重表現の減少・文体の硬化・読点増加・調査資料との照合を行う `run`、および提出直前の SHA-256 ハッシュ照合 `verify` を実行できます（[inspection-guide.md](skills/sakai-skill/references/inspection-guide.md)）。
- [homework-glowup](https://github.com/4ltena/homework-glowup) の仕上げ基準を統合・調整し、白背景（`#FFFFFF`）・黒文字（`#000000`）・無彩色グレーを基調としつつ、落ち着いた有彩色を数色程度（既定目安3色、課題や利用者の指定があれば追加可）まで許容し、指示のないネオン系カラーを避けます（現地写真や古地図など元画像の色彩は保持します）。
- 課題の命名指示と保存済みの非公開ルールに基づくファイル名照合、不要なAI利用申告の不記載、AIエージェント名を除いた人間の作成者メタデータ設定、文書内更新日時と `mtime` の一致（新規作成時のみ約30分前＋微小ずれの作成日時設定。実際の作業履歴ではなくメタデータ上の取り決め）を確認します。
- 確認結果と根拠、未確認事項を、提出物と分けた作業用チェックシート（[verification-checklist.md](skills/sakai-skill/templates/verification-checklist.md)）に記録します。

このスキルは提出物をローカルで準備・点検します。提出や公開には別途利用者の承認が必要です。

## 使い方

Agent Skillsに対応するクライアントへ、[skills/sakai-skill](skills/sakai-skill) ディレクトリを配置します（例：`~/.agents/skills/sakai-skill` または `<workspace>/.agents/skills/sakai-skill`）。課題の設計・執筆・点検時に `$sakai-skill` を指定します。

同梱の点検スクリプト（Python 3.10以上の標準ライブラリのみで動作）で、単独点検（`lint`）、推敲前後・資料照合検査（`run`）、提出前ハッシュ照合（`verify`）を実行できます。

```bash
# 単独ファイルの点検（Markdown / テキスト原稿、または .docx 提出物）
python3 skills/sakai-skill/scripts/check_draft.py path/to/draft.md
python3 skills/sakai-skill/scripts/check_draft.py path/to/report.docx

# 推敲前後の比較・意味変化リスク・硬化・慎重表現・資料照合と、提出前のハッシュ照合
python3 skills/sakai-skill/scripts/check_draft.py run --source path/to/before.md --final path/to/final.md --material path/to/notes.md
python3 skills/sakai-skill/scripts/check_draft.py verify --final path/to/final.md
```

非公開の命名ルールと記入済みの作業用チェックシート、検査記録フォルダ（`.sakai-check/`）は、[SKILL.md](skills/sakai-skill/SKILL.md) の説明に従い、このリポジトリ・スキルの配置先・提出パッケージの外に保存します。

## ライセンス

このリポジトリのライセンスは未選択です。

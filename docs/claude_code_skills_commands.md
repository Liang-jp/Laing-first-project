# Claude Code スキル／スラッシュコマンド一覧

作成日: 2026-07-30
用途: このプロジェクトで利用できる Claude Code のスキル（`/コマンド名` で呼び出せるもの）を一覧化し、後から見直せるように保存したもの。

> 補足: 一覧はセッション開始時に Claude Code から提示されたもので、プロジェクトやプラグイン構成によって内容が変わる場合があります。最新の一覧を知りたい場合は Claude に「使えるスキルを教えて」と聞いてください。

## 組み込みスラッシュコマンド（代表例）

| コマンド | 説明 |
|---|---|
| `/help` | Claude Code の使い方に関するヘルプを表示する |
| `/clear` | 会話履歴をクリアする |
| `/fast` | Fast モード（Opus を高速出力で使用）の切り替え。Opus 5/4.8/4.7 で利用可能 |
| `/config` | テーマやモデルなど簡単な設定を変更する |
| `/code-review` | 作業中の diff（変更内容）をレビューする |

## プロジェクトで利用可能なスキル一覧

| スキル名 | 呼び出し方 | 説明・用途 |
|---|---|---|
| session-start-hook | `/session-start-hook` | Claude Code on the web 用のセットアップ／SessionStart フックを作成・開発する。リポジトリでテストやリンターを実行できるようにしたいときに使用 |
| dataviz | `/dataviz` | チャート・グラフ・ダッシュボードなど、あらゆるデータ可視化を作成する前に読み込む。配色・レイアウト・アクセシビリティなど一貫したデザインルールを提供 |
| artifact-design | `/artifact-design` | Artifacts（成果物ページ）作成時のデザイン方針・基礎知識 |
| artifact-capabilities | `/artifact-capabilities` | 公開した Artifact にライブデータ連携や状態共有などのランタイム機能を付与する際のガイド |
| update-config | `/update-config` | Claude Code の設定（settings.json）を変更する。権限追加、環境変数設定、フック設定など |
| keybindings-help | `/keybindings-help` | キーボードショートカットのカスタマイズ・リバインド |
| simplify | `/simplify` | 変更したコードの再利用性・簡潔さ・効率を見直し、修正を適用する（バグ探しはしない） |
| fewer-permission-prompts | `/fewer-permission-prompts` | 過去の操作履歴から許可プロンプトの頻度を減らすための allowlist を設定ファイルに追加 |
| loop | `/loop` | プロンプトやスラッシュコマンドを一定間隔で繰り返し実行する（例: 5分ごとにデプロイ確認） |
| claude-api | `/claude-api` | Claude API / Anthropic SDK に関するリファレンス（モデルID、料金、ストリーミング、Tool use など） |
| run | `/run` | プロジェクトのアプリを起動・操作して変更を実際に確認する |
| morning | `/morning` | 朝のブリーフィングを HTML で表示、または定期実行として設定する |
| skill-creator | `/skill-creator` | 新しいスキルの作成、既存スキルの改善・評価 |
| xlsx | `/xlsx` | Excel（.xlsx など）ファイルの作成・編集・分析 |
| pptx | `/pptx` | PowerPoint（.pptx/.potx）ファイルの作成・編集 |
| pdf | `/pdf` | PDF ファイルの作成・編集・抽出・結合など |
| docx | `/docx` | Word（.docx/.dotx）ファイルの作成・編集 |
| init | `/init` | プロジェクトの構成を解析し、新しい CLAUDE.md を初期化する |
| review | `/review` | GitHub の Pull Request をレビューする（作業中の diff は `/code-review` を使用） |
| security-review | `/security-review` | 現在のブランチにある変更のセキュリティレビューを実施する |

## 主なエージェント（Agent ツールから呼び出す種類）

| エージェント名 | 用途 |
|---|---|
| claude | 他の専門エージェントに当てはまらない汎用タスク |
| claude-code-guide | Claude Code / Claude Agent SDK / Claude API / Claude Tag に関する質問への回答 |
| Explore | コードベースの高速な読み取り専用検索（ファイル特定、シンボル検索など） |
| general-purpose | 複雑な調査・コード検索・複数ステップのタスク |
| Plan | 実装計画の設計（アーキテクチャ設計、トレードオフの検討） |
| statusline-setup | ステータスラインの設定 |

## メンテナンスメモ

- このファイルはセッション開始時に提示されたスキル一覧を基に作成しています。プラグインの追加・削除やプロジェクト設定の変更により内容が変わることがあります。
- 更新したい場合は Claude Code に「使えるスキル一覧を最新化して」と依頼してください。

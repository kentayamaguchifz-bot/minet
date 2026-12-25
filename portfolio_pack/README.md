# MiNet Vanilla (Portfolio Base Edition)

マルチ拠点ネットワーク機器・VLAN・トポロジ可視化および疎通確認（Ping履歴管理）を行うデスクトップツールです。
社内情報・拠点名・実IP・認証情報・旧変更履歴を除去したバニラベース（`vanilla_base/MiNet_vanilla.py`）を正本とし、外部設定（`configs/`, `settings/`）とインポートデータで動作します。

## ディレクトリ構成

- `README.md`: 概要・構成・検証手順・公開ポリシー
- `DESIGN_OVERVIEW.md`: 設計・解説資料（PDF化用ドラフト）
- `.gitignore`: `backups/` や一時ファイル・実機データの除外ルール
- `samples/sample_medium_topology.csv`: 中規模想定サンプル（RFC 5737 架空IP・汎用拠点名）
- `samples/sample_medium_topology.xlsx`: 同上（Excel版）

## 検証手順

1. `samples/sample_medium_topology.csv`（または `.xlsx`）を用意する
2. `vanilla_base/MiNet_vanilla.py` を起動し、機器一覧からインポートする
3. `backups/` の自動バックアップ生成と `configs/site_palette.json` の反映を確認する
4. Pingツールを実行し、`configs/ping_history.json` に履歴が残ることを確認する

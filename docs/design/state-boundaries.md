# 状態と外部境界

[DESIGN.md](../../DESIGN.md) から分割した、EXLSXSが持つ永続状態と外部系の正本の一覧。


| 状態・外部系 | 正本または境界 |
| --- | --- |
| 製品version | `Directory.Build.props`の`Version` |
| リボンの表示モード・倍率（0は「変更しない」）・目盛線（1は表示、2は非表示、0は「変更しない」）・フォント名・マスのサイズ・表示形式 | `HKCU\Software\EXLSXS` |
| VSTO登録 | HKCUのExcel add-in key（通常viewと`WOW6432Node`） |
| 起動時更新確認 / 登録再試行 | HKCUのRun key / RunOnce key |
| 更新設定 | 配布物の`appsettings.json`を基底に`EXLSXS_UPDATE_*`環境変数を優先 |
| 更新成果物 | R2 bucket `exlsxs-updates`とVelopack release manifest |
| 公開入口 | `exlsxs.kagayoi.com`だけ（旧`nephilim.jp`は2026-12-06に削除済み） |

# EXLSXS システム設計

EXLSXSの構造・責務・設計判断の正本。コマンドと運用制約は[AGENTS.md](AGENTS.md)。

## 目的

Excelブックの全シートへ表示モード・倍率・フォント・セル寸法・表示形式・選択位置を一括適用するWindows用VSTOアドイン。本体と導入・更新を担うホストを分離し、Velopackで配布する。

## 主要コンポーネント

| コンポーネント | 責務と境界 |
| --- | --- |
| `EXLSXS/`（.NET Framework 4.8.1 / VSTO） | リボンUI、設定保持、Excel COMでの全シート整形、Excelの修復モードでブックを開く「開いて修復」 |
| `EXLSXS.Host/`（.NET 11） | Velopack callback、前提条件確認、VSTO登録、自動更新、更新の署名検証 |
| `build/pack-velopack.ps1` | VSTO publish、ホストpublish、フラットstaging、署名、`vpk pack` |
| `scripts/release-local.ps1` | リリース前検査、署名付きpack、署名検証、R2 upload、cache purge、旧世代整理 |
| `../Web/lp/exlsxs/` | 製品ページ。gatewayがHTMLを`LP_CONTENT`から、他をR2から返す |
| `EXLSXS.Host.Tests/` | ホストの更新元判定・設定・署名検証規則の検証 |

## データフローの詳細

- 全シート整形: [docs/design/excel-formatting.md](docs/design/excel-formatting.md)
- 導入時の登録: [docs/design/install-registration.md](docs/design/install-registration.md)
- 自動更新と信頼検証: [docs/design/silent-update.md](docs/design/silent-update.md)
- pack・配信・製品ページ: [docs/design/packaging-release.md](docs/design/packaging-release.md)

## 状態と外部境界

状態はユーザー単位でHKCU（リボン設定、VSTO登録、Run/RunOnce）に置き、更新成果物はR2 `exlsxs-updates`、公開入口は`exlsxs.kagayoi.com`だけとする。一覧は[docs/design/state-boundaries.md](docs/design/state-boundaries.md)。

## 重要な不変条件

- VSTO stagingはフラット構成とし、publish時は`MapFileExtensions=false`を明示する。
- VSTOのExcel host宣言とdesigner生成物、`.slnx`のType属性なし構成を維持する。
- first runと`--register`だけが前提条件の自動導入と`LoadBehavior`強制を行い、update・通常起動は`LoadBehavior`を保持する。
- Excelが付けた使用不可記録は、first run・`--register`・updateで外す。通常起動では残す。
- 更新パッケージはzip構造の一致検査と全PEの署名検証を通過するまで適用しない。
- 固定名ファイルの更新後は配信ホストのCloudflare cacheをpurgeする。

## 採用済みの設計判断

**VSTO本体とVelopackホストの分離**: Excel統合は.NET Framework/VSTOへ残し、installer・更新・署名検証は.NET 11ホストへ集約する。実行環境は二重になるが、VSTO互換性と現行の配布機能を両立できる。その他の判断は上記の各詳細文書に記す。

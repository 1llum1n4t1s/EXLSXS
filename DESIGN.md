# EXLSXS システム設計

この文書は、現在のコードと配布設定から確認できるEXLSXSの構造、責務、境界、データフロー、設計判断を記録する。開発・検証コマンドと運用上の制約は[AGENTS.md](AGENTS.md)を正本とする。

## 目的

EXLSXSは、Excelブック内の全ワークシートへ表示モード、表示倍率、フォント、セル寸法、表示形式、選択位置を一括適用するWindows用VSTOアドインである。アドイン本体とインストール・登録・自動更新を担うホストを分離し、Velopackパッケージとして配布する。

## 主要コンポーネント

| コンポーネント | 実行環境 | 責務と境界 |
| --- | --- | --- |
| `EXLSXS/` | .NET Framework 4.8.1 / Excel VSTO | リボンUI、設定値の保持、Excel COMを介した全シート整形を担う。配布・更新処理は持たない |
| `EXLSXS.Host/` | .NET 11 Windows | Velopackのinstall/update/uninstall callback、前提条件確認、VSTO登録、Windows起動時登録、自動更新、更新パッケージの署名検証を担う。Excelのシート操作は行わない |
| `build/pack-velopack.ps1` | PowerShell | VSTO publish、ホストpublish、フラットなstaging構築、署名、`vpk pack`を一つのパッケージング処理へまとめる |
| `scripts/release-local.ps1` | PowerShell | リリース前検査、署名付きpack、署名検証、R2 upload、Cloudflare cache purge、旧世代ファイルの整理を直列実行する |
| `../vps-web/lp/exlsxs/` | Cloudflare Worker + `LP_CONTENT` service binding | `/`と`/index.html`のHTMLおよび`/common.css`をbinding先から取得する。gatewayはそれ以外の要求を`fetch(request)`で既存のR2配信へ委譲する |
| `EXLSXS.Host.Tests/` | .NET 11 / `xunit.v3` / Microsoft.NET.Test.Sdk | 更新元判定、更新設定、署名検証用の正規化規則など、ホストの外部境界に近い規則を検証する |

## データフロー

### Excelブックの一括整形

1. `MyRibbon`が表示モードと倍率をユーザー単位のレジストリから復元し、リボンの選択肢を構築する。
2. 実行ボタンが`ThisAddIn.DoFinish`を呼び、現在のリボン設定を処理用の値へ確定する。
3. アクティブブックのワークシートを走査し、保護されていないシートへフォント、行高・列幅、表示形式を適用する。
4. 表示中のシートだけをアクティブ化し、表示モード、倍率、A1選択、スクロール位置を更新する。非表示シートはアクティブ化しない。
5. 整形中はExcelの`EnableEvents`と`ScreenUpdating`を無効化し、計算モードを手動へ切り替える。終了時は取得・変更できた処理前の値だけを復元し、計算モードはイベントを無効にしたまま戻し、最後の選択・スクロール後にイベントを復元する。
6. 最後に一番左の表示シートをアクティブ化する。処理できなかったシートは他のシートを止めずに収集し、対象名をまとめて利用者へ通知する。

### インストールと登録

1. Velopackのafter-install fast callbackは前提installerを待たず、HKCUのWindows RunOnce keyへ`EXLSXS.Host.exe --register`を登録して一度だけ再試行を予約する。
2. first runまたは明示的な`--register`は、.NET Framework 4.8.1とVSTO Runtimeを確認し、不足時だけ同梱bootstrapperを信頼検証して実行する。VSTO登録まで成功するとRunOnceの再試行を削除し、失敗時は次回ログオンの回復経路として残す。
3. `VstoRegistration`が32-bit/64-bit Excel用のHKCU add-in keyへ`Manifest`、`FriendlyName`、`Description`、`LoadBehavior`を書き込む。manifestはローカル配置の`.vsto|vstolocal`を参照する。
4. installまたは明示的な`--register`では`LoadBehavior=3`を強制する。通常起動やupdate callbackでは既存の無効化状態を上書きしない。
5. `StartupRegistration`がHKCUのWindows Run keyへ`EXLSXS.Host.exe --update-check`を登録する。uninstall callbackは通常の起動時登録、登録再試行、VSTO登録を解除する。

### サイレント自動更新

1. Windows起動時にホストが`--update-check`で実行され、VSTO登録を保守してから更新確認を始める。登録保守に失敗してもログを残して更新確認は続行する。この経路では前提条件installerを起動せず、予期しないUAC表示を避ける。
2. `UpdateSettings`が`appsettings.json`を読み、その後`EXLSXS_UPDATE_*`環境変数で上書きする。更新元が未設定、またはVelopack install外なら確認を終了する。
3. `UpdateChecker`が設定に応じて通常URLまたはGitHub sourceを選び、timeout付きで更新確認とdownloadを行う。
4. download後、`UpdatePackageTrustVerifier`が必須4ファイル(`EXLSXS.Host.exe`、`EXLSXS.Host.dll`、`EXLSXS.dll`、updaterの`Squirrel.exe`)の署名、証明書chain、期待thumbprintとsubjectを検証する。それ以外の全PEエントリもEXLSXS発行者またはMicrosoftの署名を要求し、同梱`appsettings.json`の配信元・信頼設定も照合する。検査側(.NETの`ZipArchive`)と展開側(VelopackのUpdate.exe、Rustの`zip`クレート)が同じ名前・同じアーカイブを読むことも前提にする。そのため、次のいずれかに当たるパッケージは拒否する。Win32の正規化で別名になるエントリ名(末尾のドット・空白、`:`など)、ルート付きパスや空のパス要素、`__symlink`終わり、Info-ZIP Unicode Path拡張フィールド(0x7075)、中央ディレクトリとローカルヘッダーの名前の不一致、末尾ちょうど22バイト以外のEOCD(コメント付き)、Zip64・分割アーカイブ、展開側の戻り先になりうる別のEOCD。署名者証明書は`WinVerifyTrust`が成功した同じprovider stateから取得し、信頼判定と発行元照合を分離しない。download中はupdaterへの書き込みを拒否するハンドルを保持し、検証済みのupdaterだけを配置する。
5. 信頼検証に成功したパッケージだけを`ApplyUpdatesAndExit`へ渡す。未信頼または検証設定なしのパッケージは適用しない。

### パッケージ作成と公開

1. `Directory.Build.props`の`Version`からVSTO、ホスト、Velopack成果物のversionを導出する。
2. VSTOをRebuildし、配布用DLLをAuthenticode署名してから、DLLを再ビルドせずにClickOnceマニフェストを再生成してpublishする。`PublishOnly`単独では署名前のDLLのハッシュが残るため、参照解決と`VisualStudioForApplicationsBuild`を先に実行する。
3. publish内側の`EXLSXS.dll.manifest`（application manifest）、アセンブリ、依存DLLと、同じビルド出力の`EXLSXS.vsto`（deployment manifest）をフラットに配置する。梱包前に両manifestとDLLの版数、deploymentからapplicationへのidentityとハッシュ、applicationからDLLへのサイズとハッシュを照合し、不一致なら中断する。ホスト成果物とともにstagingへ配置し、`vpk`がinstaller、portable package、release manifestを生成する。VelopackライブラリとCLIは同じ検証済み安定版を使う。
4. release scriptは通常packを実行するが、`-SkipBuild`では現在のversionのfull nupkgを`-ExpectedPackageSha256`と照合し、ビルドと再署名を省略する。これにより実機検証したパッケージと配信するパッケージの同一性を保つ。いずれの経路でも成果物の署名を再検証してR2へuploadし、新旧両配信ホストでURLが固定された成果物のCloudflare cacheをpurgeする。その後、ローカルmanifestの参照と世代保持方針に従って旧世代を整理する。
5. 公開ページのgatewayはHTMLと共通CSSを`LP_CONTENT`へ、manifest、package、installerの要求を既存のR2配信へ振り分ける。

## 状態と外部境界

| 状態・外部系 | 正本または境界 |
| --- | --- |
| 製品version | `Directory.Build.props`の`Version` |
| リボンの表示モード・倍率 | `HKCU\Software\EXLSXS` |
| VSTO登録 | HKCUのExcel add-in key（通常viewと`WOW6432Node`） |
| 起動時更新確認 | HKCUのWindows Run key |
| インストール後の登録再試行 | HKCUのWindows RunOnce key。次回ログオンで一度だけ実行し、それ以前に登録成功またはuninstallした場合は明示削除 |
| 更新設定 | 配布物の`appsettings.json`を基底に、`EXLSXS_UPDATE_*`環境変数を優先 |
| 更新成果物 | R2 bucket `exlsxs-updates`とVelopack release manifest |
| 公開入口 | `exlsxs.kagayoi.com`。旧`exlsxs.nephilim.jp`は2026-12-06にCloudflareから削除済み |

## 重要な不変条件

- VSTO stagingはフラット構成とし、publish時は`MapFileExtensions=false`を明示する。`.vsto`とロード対象DLLの物理位置を分離しない。
- VSTOのExcel host宣言とdesigner生成物、および`.slnx`のType属性なし構成を維持する。
- COM eventは埋め込みinterop metadataと互換な`+=`で購読する。
- 全シート整形で一時変更したExcelのイベント、画面更新、計算モードは、COM操作の成否を問わず変更前の値へbest-effortで戻す。
- first runと明示的な`--register`で前提条件の自動導入と`LoadBehavior`強制を許可し、update・通常起動ではユーザーまたはOfficeが無効化した状態を保持する。
- after-install fast callbackでは前提installerを待たず、RunOnceに次回ログオンで一度だけ実行する登録再試行を予約する。first runで先に登録できた場合またはuninstall時は予約を削除する。
- 更新パッケージはpublisher trust設定と、zip構造の一致検査、必須4ファイルを含む全PEの署名検証を通過するまで適用しない。発行元照合には`WinVerifyTrust`の検証済みprovider stateから得た署名者だけを使う。
- リリースの固定名ファイルを更新した後は配信ホストの対象URLをCloudflare cacheからpurgeし、ローカルmanifestの参照と世代保持方針に従って旧世代を整理する。
- 旧ドメイン`nephilim.jp`は2026-12-06にCloudflareから削除済みで、更新配信経路は`kagayoi.com`だけとする。

## 採用済みの設計判断

- **VSTO本体とVelopackホストの分離**: Excel統合は.NET Framework/VSTOへ残し、installer・更新・署名検証は.NET 11ホストへ集約する。実行環境は二重になるが、VSTO互換性と現行の配布機能を両立できる。
- **ユーザー単位の登録**: 設定、VSTO登録、起動時更新をHKCUへ置く。アドインの登録には管理者権限を不要にする代わりに、Windows userごとに登録状態を持つ。前提ランタイムが不足する場合の導入ではUAC昇格が発生し得る。
- **シート単位のbest-effort処理**: COM例外や保護・非表示状態でブック全体を中断せず、適用可能なシートを処理する。部分適用になり得るため、保護シートでは書式変更を明示的に避ける。
- **登録処理とVelopack fast callbackの分離**: after-install callbackはRunOnceの回復経路だけを短時間で登録し、前提条件導入とVSTO登録はfirst runまたは`--register`へ委ねる。インストール完了を長時間ブロックせず、first runが起動しない場合や再起動が必要な場合にも登録を再試行できる。
- **署名検証と署名者特定の一体化**: Authenticodeの信頼判定と発行元証明書の取得に同じ`WinVerifyTrust` stateを使う。Windowsの信頼chainへ委譲しつつ、検証対象と無関係な埋め込み証明書を発行元として採用しない。
- **Worker routeとR2 custom domainの重ね合わせ**: 同じhostで案内ページと更新配信を提供し、非root pathはR2へ透過委譲する。構成は簡潔になる一方、Workerは更新ファイルのRange、cache、Content-Typeを変更しないことが前提となる。
- **versionと配布toolの固定**: 製品versionを一箇所へ集約し、R2配布は同梱PowerShell/.NET helperを使用し、Velopack CLIは検証済みversionへ固定する。自動追随より再現可能な署名・配布を優先する。

## 製品ページの配信先

製品ページのHTMLは `../vps-web/lp/exlsxs/`（編集元は `../vps-web/tools/lp/templates/`）に置く。`../vps-web/deploy/lp-gateways/exlsxs/` のgatewayは `LP_CONTENT` service bindingからHTMLと共通CSSを取得し、更新ファイルは既存のR2配信へ委譲する。配信コマンドは [AGENTS.md](AGENTS.md#主要コマンド) を参照する。

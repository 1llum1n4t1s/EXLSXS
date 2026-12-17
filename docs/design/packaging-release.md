# パッケージ作成と公開

[DESIGN.md](../../DESIGN.md) から分割した、`build/pack-velopack.ps1` と `scripts/release-local.ps1` のデータフロー。

1. `Directory.Build.props`の`Version`からVSTO、ホスト、Velopack成果物のversionを導出する。
2. VSTOをRebuildし、配布用DLLをAuthenticode署名してから、DLLを再ビルドせずにClickOnceマニフェストを再生成してpublishする。`PublishOnly`単独では署名前のDLLのハッシュが残るため、参照解決と`VisualStudioForApplicationsBuild`を先に実行する。
3. publish内側の`EXLSXS.dll.manifest`（application manifest）、アセンブリ、依存DLLと、同じビルド出力の`EXLSXS.vsto`（deployment manifest）をフラットに配置する（`.vsto`とロード対象DLLの物理位置を分離しない）。梱包前に両manifestとDLLの版数、deploymentからapplicationへのidentityとハッシュ、applicationからDLLへのサイズとハッシュを照合し、不一致なら中断する。ホスト成果物とともにstagingへ配置し、`vpk`がinstaller、portable package、release manifestを生成する。
4. release scriptは通常packを実行するが、`-SkipBuild`では現在のversionのfull nupkgを`-ExpectedPackageSha256`と照合し、ビルドと再署名を省略する。これにより実機検証したパッケージと配信するパッケージの同一性を保つ。いずれの経路でも成果物の署名を再検証してR2（`exlsxs-updates`）へuploadし、配信ホスト`exlsxs.kagayoi.com`でURLが固定された成果物のCloudflare cacheをpurgeする。その後、ローカルmanifestの参照と世代保持方針に従って旧世代を整理する。

## 製品ページの配信

HTMLは `../Web/lp/exlsxs/`（編集元は `../Web/tools/lp/templates/`）に置く。`../Web/deploy/lp-gateways/exlsxs/` のgatewayは `/`・`/index.html`・`/robots.txt`・`/sitemap.xml` を `LP_CONTENT` service bindingから取得し、それ以外（manifest、package、installer）は`fetch(request)`で既存のR2配信へ委譲する。

## 設計判断

- **Worker routeとR2 custom domainの重ね合わせ**: 同じhostで案内ページと更新配信を提供し、非root pathはR2へ透過委譲する。構成は簡潔になる一方、Workerは更新ファイルのRange、cache、Content-Typeを変更しないことが前提となる。
- **versionの集約と配布toolの版同期**: 製品versionを一箇所へ集約し、R2配布は同梱PowerShell/.NET helperを使い、vpk CLIはNuGetの最新安定版を解決して使い、Velopackライブラリが同じ最新安定版でなければpackを停止する。常に最新版で配布できる代わりに、vpkの新版が出るとライブラリを更新するまでpackできない。

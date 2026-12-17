# Velopack ライブラリと vpk CLI の版の同期

[AGENTS.md](../../AGENTS.md) から分割。

- **Velopack ライブラリと vpk CLI は同じ安定版に揃える**: ライブラリ版は `EXLSXS.Host/EXLSXS.Host.csproj` が正本。CLI（vpk）は `build/pack-velopack.ps1` が NuGet から最新安定版（プレリリース除く）を解決し、`dotnet tool install --global vpk --version <その版>` で入れる（版が違えば uninstall してから）。ライブラリの版が解決した最新安定版と一致しなければ、pack 冒頭の検査（`Assert-VelopackVersionsMatch`）が停止する。その場合は Velopack ライブラリを最新安定版に更新し、pack 動作を確認してから再実行する。更新時は、Update.exe の展開処理（`lib-rust/src/bundle.rs` と zip クレートの、エントリ名や EOCD の扱い）が `EXLSXS.Host/ZipEntryNameConsistency.cs` と `HasAmbiguousWindowsEntryName` の前提から変わっていないかを確認する。あわせて、新しい pack 出力がこの検査で拒否されないことも確かめる（コメント付き EOCD・Zip64・拡張フィールドが出るようになると、全クライアントで更新が止まる）

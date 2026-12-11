# Velopack ライブラリと vpk CLI の版の同期

[AGENTS.md](../../AGENTS.md) から分割。

- **Velopack ライブラリと vpk CLI は同じ安定版に揃える**: ライブラリ版は `EXLSXS.Host/EXLSXS.Host.csproj`、CLI 版は `build/pack-velopack.ps1` の `$vpkVersion` が正本。片方だけ更新せず、同じ batch で更新して pack 動作を確認する。pack 冒頭と CI の版一致検査が、片方だけの更新を止める。更新時は、Update.exe の展開処理（`lib-rust/src/bundle.rs` と zip クレートの、エントリ名や EOCD の扱い）が `EXLSXS.Host/ZipEntryNameConsistency.cs` と `HasAmbiguousWindowsEntryName` の前提から変わっていないかを確認する。あわせて、新しい pack 出力がこの検査で拒否されないことも確かめる（コメント付き EOCD・Zip64・拡張フィールドが出るようになると、全クライアントで更新が止まる）

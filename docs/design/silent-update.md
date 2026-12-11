# サイレント自動更新と更新パッケージの信頼検証

[DESIGN.md](../../DESIGN.md) から分割した、ホストの自動更新のデータフローと検証規則。

1. Windows起動時にホストが`--update-check`で実行され、VSTO登録を保守してから更新確認を始める。登録保守に失敗してもログを残して続行する。この経路では前提条件installerを起動せず、予期しないUAC表示を避ける。
2. `UpdateSettings`が`appsettings.json`を読み、`EXLSXS_UPDATE_*`環境変数で上書きする。更新元が未設定、またはVelopack install外なら確認を終了する。
3. `UpdateChecker`が設定に応じて通常URLまたはGitHub sourceを選び、timeout付きで更新確認とdownloadを行う。
4. download後、`UpdatePackageTrustVerifier`が必須4ファイル(`EXLSXS.Host.exe`、`EXLSXS.Host.dll`、`EXLSXS.dll`、updaterの`Squirrel.exe`)の署名、証明書chain、期待thumbprintとsubjectを検証する。それ以外の全PEエントリもEXLSXS発行者またはMicrosoftの署名を要求し、同梱`appsettings.json`の配信元（許可ホストは`exlsxs.kagayoi.com`だけ）・信頼設定も照合する。download中はupdaterへの書き込みを拒否するハンドルを保持し、検証済みのupdaterだけを配置する。
5. 信頼検証に成功したパッケージだけを`ApplyUpdatesAndExit`へ渡す。未信頼または検証設定なしのパッケージは適用しない。

## zip構造の一致検査

検査側(.NETの`ZipArchive`)と展開側(VelopackのUpdate.exe、Rustの`zip`クレート)が同じ名前・同じアーカイブを読むことを前提にするため、次のいずれかに当たるパッケージは拒否する。

- Win32の正規化で別名になるエントリ名(末尾のドット・空白、`:`など)、ルート付きパスや空のパス要素、`__symlink`終わり
- Info-ZIP Unicode Path拡張フィールド(0x7075)、中央ディレクトリとローカルヘッダーの名前の不一致
- 末尾ちょうど22バイト以外のEOCD(コメント付き)、Zip64・分割アーカイブ、展開側の戻り先になりうる別のEOCD

## 設計判断: 署名検証と署名者特定の一体化

署名者証明書は`WinVerifyTrust`が成功した同じprovider stateから取得し、信頼判定と発行元照合を分離しない。Windowsの信頼chainへ委譲しつつ、検証対象と無関係な埋め込み証明書を発行元として採用しない。

# VSTO ビルドと実機確認の罠

[AGENTS.md](../../AGENTS.md) から分割。

- **vsto staging はフラット構成を維持する**: `.vsto` / `.dll.manifest` / `EXLSXS.dll` / 依存 DLL を同一フォルダに並べる。vstolocal 登録は .vsto と同じフォルダを AppBase にするため、ClickOnce のネスト構成 (`Application Files\<name>_<ver>\`) のまま登録すると `Assembly.Load("EXLSXS")` が FileNotFoundException でアドインが読み込めない
- **publish は `MapFileExtensions=false` をコマンドライン `/p:` で渡す**: csproj の PropertyGroup 値は VSTO publish ターゲットに上書きされる。`.deploy` 拡張子が付くと vstolocal がファイルを見つけられない
- **署名後に VSTO マニフェストを再生成する**: `build/pack-velopack.ps1` の「Rebuild → DLL の Authenticode 署名 → `/t:ResolveReferences,VisualStudioForApplicationsBuild,PublishOnly`」の順序を維持する。`PublishOnly` 単独へ省略せず、フラットな `.vsto` は同じ `$vstoBuildDir` から取得する。梱包前の版数・identity・ハッシュ・DLL サイズ検証を維持し、配布処理を変更したら署名付き pack（`-SkipUpload`）がこの検証まで通ることを確認する。理由と検証範囲は [docs/design/packaging-release.md](../design/packaging-release.md) を参照。
- **VSTO ランタイム検出は `v4` と `v4R` の両キーを見る**: Office/VS 同梱導入は `v4`、再頒布パッケージは `v4R` に登録される
- **EmbedInteropTypes=True のため COM イベントは `+=` で購読する**: 文字列ベースの `ComAwareEventInfo` はイベントメタデータが埋め込まれず NullReferenceException になる
- **リボン/コードを変えたら `%LOCALAPPDATA%\assembly\dl3` を消してから Excel を起動して動作確認する**: EXLSXS は strong-name 付きで、同じ `<Version>` から生成した `$(Version).0` のビルドは同じアセンブリ identity を持つ。VSTO/Fusion は**同一バージョンの新ビルドを「同じ物」とみなして `dl3` の旧コピーを読み続ける**ため、bin\Debug/Release を再ビルドしても Excel に反映されない。dev 反復での確認手順は「Excel 終了 → `%LOCALAPPDATA%\assembly\dl3` のキャッシュ削除 → Excel 起動」。Debug と Release は identity が同一なので Fusion がどちらのコピーを使うか不定 → 確実を期すなら両構成を再ビルドしてからキャッシュを消す。リリース時は `/vava` でバージョンが上がり identity が変わるため、この罠はエンドユーザーには出ない（dev 専用）

# リリースと配信の手順

[AGENTS.md](../../AGENTS.md) から分割。

## コマンド

```powershell
# ビルド
MSBuild EXLSXS.slnx /t:Restore,Rebuild /p:Configuration=Release /p:Platform="Any CPU"
dotnet build EXLSXS.Host/EXLSXS.Host.csproj -c Release

# ホストのテスト
dotnet test EXLSXS.Host.Tests/EXLSXS.Host.Tests.csproj -c Release

# 署名付きパック（R2 アップロード無し）
pwsh -NoProfile -File scripts/release-local.ps1 -SkipUpload

# リリース（署名 + R2 アップロード）。通常は /vava が版を上げた main へ軽量タグ v<version> を付けて push すると、そのタグの push で GitHub Actions の release.yml が自動で起動する。
# workflow_dispatch は同じタグを指定した再実行にだけ使う（ブランチ指定は guard ジョブと Environment release の tag ポリシーが拒否する。guard は軽量タグ・main の祖先・Directory.Build.props の版との一致を確かめる。GitHub Release は作らない）
gh workflow run release.yml --ref v<version>
# ローカルで同じ手順を実行する場合（Sigilune 1.1.0 以降と `sigilune setup` 済みが前提）
pwsh -NoProfile -File scripts/release-local.ps1

# 実機検証済み成果物の配信（変数には実機検証時に記録した full.nupkg の SHA-256 を設定）
pwsh -NoProfile -File scripts/release-local.ps1 -SkipBuild -ExpectedPackageSha256 $verifiedPackageSha256

# ランディングページのデプロイ（リポジトリルートから EXLSXS だけを指定）
pwsh -NoProfile -File ../vps-web/deploy/deploy-lp.ps1 -Product exlsxs
```


## 規則

- **実機検証済み成果物を配信するときは再ビルドしない**: `-SkipBuild -ExpectedPackageSha256` を使い、`artifacts/velopack-releases/EXLSXS-<Version>-full.nupkg` と実機検証時に記録した SHA-256 を照合する。配信直前に計算した値で検証記録を代用しない。この経路でも署名証明書のプリフライトと成果物の署名検証は必要。
- **Velopack 配信の固定名ファイルはアップロード後に Cloudflare キャッシュをパージする**: `EXLSXS-win-Setup.exe` / `releases.win.json` / `RELEASES` / `EXLSXS-win-Portable.zip` / `assets.win.json` は URL 不変で毎リリース中身が変わる。`scripts/release-local.ps1` は配信ホスト（`exlsxs.kagayoi.com`）の固定名 URL に対する `purge_cache` API の受理を確認する。バージョン付き nupkg は URL が一意なのでパージ不要。手動アップロード時も固定名 URL をパージする。

## ローカル/CI リリースの流れ

署名は Sigilune（Certum のクラウド鍵）で行い、SimplySign Desktop は使わない。Authenticode 署名に加え、VSTO の `EXLSXS.dll.manifest` / `EXLSXS.vsto` も `sigilune sign-manifest` で署名する（MSBuild の publish はこの実行だけの使い捨て証明書で行い、ステージング後に署名し直す）。公開依頼時は `/vava` が版を上げた main へ軽量タグ `v<version>` を付けて push すると、そのタグの push で GitHub Actions の `release.yml` が自動で起動し、まず `guard` ジョブ（軽量タグ・main の祖先・`Directory.Build.props` の版との一致）を通し、署名・配信の前に `test` ジョブ（R2 転送 fixture と `EXLSXS.Host.Tests`）を通し、承認待ちなしで実行される（Environment `release` は承認者なし・tag ポリシー `v[0-9]*.[0-9]*.[0-9]*` だけを許可）。`workflow_dispatch` は同じタグを指定した再実行にだけ使い、GitHub Release は作らない。ローカルで実行するときは、先に `sigilune status` で登録を確認してから実行する。

```powershell
sigilune status
if ($LASTEXITCODE -eq 0) { pwsh -NoProfile -File scripts/release-local.ps1 } else { throw 'Sigilune の登録が見つからないよ。sigilune setup で Certum アカウントを登録してから /vava を再実行してね' }
```

# AGENTS.md — EXLSXS

Excel 用 VSTO アドイン（リボンから全シートの表示倍率・表示モード・フォント・選択位置を一括整形）を Velopack で配布するプロジェクト。構造と設計判断の正本は [DESIGN.md](DESIGN.md)。

## 構成

- `EXLSXS/` — VSTO アドイン本体 (.NET Framework 4.8.1・legacy csproj)
- `EXLSXS.Host/` — Velopack ホスト (.NET 11)。VSTO 登録・起動時サイレント更新
- `EXLSXS.Host.Tests/` — ホストのテスト
- `build/pack-velopack.ps1` — VSTO publish → host publish → Velopack pack
- `scripts/release-local.ps1` — 署名付きリリース（ビルド → 署名 → 検証 → R2 アップロード → キャッシュパージ）
- `Directory.Build.props` — **バージョンの唯一の定義場所**（`<Version>`）

## 主要コマンド

```powershell
MSBuild EXLSXS.slnx /t:Restore,Rebuild /p:Configuration=Release /p:Platform="Any CPU"
dotnet build EXLSXS.Host/EXLSXS.Host.csproj -c Release
dotnet test EXLSXS.Host.Tests/EXLSXS.Host.Tests.csproj -c Release
pwsh -NoProfile -File scripts/release-local.ps1 -SkipUpload   # 署名付きパック（アップロード無し）
```

## 守ること

- バージョンは `Directory.Build.props` の `<Version>` だけを更新する（csproj・host の版数はすべて導出）。
- vsto staging はフラット構成、publish は `MapFileExtensions=false` を `/p:` で渡し、署名後に VSTO マニフェストを再生成する。配布処理を変えたら `-SkipUpload` の署名付き pack が梱包前検証まで通ることを確認する。ビルド・登録・COM イベント・`dl3` キャッシュの罠は [docs/agents/vsto-build-pitfalls.md](docs/agents/vsto-build-pitfalls.md) を読んでから変更する。
- csproj の VSTO デザイナー構成や `.slnx` の VSTO 行を触る前に [docs/agents/vs2026-project-loading.md](docs/agents/vs2026-project-loading.md) を読む（`.slnx` の VSTO 行に `Type` 属性を付けない）。
- vpk CLI は pack 時に NuGet の最新安定版を解決して使い、Velopack ライブラリは同じ最新安定版に揃える（ずれると pack が止まる）。更新前に [docs/agents/velopack-version-sync.md](docs/agents/velopack-version-sync.md) を読む。
- リリース・配信（タグ push による `release.yml`、Sigilune 署名、`-SkipBuild -ExpectedPackageSha256` による検証済み成果物の配信、固定名ファイルの Cloudflare パージ）は [docs/agents/release-process.md](docs/agents/release-process.md) に従う。
- 配信ホストは `exlsxs.kagayoi.com`（R2 `exlsxs-updates`）だけ。旧ドメイン `nephilim.jp` は削除済みで参照を戻さない。
- 製品ページ（`../Web/lp/exlsxs/`）の配信は `pwsh -NoProfile -File ../Web/deploy/deploy-lp.ps1 -Product exlsxs` を使い、公開ホスト・更新ファイルの既存経路を維持する。

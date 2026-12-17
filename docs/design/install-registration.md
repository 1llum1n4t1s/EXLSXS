# インストールと登録

[DESIGN.md](../../DESIGN.md) から分割した、ホスト（`EXLSXS.Host/`）による導入・登録のデータフロー。

1. Velopackのafter-install fast callbackは前提installerを待たず、HKCUのWindows RunOnce keyへ`EXLSXS.Host.exe --register`を登録して一度だけ再試行を予約する。
2. first runまたは明示的な`--register`は、.NET Framework 4.8.1とVSTO Runtimeを確認し、不足時だけ同梱bootstrapperを信頼検証して実行する。VSTO登録まで成功するとRunOnceの再試行を削除し、失敗時は次回ログオンの回復経路として残す。
3. `VstoRegistration`が32-bit/64-bit Excel用のHKCU add-in key（通常viewと`WOW6432Node`）へ`Manifest`、`FriendlyName`、`Description`、`LoadBehavior`を書き込む。manifestはローカル配置の`.vsto|vstolocal`を参照する。
4. installまたは明示的な`--register`では`LoadBehavior=3`を強制する。install・`--register`・after-update callbackでは、`ExcelDisabledItems`が全Office版のHKCU `Excel\Resiliency\DisabledItems`から、配置先の`EXLSXS.dll`を指す使用不可記録だけを削除する（記録が残るとLoadBehaviorを直しても読み込まれないため）。after-updateは`LoadBehavior`を保持するので、ユーザーがアドイン画面で無効にした状態は変わらない。起動時の確認（`--update-check`など）はどちらも上書きしない。
5. `StartupRegistration`がHKCUのWindows Run keyへ`EXLSXS.Host.exe --update-check`を登録する。uninstall callbackは通常の起動時登録、登録再試行、VSTO登録を解除する。

## 設計判断

- **ユーザー単位の登録**: 設定、VSTO登録、起動時更新をHKCUへ置く。登録に管理者権限を不要にする代わりに、Windows userごとに登録状態を持つ。前提ランタイムの導入ではUAC昇格が発生し得る。
- **登録処理とfast callbackの分離**: after-install callbackはRunOnceの回復経路だけを短時間で登録し、前提条件導入とVSTO登録はfirst runまたは`--register`へ委ねる。インストール完了を長時間ブロックせず、first runが起動しない場合や再起動が必要な場合にも登録を再試行できる。

using Microsoft.Win32;
using System.Runtime.Versioning;
using System.Text;

namespace EXLSXS.Host;

/// <summary>
/// Excel が読み込み失敗を理由に EXLSXS を使用不可にした記録 (Resiliency\DisabledItems) を扱う。
/// 記録が残る間は LoadBehavior=3 に直しても、Excel の画面から有効化しても読み込まれない。
/// </summary>
[SupportedOSPlatform("windows")]
internal static class ExcelDisabledItems
{
    private const string OfficeRegistryPath = @"Software\Microsoft\Office";
    private const string DisabledItemsSubPath = @"Excel\Resiliency\DisabledItems";

    /// <summary>この登録で使用不可記録を外すか。起動のたびの確認では、Excel の判断を残す。</summary>
    internal static bool ShouldClear(AddInRegistrationMode mode) =>
        mode is AddInRegistrationMode.ForceEnabled or AddInRegistrationMode.AfterUpdate;

    /// <summary>
    /// 指定した EXLSXS.dll の使用不可記録を全 Office 版から取り除く。
    /// 別の場所の EXLSXS.dll (開発ビルドなど) や他のアドインの記録には触れない。
    /// </summary>
    public static void Clear(string addInAssemblyPath)
    {
        using var office = Registry.CurrentUser.OpenSubKey(OfficeRegistryPath);
        if (office == null)
        {
            return;
        }

        foreach (var version in office.GetSubKeyNames())
        {
            var path = $@"{OfficeRegistryPath}\{version}\{DisabledItemsSubPath}";
            try
            {
                using var key = Registry.CurrentUser.OpenSubKey(path, writable: true);
                if (key == null)
                {
                    continue;
                }

                foreach (var name in key.GetValueNames())
                {
                    if (key.GetValueKind(name) != RegistryValueKind.Binary
                        || key.GetValue(name) is not byte[] data
                        || !IsEntryFor(data, addInAssemblyPath))
                    {
                        continue;
                    }

                    key.DeleteValue(name, throwOnMissingValue: false);
                    Logger.Log($"Excel disabled-item record removed: HKCU\\{path}\\{name}", LogLevel.Debug);
                }
            }
            catch (Exception ex)
            {
                // 記録の掃除に失敗しても、アドイン登録そのものは止めない。
                Logger.LogException($"Excel disabled-item cleanup failed: HKCU\\{path}", ex);
            }
        }
    }

    /// <summary>記録 (UTF-16 の文字列) が、指定した EXLSXS.dll のものか。</summary>
    internal static bool IsEntryFor(byte[] data, string addInAssemblyPath)
    {
        if (data.Length == 0 || string.IsNullOrWhiteSpace(addInAssemblyPath))
        {
            return false;
        }

        return Encoding.Unicode.GetString(data).Contains(addInAssemblyPath, StringComparison.OrdinalIgnoreCase);
    }
}

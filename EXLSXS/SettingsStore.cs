using Microsoft.Win32;

namespace EXLSXS
{
	// リボンでユーザーが選んだ値を HKCU レジストリに永続化する (書式を変える項目のチェック状態は保存しない)。
	// VSTO は EXCEL.EXE にロードされ、かつ AssemblyVersion がリリースごとに変わるため、
	// バージョン依存のパスに保存される user.config (Properties.Settings) ではなく、
	// バージョン非依存の HKCU\Software\EXLSXS に保存する (リリース更新後も設定を引き継ぐ)。
	// レジストリ操作は失敗しても致命的でないため、読取・書込とも例外を握りつぶし既定動作へフォールバックする。
	internal static class SettingsStore
	{
		private const string RegistryKeyPath = @"Software\EXLSXS";
		private const string WindowViewValueName = "WindowView";
		private const string WindowZoomValueName = "WindowZoom";
		private const string GridlinesValueName = "Gridlines";
		private const string FontNameValueName = "FontName";
		private const string GridSizeMmValueName = "GridSizeMm";
		private const string NumberFormatValueName = "NumberFormat";

		// 保存済みの表示モード (XlWindowView の数値、0 は「変更しない」)。未保存・読取失敗時は null。
		public static int? ReadWindowView()
		{
			return Read(WindowViewValueName) as int?;
		}

		// 保存済みの倍率 (パーセント値、0 は「変更しない」)。未保存・読取失敗時は null。
		public static int? ReadWindowZoom()
		{
			return Read(WindowZoomValueName) as int?;
		}

		// 保存済みの目盛線の扱い (1 は表示、2 は非表示、0 は「変更しない」)。
		public static int? ReadGridlines()
		{
			return Read(GridlinesValueName) as int?;
		}

		public static string ReadFontName()
		{
			return Read(FontNameValueName) as string;
		}

		public static int? ReadGridSizeMm()
		{
			return Read(GridSizeMmValueName) as int?;
		}

		// 保存済みの表示形式の項目名。
		public static string ReadNumberFormat()
		{
			return Read(NumberFormatValueName) as string;
		}

		public static void WriteWindowView(int value)
		{
			Write(WindowViewValueName, value, RegistryValueKind.DWord);
		}

		public static void WriteWindowZoom(int value)
		{
			Write(WindowZoomValueName, value, RegistryValueKind.DWord);
		}

		public static void WriteGridlines(int value)
		{
			Write(GridlinesValueName, value, RegistryValueKind.DWord);
		}

		public static void WriteFontName(string value)
		{
			Write(FontNameValueName, value, RegistryValueKind.String);
		}

		public static void WriteGridSizeMm(int value)
		{
			Write(GridSizeMmValueName, value, RegistryValueKind.DWord);
		}

		public static void WriteNumberFormat(string value)
		{
			Write(NumberFormatValueName, value, RegistryValueKind.String);
		}

		private static object Read(string valueName)
		{
			try
			{
				using (RegistryKey key = Registry.CurrentUser.OpenSubKey(RegistryKeyPath))
				{
					return key?.GetValue(valueName);
				}
			}
			catch
			{
				return null;
			}
		}

		private static void Write(string valueName, object value, RegistryValueKind kind)
		{
			try
			{
				using (RegistryKey key = Registry.CurrentUser.CreateSubKey(RegistryKeyPath))
				{
					key?.SetValue(valueName, value, kind);
				}
			}
			catch
			{
			}
		}
	}
}

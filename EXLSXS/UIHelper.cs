using System;
using System.Windows.Forms;

namespace EXLSXS
{
	public static class UIHelper
	{
		private const string DefaultGuidance =
			"処理を完了できませんでした。セルの編集中やダイアログの表示中でないかを確認して、もう一度実行してください。";

		// 利用者がとれる対処を先に示し、例外の文面は詳細として後ろに添える。
		public static void ShowErrorDialog(Exception e, string guidance = DefaultGuidance)
		{
			MessageBox.Show(
				$"{guidance}\r\n\r\n詳細: {e.Message}",
				Globals.ThisAddIn.AssemblyTitle,
				MessageBoxButtons.OK,
				MessageBoxIcon.Warning);
		}
	}

	// ダイアログの親を Excel のウィンドウにする。
	internal sealed class ExcelWindow : IWin32Window
	{
		public ExcelWindow(int handle)
		{
			Handle = new IntPtr(handle);
		}

		public IntPtr Handle { get; }
	}
}

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Office.Interop.Excel;

namespace EXLSXS
{
	public sealed partial class ThisAddIn
	{
		internal string AssemblyTitle { get; private set; }

		internal string AssemblyProduct { get; private set; }

		internal string PublishVersion { get; private set; }

		internal string AssemblyCopyright { get; private set; }

		private System.Windows.Forms.Timer statusBarTimer;

		private void SetupAddInInfoProperty()
		{
			Assembly executingAssembly = Assembly.GetExecutingAssembly();
			object[] customAttributes = executingAssembly.GetCustomAttributes(false);
			this.AssemblyTitle = customAttributes.OfType<AssemblyTitleAttribute>().FirstOrDefault()?.Title ?? string.Empty;
			this.AssemblyProduct = customAttributes.OfType<AssemblyProductAttribute>().FirstOrDefault()?.Product ?? string.Empty;
			// Velopack + vstolocal 配布では ClickOnce の ApplicationDeployment.IsNetworkDeployed が常に
			// false になり版数が取れないため、アセンブリ版（Directory.Build.props の <Version> 由来）を表示する。
			Version assemblyVersion = executingAssembly.GetName().Version;
			this.PublishVersion = (assemblyVersion != null)
				? $"{assemblyVersion.Major}.{assemblyVersion.Minor}.{assemblyVersion.Build}"
				: "Unknown";
			this.AssemblyCopyright = customAttributes.OfType<AssemblyCopyrightAttribute>().FirstOrDefault()?.Copyright ?? string.Empty;
		}

		private MyRibbon AddInRibbon
		{
			get
			{
				return Globals.Ribbons.GetRibbon<MyRibbon>();
			}
		}

		private void ThisAddIn_Startup(object sender, EventArgs e)
		{
			// EmbedInteropTypes=True のため、文字列ベースの ComAwareEventInfo は
			// イベントメタデータが埋め込まれず NullReferenceException になる。
			// コンパイラが COM イベントバインドを生成する通常の += で購読する。
			this.Application.WorkbookActivate += new AppEvents_WorkbookActivateEventHandler(this.Application_WorkbookActivate);
			this.Application.WorkbookDeactivate += new AppEvents_WorkbookDeactivateEventHandler(this.Application_WorkbookDeactivate);
			try
			{
				this.SetupAddInInfoProperty();
				MyRibbon ribbon = Globals.Ribbons.GetRibbon<MyRibbon>();
				ribbon.RefreshStatus(this.Application.Workbooks.Count > 0);
			}
			catch (Exception ex)
			{
				UIHelper.ShowErrorDialog(ex, "アドインの準備に失敗しました。Excel を再起動してください。");
			}
		}

		private void ThisAddIn_Shutdown(object sender, EventArgs e)
		{
			if (this.statusBarTimer != null)
			{
				ClearStatusBar();
				this.statusBarTimer.Dispose();
			}
		}

		private void Application_WorkbookActivate(Microsoft.Office.Interop.Excel.Workbook Wb)
		{
			// ブック切替中は Excel がビジー状態で COM 呼び出しが失敗しうる。
			// Deactivate と同様、失敗時は Finish の有効状態を更新しないだけにする。
			try
			{
				this.AddInRibbon.RefreshStatus(true);
			}
			catch
			{
			}
		}

		private void Application_WorkbookDeactivate(Microsoft.Office.Interop.Excel.Workbook Wb)
		{
			// Workbooks.Count の COM アクセスは Excel がビジー状態のとき例外を投げうるため、
			// 他の COM アクセスと同様 try/catch で保護する (失敗時は Finish の有効状態を更新しないだけ)。
			try
			{
				this.AddInRibbon.RefreshStatus(this.Application.Workbooks.Count > 1);
			}
			catch
			{
			}
		}

		internal void DoFinish()
		{
			Microsoft.Office.Interop.Excel.Application application = this.Application;
			Microsoft.Office.Interop.Excel.Workbook workbook = application.ActiveWorkbook;
			if (workbook == null)
			{
				MessageBox.Show(
					"適用できるブックがありません。保護ビューの場合は「編集を有効にする」を押してから実行してください。",
					this.AssemblyTitle,
					MessageBoxButtons.OK,
					MessageBoxIcon.Information);
				return;
			}

			MyRibbon addInRibbon = this.AddInRibbon;
			XlWindowView? adjustView = addInRibbon.AdjustView;
			int? adjustZoom = addInRibbon.AdjustZoom;
			bool? adjustGridlines = addInRibbon.AdjustGridlines;
			bool adjustFont = addInRibbon.AdjustFont;
			string adjustFontName = adjustFont ? addInRibbon.AdjustFontName : string.Empty;
			bool adjustGrid = addInRibbon.AdjustGrid;
			bool adjustNumberFormat = addInRibbon.AdjustNumberFormat;
			string adjustNumberFormatCode = adjustNumberFormat ? addInRibbon.AdjustNumberFormatCode : string.Empty;
			bool changesFormat = adjustFont || adjustGrid || adjustNumberFormat;

			// 書式の書き換えは元に戻せないため、実行前に内容を示して確認する。
			if (changesFormat && !ConfirmFormatting(addInRibbon))
			{
				return;
			}

			// mm → pt/px の変換係数 (1inch=25.4mm=72pt=96px)。列幅(文字単位)は既定フォント
			// (Calibri 11・最大数字幅 7px 相当) を前提にした近似式 (「Excel 方眼紙」で広く使われる式)。
			// ブックの既定フォントがこれと異なる場合、厳密な正方形にはならない。
			double gridRowHeightPoints = 0d;
			double gridColumnWidthChars = 0d;
			if (adjustGrid)
			{
				double gridSizeMm = addInRibbon.AdjustGridSizeMm;
				gridRowHeightPoints = gridSizeMm * 2.8346;
				gridColumnWidthChars = (gridSizeMm * 3.7795 - 5) / 7;
			}

			bool restoreScreenUpdating = false;
			bool previousScreenUpdating = true;
			bool restoreEnableEvents = false;
			bool previousEnableEvents = true;
			bool restoreCalculation = false;
			XlCalculation previousCalculation = XlCalculation.xlCalculationAutomatic;
			List<string> failedWorksheets = new List<string>();
			string firstError = null;
			int appliedCount = 0;
			int protectedCount = 0;
			int hiddenCount = 0;
			bool completed = false;

			ClearStatusBar();
			SetWaitCursor(true);

			try
			{
				previousEnableEvents = application.EnableEvents;
				application.EnableEvents = false;
				restoreEnableEvents = true;
			}
			catch
			{
			}

			try
			{
				previousScreenUpdating = application.ScreenUpdating;
				application.ScreenUpdating = false;
				restoreScreenUpdating = true;
			}
			catch
			{
			}

			try
			{
				previousCalculation = application.Calculation;
				application.Calculation = XlCalculation.xlCalculationManual;
				restoreCalculation = true;
			}
			catch
			{
			}

			try
			{
				Microsoft.Office.Interop.Excel.Sheets worksheets = workbook.Worksheets;
				int count = worksheets.Count;
				for (int i = count; i > 0; i--)
				{
					string worksheetLabel = $"#{i}";
					try
					{
						object obj = worksheets[i];
						if (!(obj is Microsoft.Office.Interop.Excel._Worksheet worksheet))
						{
							continue;
						}

						try
						{
							worksheetLabel = worksheet.Name;
						}
						catch
						{
						}

						SetStatusBar($"EXLSXS: {count - i + 1}/{count} 枚目を処理しています…");

						// フォント・方眼紙化・表示形式はセルの書式設定なので、保護シートでは
						// (View/Zoom/選択と異なり) 変更が COM 例外になるためまとめてスキップする。
						bool formatted = false;
						if (changesFormat)
						{
							if (IsWorksheetProtected(worksheet))
							{
								protectedCount++;
							}
							else
							{
								if (adjustFont)
								{
									worksheet.Cells.Font.Name = adjustFontName;
								}

								if (adjustGrid)
								{
									worksheet.Cells.RowHeight = gridRowHeightPoints;
									worksheet.Cells.ColumnWidth = gridColumnWidthChars;
								}

								if (adjustNumberFormat)
								{
									worksheet.Cells.NumberFormat = adjustNumberFormatCode;
								}

								formatted = true;
							}
						}

						// 非表示シートはアクティブ化できないため、表示倍率・選択位置の変更はスキップする。
						if (!IsWorksheetVisible(worksheet))
						{
							hiddenCount++;
							if (formatted)
							{
								appliedCount++;
							}

							continue;
						}

						worksheet.Activate();
						Microsoft.Office.Interop.Excel.Window activeWindow = application.ActiveWindow;
						if (activeWindow != null)
						{
							if (adjustView.HasValue)
							{
								activeWindow.View = adjustView.Value;
							}

							if (adjustZoom.HasValue)
							{
								activeWindow.Zoom = adjustZoom.Value;
							}

							if (adjustGridlines.HasValue)
							{
								activeWindow.DisplayGridlines = adjustGridlines.Value;
							}
						}

						worksheet.get_Range("A1", Missing.Value).Select();

						// 各表示シートのスクロール位置を左上へ戻す。A1 を選択しても
						// ウィンドウ枠を固定/分割しているシートはスクロール対象ペインが
						// 先頭に戻らないため、シートごとに（＝アクティブな今のうちに）明示リセットする。
						// ここでの設定は ScreenUpdating=false でも各シートの表示状態として保持され、
						// 後でそのシートに切り替えた際に左上で表示される。最後に見るシートは
						// finally で画面更新を戻した後に再リセットして確実に反映させる。
						ScrollWindowToTopLeft(activeWindow);
						appliedCount++;
					}
					catch (Exception ex)
					{
						failedWorksheets.Add(worksheetLabel);
						if (firstError == null)
						{
							firstError = ex.Message;
						}
					}
				}

				completed = true;
			}
			finally
			{
				// 仕上げ完了後は一番左 (先頭) の表示シートをアクティブにする。
				ActivateLeftmostVisibleWorksheet(workbook);

				// 自動計算へ戻すと計算イベントが発生しうるため、EnableEvents=false の間に復元する。
				if (restoreCalculation)
				{
					try
					{
						application.Calculation = previousCalculation;
					}
					catch
					{
					}
				}

				if (restoreScreenUpdating)
				{
					try
					{
						application.ScreenUpdating = previousScreenUpdating;
					}
					catch
					{
					}
				}

				// 画面更新を戻した後、最後に見ている（先頭）シートのスクロールを左上へ確実に戻す。
				// ScrollRow/ScrollColumn は ScreenUpdating=false 中は表示へ即時反映されないことがあるため、
				// このタイミングでもう一度リセットして、ユーザーが見るシートを左上表示で確定させる。
				// ActiveWindow の取得自体が COM 例外を投げることがある (ブックが閉じられた直後等) ため、
				// 他の COM アクセスと同様に try/catch で保護する。
				try
				{
					ScrollWindowToTopLeft(application.ActiveWindow);
				}
				catch
				{
				}

				// 最後のシート切替・選択・スクロールまで終えてから、元のイベント状態へ戻す。
				if (restoreEnableEvents)
				{
					try
					{
						application.EnableEvents = previousEnableEvents;
					}
					catch
					{
					}
				}

				SetWaitCursor(false);
				if (!completed)
				{
					ClearStatusBar();
				}
			}

			List<string> notes = new List<string>();
			if (protectedCount > 0)
			{
				notes.Add($"保護された {protectedCount} 枚は書式を変えていません");
			}

			if (hiddenCount > 0)
			{
				notes.Add($"非表示の {hiddenCount} 枚は表示と選択位置を変えていません");
			}

			if (failedWorksheets.Count > 0)
			{
				// 後ろのシートから処理しているため、通知は左からの並びにする。
				failedWorksheets.Reverse();
				ClearStatusBar();
				ShowFailedWorksheets(failedWorksheets, appliedCount, notes, firstError);
				return;
			}

			string suffix = notes.Count > 0 ? $" ({string.Join("、", notes.ToArray())})" : string.Empty;
			ShowStatusBarResult($"EXLSXS: {appliedCount} 枚のシートに適用しました{suffix}");
		}

		private bool ConfirmFormatting(MyRibbon ribbon)
		{
			List<string> changes = new List<string>();
			if (ribbon.AdjustFont)
			{
				changes.Add($"・フォント: {ribbon.AdjustFontName}");
			}

			if (ribbon.AdjustGrid)
			{
				changes.Add($"・方眼紙: {ribbon.AdjustGridSizeLabel}");
			}

			string warning = string.Empty;
			if (ribbon.AdjustNumberFormat)
			{
				changes.Add($"・表示形式: {ribbon.AdjustNumberFormatLabel}");
				if (ribbon.AdjustNumberFormatLabel.StartsWith("日付", StringComparison.Ordinal))
				{
					warning = "数値やパーセンテージのセルも、日付として表示されるようになります。\r\n\r\n";
				}
				else if (ribbon.AdjustNumberFormatLabel == "時刻")
				{
					warning = "数値・日付・パーセンテージのセルも、時刻として表示されるようになります。\r\n\r\n";
				}
				else
				{
					warning = "日付や時刻のセルは数値として表示され、パーセンテージなどの表示形式も置き換わります。\r\n\r\n";
				}
			}

			string message =
				"次の書式を、このブックのすべてのシートのすべてのセルに適用します。\r\n\r\n"
				+ string.Join("\r\n", changes.ToArray())
				+ "\r\n\r\n"
				+ warning
				+ "非表示のシートの書式も変わります。保護されたシートの書式は変わりません。\r\n\r\n"
				+ "適用した内容は「元に戻す」(Ctrl+Z) で戻せません。必要な場合は、先にブックを保存してください。";

			return ChoiceDialog.Show(
				new ExcelWindow(this.Application.Hwnd),
				"全シートに適用",
				message,
				SystemIcons.Warning,
				new[] { "適用する", "キャンセル" },
				defaultIndex: 1,
				cancelIndex: 1) == 0;
		}

		private void ShowFailedWorksheets(List<string> failed, int appliedCount, List<string> notes, string firstError)
		{
			const int shown = 5;
			string names = string.Join("、", failed.Take(shown).ToArray());
			if (failed.Count > shown)
			{
				names += $" ほか {failed.Count - shown} 枚";
			}

			string message = $"{failed.Count} 枚のシートに適用できませんでした。\r\n対象: {names}\r\n\r\n";
			if (appliedCount > 0)
			{
				message += $"ほかの {appliedCount} 枚には適用済みです。\r\n";
			}

			if (notes.Count > 0)
			{
				message += string.Join("、", notes.ToArray()) + "。\r\n";
			}

			message += "シートの保護や結合セルを確認してから、もう一度実行してください。";
			if (!string.IsNullOrEmpty(firstError))
			{
				message += $"\r\n\r\n詳細: {firstError}";
			}

			MessageBox.Show(message, this.AssemblyTitle, MessageBoxButtons.OK, MessageBoxIcon.Warning);
		}

		private void SetWaitCursor(bool waiting)
		{
			try
			{
				this.Application.Cursor = waiting ? XlMousePointer.xlWait : XlMousePointer.xlDefault;
			}
			catch
			{
			}
		}

		private void SetStatusBar(string message)
		{
			try
			{
				this.Application.StatusBar = message;
			}
			catch
			{
			}
		}

		// 結果はしばらく表示してから、Excel の通常の表示へ戻す (戻さないと文字が残り続ける)。
		private void ShowStatusBarResult(string message)
		{
			SetStatusBar(message);
			if (this.statusBarTimer == null)
			{
				this.statusBarTimer = new System.Windows.Forms.Timer { Interval = 8000 };
				this.statusBarTimer.Tick += (sender, e) => ClearStatusBar();
			}

			this.statusBarTimer.Start();
		}

		private void ClearStatusBar()
		{
			try
			{
				this.Application.StatusBar = false;
			}
			catch
			{
				// セルの編集中などは戻せないため、タイマーを止めずに次の機会にやり直す。
				return;
			}

			this.statusBarTimer?.Stop();
		}

		// Excel の「ファイルを開く」→「開いて修復する」と同等の処理。
		// Excel 標準 UI は内部で Workbooks.Open の CorruptLoad 引数を使う修復モードで開くため、
		// ここでも同じ引数を渡して Excel 自身の修復処理に任せる (アドイン側で XML を直したりはしない)。
		//   xlRepairFile  : 読めない部品を直す/捨てながら開く (標準 UI の「修復」)
		//   xlExtractData : 修復できないときにセルの値・数式だけを取り出す (標準 UI の「データの抽出」)
		// 修復結果の一覧 (修復ログ) は Excel 自身が表示するので、DisplayAlerts は変更しない。
		internal void DoOpenAndRepair()
		{
			Microsoft.Office.Interop.Excel.Application application = this.Application;

			// Excel 自身のファイル選択ダイアログを使う (Excel の既定フォルダー・最近使った場所と一貫させるため)。
			// キャンセル時は string ではなく false (bool) が返る。
			object selected = application.GetOpenFilename(
				"Excel ファイル (*.xl*),*.xl*,すべてのファイル (*.*),*.*",
				1,
				"開いて修復するブックを選択",
				Missing.Value,
				false);
			if (!(selected is string path) || string.IsNullOrEmpty(path))
			{
				return;
			}

			// 標準 UI と同じく「修復」か「データの抽出」かを、操作名のボタンで選ばせる。
			int choice = ChoiceDialog.Show(
				new ExcelWindow(application.Hwnd),
				"開いて修復",
				$"「{System.IO.Path.GetFileName(path)}」を修復して開きます。開くだけでは元のファイルは書き換わりません。"
				+ "開いた後は、別の名前で保存してください。\r\n\r\n"
				+ "修復して開く: できるだけ多くのデータを復元します。\r\n"
				+ "データを抽出して開く: 修復できないときに、セルの値と数式だけを取り出します。",
				SystemIcons.Information,
				new[] { "修復して開く", "データを抽出して開く", "キャンセル" },
				defaultIndex: 0,
				cancelIndex: 2);
			XlCorruptLoad corruptLoad;
			switch (choice)
			{
				case 0:
					corruptLoad = XlCorruptLoad.xlRepairFile;
					break;
				case 1:
					corruptLoad = XlCorruptLoad.xlExtractData;
					break;
				default:
					return;
			}

			// 修復したブックは元ファイルを書き換えずに開くだけ。保存先は利用者が決める (別名保存が安全)。
			// EmbedInteropTypes=True でも、名前付き引数の省略は COM 相互運用としてコンパイラが Missing を補う。
			application.Workbooks.Open(path, CorruptLoad: corruptLoad);
		}

		// ブックの一番左 (先頭) の表示シートをアクティブにする。
		// 非表示シートはアクティブ化できないため読み飛ばし、最初に見つかった表示シートをアクティブにする。
		private static void ActivateLeftmostVisibleWorksheet(Microsoft.Office.Interop.Excel.Workbook workbook)
		{
			try
			{
				Microsoft.Office.Interop.Excel.Sheets worksheets = workbook.Worksheets;
				int count = worksheets.Count;
				for (int i = 1; i <= count; i++)
				{
					if (worksheets[i] is Microsoft.Office.Interop.Excel._Worksheet worksheet && IsWorksheetVisible(worksheet))
					{
						worksheet.Activate();
						return;
					}
				}
			}
			catch
			{
			}
		}

		// ウィンドウのスクロール位置を左上へ戻す。
		// Window.ScrollColumn / ScrollRow は「固定枠を除いたスクロール領域」の先頭列 / 行を指す
		// (公式仕様: panes are frozen → ScrollRow excludes the frozen areas)。= 1 を指定すると
		// スクロール対象ペインが最初の非固定セルまで戻る (Excel が有効な最小値へ丸める)。
		// 行・列を固定したウィンドウでも、固定行の列スクロール / 固定列の行スクロールは
		// 対応ペイン間で同期されるため、Window への 1 回の指定で全ペインが左上で揃う。
		// ScrollColumn と ScrollRow は片方が失敗してももう片方を進めたいので個別に try/catch する。
		private static void ScrollWindowToTopLeft(Microsoft.Office.Interop.Excel.Window window)
		{
			if (window == null)
			{
				return;
			}

			try
			{
				window.ScrollColumn = 1;
			}
			catch
			{
			}

			try
			{
				window.ScrollRow = 1;
			}
			catch
			{
			}
		}

		// 取得に失敗した場合は「可視」とみなして表示倍率・選択位置の変更へ進める
		// (安全側: スキップして処理対象から漏らすより、続行する方が実害が小さい)。
		private static bool IsWorksheetVisible(Microsoft.Office.Interop.Excel._Worksheet worksheet)
		{
			try
			{
				return worksheet.Visible == XlSheetVisibility.xlSheetVisible;
			}
			catch
			{
				return true;
			}
		}

		// 取得に失敗した場合は「保護されていない」とみなして書式設定へ進める
		// (安全側: 保護扱いでスキップするより、意図した書式を適用する方を優先する)。
		private static bool IsWorksheetProtected(Microsoft.Office.Interop.Excel._Worksheet worksheet)
		{
			try
			{
				return worksheet.ProtectContents;
			}
			catch
			{
				return false;
			}
		}

		private void InternalStartup()
		{
			base.Startup += this.ThisAddIn_Startup;
			base.Shutdown += this.ThisAddIn_Shutdown;
		}
	}
}

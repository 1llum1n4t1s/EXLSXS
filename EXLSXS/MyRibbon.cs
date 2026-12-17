using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using Microsoft.Office.Tools.Ribbon;

namespace EXLSXS
{
	public partial class MyRibbon
	{
		private const string KeepLabel = "変更しない";
		private const int MinZoom = 50;
		private const int MaxZoom = 200;

		// フォント一覧の先頭に寄せる、日本の事務でよく使うフォント (既定フォントの次に、この順で並べる)。
		private static readonly string[] CommonFontNames =
		{
			"游ゴシック", "游明朝", "メイリオ", "Meiryo UI", "ＭＳ Ｐゴシック", "ＭＳ ゴシック",
			"ＭＳ Ｐ明朝", "ＭＳ 明朝", "BIZ UDPゴシック", "BIZ UDP明朝 Medium", "Calibri", "Arial"
		};

		// 倍率欄の直前の有効値 (null は「変更しない」)。入力が不正なときはこの値へ戻す。
		private int? zoom = 100;

		public bool AdjustFont
		{
			get { return AdjustFontBox.Checked; }
		}

		public string AdjustFontName
		{
			get { return FontBox.SelectedItem?.Label ?? string.Empty; }
		}

		// null は「表示モードを変更しない」。
		public Excel.XlWindowView? AdjustView
		{
			get { return WindowViewBox.SelectedItem?.Tag is Excel.XlWindowView view ? view : (Excel.XlWindowView?)null; }
		}

		// null は「倍率を変更しない」。
		public int? AdjustZoom
		{
			get { return zoom; }
		}

		// null は「目盛線の表示を変更しない」。
		public bool? AdjustGridlines
		{
			get { return GridlinesBox.SelectedItem?.Tag as bool?; }
		}

		public bool AdjustGrid
		{
			get { return AdjustGridBox.Checked; }
		}

		public double AdjustGridSizeMm
		{
			get { return (double)GridSizeBox.SelectedItem.Tag; }
		}

		public string AdjustGridSizeLabel
		{
			get { return GridSizeBox.SelectedItem.Label; }
		}

		public bool AdjustNumberFormat
		{
			get { return AdjustNumberFormatBox.Checked; }
		}

		public string AdjustNumberFormatCode
		{
			get { return (string)NumberFormatBox.SelectedItem.Tag; }
		}

		public string AdjustNumberFormatLabel
		{
			get { return NumberFormatBox.SelectedItem.Label; }
		}

		private void MyRibbon_Load(object sender, RibbonUIEventArgs e)
		{
			try
			{
				LocalBuildLabel.Visible = IsLocalBuild();
			}
			catch
			{
			}

			// 書式を書き換える 3 項目のチェックは起動のたびに OFF にする (前回の値だけを復元する)。
			// フォント一覧の取得だけ Excel COM (StandardFont) に依存し失敗しうるため、
			// COM 非依存の他の設定項目を巻き込まないよう独立した try/catch にする。
			try
			{
				SetupFontBox();
				AdjustFontBox.Checked = false;
			}
			catch
			{
				AdjustFontBox.Checked = false;
				AdjustFontBox.Enabled = false;
				FontBox.Enabled = false;
			}

			try
			{
				SetupWindowViewBox();
				SetupWindowZoomBox();
				SetupGridlinesBox();
			}
			catch
			{
			}

			try
			{
				SetupGridSizeBox();
				SetupNumberFormatBox();
				AdjustGridBox.Checked = false;
				AdjustNumberFormatBox.Checked = false;
			}
			catch
			{
				AdjustGridBox.Checked = false;
				AdjustGridBox.Enabled = false;
				GridSizeBox.Enabled = false;
				AdjustNumberFormatBox.Checked = false;
				AdjustNumberFormatBox.Enabled = false;
				NumberFormatBox.Enabled = false;
			}
		}

		// 実行中の EXLSXS.dll が Velopack 正規インストール先 (%LocalAppData%\EXLSXS\current\vsto\)
		// から読み込まれているかを判定する。一致しなければ bin\Debug/Release 等からのローカルビルドとみなす。
		//
		// ⚠ Assembly.Location は使わない: vstolocal 登録でも strong-name 付きアセンブリは Fusion が
		// シャドウコピーし、Location は %LocalAppData%\assembly\dl3\... を返す (本番/ローカル双方が dl3 経由に
		// なるため Location では区別できず、本番でも「ローカル」と誤判定する)。CodeBase はシャドウコピー前の
		// 元のロード元 URL を返すため、こちらで本番インストール先配下かどうかを判定する。
		// 判定不能時は「ローカル実行」側に倒す (本番で誤ってマークが出るより、開発中にマークが出ない方が困る)。
		private static bool IsLocalBuild()
		{
			try
			{
				string productionRoot = Path.Combine(
					Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
					"EXLSXS", "current", "vsto");

				Assembly assembly = Assembly.GetExecutingAssembly();
				string originPath = null;
				try
				{
					string codeBase = assembly.CodeBase;
					if (!string.IsNullOrEmpty(codeBase))
					{
						originPath = new Uri(codeBase).LocalPath;
					}
				}
				catch
				{
				}

				// CodeBase が取れない環境では Location にフォールバックする
				// (dl3 を返すと誤判定しうるが、CodeBase が無い方が例外的なので最後の手段)。
				if (string.IsNullOrEmpty(originPath))
				{
					originPath = assembly.Location;
				}

				return string.IsNullOrEmpty(originPath)
					|| !originPath.StartsWith(productionRoot, StringComparison.OrdinalIgnoreCase);
			}
			catch
			{
				return true;
			}
		}

		public void RefreshStatus(bool isWorkbookOpened)
		{
			Finish.Enabled = isWorkbookOpened;
		}

		private void Finish_Click(object sender, RibbonControlEventArgs e)
		{
			try
			{
				Globals.ThisAddIn.DoFinish();
			}
			catch (Exception ex)
			{
				UIHelper.ShowErrorDialog(ex);
			}
		}

		// 「開いて修復」はブックが開いていなくても使えるため、RefreshStatus では無効化しない。
		private void OpenAndRepair_Click(object sender, RibbonControlEventArgs e)
		{
			try
			{
				Globals.ThisAddIn.DoOpenAndRepair();
			}
			catch (Exception ex)
			{
				UIHelper.ShowErrorDialog(ex,
					"ファイルを開けませんでした。ファイルが別のアプリで開かれていないか確認してください。"
					+ "修復できない場合は、もう一度「開いて修復」を実行して「データを抽出して開く」を選んでください。");
			}
		}

		private void SetupFontBox()
		{
			// StandardFont の取得は COM 往復で失敗しうるため、重いプレビュー画像生成ループの前に
			// 済ませておく (失敗時に無駄な画像生成をせず即座に catch へ抜けられる)。
			string standardFont = Globals.ThisAddIn.Application.StandardFont;
			string savedFont = SettingsStore.ReadFontName();

			// Excel のフォント一覧のように、各フォント名をそのフォント自身で描画したプレビュー画像を付ける。
			// (画像生成でリボン Load が数百 ms 伸び、生成した Bitmap は UI 生存中常駐するが、
			//  「選択するフォントの見た目が分かる」ことを優先する。)
			using (InstalledFontCollection installedFonts = new InstalledFontCollection())
			{
				// Families は読むたびに新しい配列を返すため、一度だけ取得して解放にも同じものを使う。
				FontFamily[] allFamilies = installedFonts.Families;
				List<FontFamily> families = allFamilies
					.Where(family => family.IsStyleAvailable(FontStyle.Regular))
					.OrderBy(family => FontRank(family.Name, standardFont))
					.ToList();

				// リボンは一覧の画像を同じ寸法にそろえて表示するため、最も長い名前に合わせた幅を全項目で使う。
				int width = 0;
				foreach (FontFamily family in families)
				{
					using (Font font = CreatePreviewFont(family))
					{
						width = Math.Max(width, TextRenderer.MeasureText(family.Name, font).Width);
					}
				}

				width = Math.Min(width, 360);
				foreach (FontFamily family in families)
				{
					RibbonDropDownItem item = Globals.Factory.GetRibbonFactory().CreateRibbonDropDownItem();
					item.Label = family.Name;
					item.Image = CreateFontPreviewImage(family, width);
					FontBox.Items.Add(item);
				}

				foreach (FontFamily family in allFamilies)
				{
					family.Dispose();
				}
			}

			RibbonDropDownItem selectedFont =
				FontBox.Items.FirstOrDefault(item => item.Label == savedFont)
				?? FontBox.Items.FirstOrDefault(item => item.Label == standardFont);
			if (selectedFont != null)
			{
				FontBox.SelectedItem = selectedFont;
				return;
			}

			if (FontBox.Items.Count > 0)
			{
				FontBox.SelectedItemIndex = 0;
			}
		}

		// 並び順: 既定フォント → よく使うフォント → 残り (OrderBy は安定ソートなので残りは元の順)。
		private static int FontRank(string name, string standardFont)
		{
			if (name == standardFont)
			{
				return -1;
			}

			int index = Array.IndexOf(CommonFontNames, name);
			return index >= 0 ? index : CommonFontNames.Length;
		}

		private static Font CreatePreviewFont(FontFamily fontFamily)
		{
			return new Font(fontFamily, 16f, GraphicsUnit.Pixel);
		}

		// フォント名を、そのフォント自身で描画したプレビュー画像にしてドロップダウン一覧に表示する
		// (Excel のフォント一覧と同様)。閉じた FontBox は item.Label(フォント名テキスト)を表示するため、
		// この画像の高さは閉じた箱の高さ・リボンの行間には影響しない (一覧の項目高さだけを決める)。
		// TextRenderer.DrawText (GDI・不透明描画) を使う。GDI+ の DrawString を透明背景に描くと
		// リボン上で文字が出ず空画像になるため、ここは GDI 描画を維持する。
		// 背景を塗るのは、Office の配色が暗くても文字を読めるようにするため。
		// 画像は等倍で描く。Office が画面倍率に合わせて拡大するため、こちらで拡大すると二重に大きくなる。
		private static Bitmap CreateFontPreviewImage(FontFamily fontFamily, int width)
		{
			Bitmap image = new Bitmap(width, 20, PixelFormat.Format24bppRgb);
			using (Graphics graphics = Graphics.FromImage(image))
			using (Font font = CreatePreviewFont(fontFamily))
			{
				graphics.Clear(SystemColors.Window);
				graphics.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
				TextRenderer.DrawText(graphics, fontFamily.Name, font, Point.Empty, SystemColors.WindowText, SystemColors.Window);
			}

			return image;
		}

		// (ラベル, 値) の一覧から RibbonDropDownItem を生成して box に追加し、
		// isSaved に一致する項目 (前回ユーザーが選んだ値) があればそれを、無ければ defaultLabel の項目を選択する。
		private static void PopulateDropDown<T>(RibbonDropDown box, (string Label, T Value)[] items, string defaultLabel, Func<string, T, bool> isSaved)
		{
			foreach (var (label, value) in items)
			{
				RibbonDropDownItem item = Globals.Factory.GetRibbonFactory().CreateRibbonDropDownItem();
				item.Label = label;
				item.Tag = value;
				box.Items.Add(item);
			}

			box.SelectedItem =
				box.Items.FirstOrDefault(item => isSaved(item.Label, (T)item.Tag))
				?? box.Items.First(item => item.Label == defaultLabel);
		}

		private void SetupWindowViewBox()
		{
			// 保存値 0 は「変更しない」。
			int? saved = SettingsStore.ReadWindowView();
			PopulateDropDown(WindowViewBox, new (string Label, Excel.XlWindowView? Value)[]
			{
				("標準", Excel.XlWindowView.xlNormalView),
				("ページ レイアウト", Excel.XlWindowView.xlPageLayoutView),
				("改ページ プレビュー", Excel.XlWindowView.xlPageBreakPreview),
				(KeepLabel, null)
			}, "標準", (label, value) => saved.HasValue && saved.Value == (value.HasValue ? (int)value.Value : 0));
		}

		private void SetupGridlinesBox()
		{
			// 保存値は 1 が表示、2 が非表示、0 が「変更しない」。未保存なら変更しない。
			int? saved = SettingsStore.ReadGridlines();
			PopulateDropDown(GridlinesBox, new (string Label, bool? Value)[]
			{
				(KeepLabel, null),
				("表示する", true),
				("非表示にする", false)
			}, KeepLabel, (label, value) => value.HasValue && saved == (value.Value ? 1 : 2));
		}

		private void SetupWindowZoomBox()
		{
			foreach (string label in new[] { KeepLabel, "50%", "60%", "70%", "75%", "80%", "90%", "100%", "110%", "125%", "150%", "175%", "200%" })
			{
				RibbonDropDownItem item = Globals.Factory.GetRibbonFactory().CreateRibbonDropDownItem();
				item.Label = label;
				WindowZoomBox.Items.Add(item);
			}

			// 保存値 0 は「変更しない」。範囲外の値は使わない。
			int? saved = SettingsStore.ReadWindowZoom();
			if (saved == 0)
			{
				zoom = null;
			}
			else if (saved >= MinZoom && saved <= MaxZoom)
			{
				zoom = saved;
			}

			WindowZoomBox.Text = FormatZoom(zoom);
		}

		private static string FormatZoom(int? value)
		{
			return value.HasValue ? value.Value + "%" : KeepLabel;
		}

		// "85" / "85%" / 全角の「８５％」を 50〜200 の整数として読む。「変更しない」は null。
		private static bool TryParseZoom(string text, out int? value)
		{
			value = null;
			string normalized = (text ?? string.Empty).Normalize(NormalizationForm.FormKC).Trim();
			if (normalized == KeepLabel)
			{
				return true;
			}

			if (int.TryParse(normalized.TrimEnd('%').Trim(), out int number) && number >= MinZoom && number <= MaxZoom)
			{
				value = number;
				return true;
			}

			return false;
		}

		private void SetupGridSizeBox()
		{
			int? saved = SettingsStore.ReadGridSizeMm();
			PopulateDropDown(GridSizeBox, new (string Label, double Value)[]
			{
				("2mm", 2.0),
				("3mm", 3.0),
				("4mm", 4.0),
				("5mm", 5.0),
				("6mm", 6.0),
				("8mm", 8.0),
				("10mm", 10.0),
				("15mm", 15.0),
				("20mm", 20.0)
			}, "5mm", (label, value) => saved.HasValue && saved.Value == (int)value);
		}

		// 標準の「セルの書式設定」ダイアログの数値の書式ドロップダウンと同じ項目構成
		// (標準/数値/通貨/会計/日付(短い/長い)/時刻/パーセンテージ/分数/指数/文字列)。
		private void SetupNumberFormatBox()
		{
			string saved = SettingsStore.ReadNumberFormat();
			PopulateDropDown(NumberFormatBox, new (string Label, string Value)[]
			{
				("標準", "General"),
				("数値", "0.00"),
				("通貨", "\"¥\"#,##0.00_);(\"¥\"#,##0.00)"),
				("会計", "_(\"¥\"* #,##0.00_);_(\"¥\"* (#,##0.00);_(\"¥\"* \"-\"??_);_(@_)"),
				("日付の短い形式", "yyyy/m/d"),
				("日付の長い形式", "yyyy\"年\"m\"月\"d\"日\""),
				("時刻", "h:mm:ss"),
				("パーセンテージ", "0.00%"),
				("分数", "# ?/?"),
				("指数", "0.00E+00"),
				("文字列", "@")
			}, "標準", (label, value) => label == saved);
		}

		// 表示モードをユーザーが変更したら選択値を保存する。
		// (コードで SelectedItem を代入する復元時には SelectionChanged は発火しないため、
		//  これらのハンドラはユーザー操作時のみ呼ばれる。)
		private void WindowViewBox_SelectionChanged(object sender, RibbonControlEventArgs e)
		{
			SettingsStore.WriteWindowView(AdjustView.HasValue ? (int)AdjustView.Value : 0);
		}

		private void GridlinesBox_SelectionChanged(object sender, RibbonControlEventArgs e)
		{
			bool? value = AdjustGridlines;
			SettingsStore.WriteGridlines(value.HasValue ? (value.Value ? 1 : 2) : 0);
		}

		// 倍率をユーザーが変更したら入力値を確かめて保存する。
		private void WindowZoomBox_TextChanged(object sender, RibbonControlEventArgs e)
		{
			if (TryParseZoom(WindowZoomBox.Text, out int? value))
			{
				zoom = value;
				WindowZoomBox.Text = FormatZoom(zoom);
				SettingsStore.WriteWindowZoom(zoom ?? 0);
				return;
			}

			WindowZoomBox.Text = FormatZoom(zoom);
			MessageBox.Show(
				$"倍率は {MinZoom}% から {MaxZoom}% の整数で入力するか、一覧から「{KeepLabel}」を選んでください。",
				Globals.ThisAddIn.AssemblyTitle,
				MessageBoxButtons.OK,
				MessageBoxIcon.Information);
		}

		// 一覧から値を選んだら、その項目を適用対象にする。
		private void FontBox_SelectionChanged(object sender, RibbonControlEventArgs e)
		{
			AdjustFontBox.Checked = true;
			SettingsStore.WriteFontName(AdjustFontName);
		}

		private void GridSizeBox_SelectionChanged(object sender, RibbonControlEventArgs e)
		{
			AdjustGridBox.Checked = true;
			SettingsStore.WriteGridSizeMm((int)AdjustGridSizeMm);
		}

		private void NumberFormatBox_SelectionChanged(object sender, RibbonControlEventArgs e)
		{
			AdjustNumberFormatBox.Checked = true;
			SettingsStore.WriteNumberFormat(AdjustNumberFormatLabel);
		}

		private void AboutButton_Click(object sender, RibbonControlEventArgs e)
		{
			try
			{
				using (AboutBox aboutBox = new AboutBox())
				{
					aboutBox.ShowDialog(new ExcelWindow(Globals.ThisAddIn.Application.Hwnd));
				}
			}
			catch (Exception ex)
			{
				UIHelper.ShowErrorDialog(ex, "バージョン情報を表示できませんでした。");
			}
		}
	}
}

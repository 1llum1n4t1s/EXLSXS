namespace EXLSXS
{
	partial class MyRibbon : Microsoft.Office.Tools.Ribbon.RibbonBase
	{
		/// <summary>
		/// 必要なデザイナー変数です。
		/// </summary>
		private System.ComponentModel.IContainer components = null;

		public MyRibbon()
			: base(Globals.Factory.GetRibbonFactory())
		{
			InitializeComponent();
		}

		/// <summary>
		/// 使用中のリソースをすべてクリーンアップします。
		/// </summary>
		/// <param name="disposing">マネージド リソースを破棄する場合は true を指定し、その他の場合は false を指定します。</param>
		protected override void Dispose(bool disposing)
		{
			if (disposing && (components != null))
			{
				components.Dispose();
			}

			base.Dispose(disposing);
		}

		#region コンポーネント デザイナーで生成されたコード

		/// <summary>
		/// デザイナー サポートに必要なメソッドです。このメソッドの内容を
		/// コード エディターで変更しないでください。
		/// </summary>
		private void InitializeComponent()
		{
			this.TabEXLSXS = this.Factory.CreateRibbonTab();
			this.GroupEXLSXS = this.Factory.CreateRibbonGroup();
			this.Finish = this.Factory.CreateRibbonButton();
			this.AdjustFontBox = this.Factory.CreateRibbonCheckBox();
			this.FontBox = this.Factory.CreateRibbonDropDown();
			this.WindowViewBox = this.Factory.CreateRibbonDropDown();
			this.separator1 = this.Factory.CreateRibbonSeparator();
			this.WindowZoomBox = this.Factory.CreateRibbonComboBox();
			this.StackBox = this.Factory.CreateRibbonBox();
			this.GridlinesBox = this.Factory.CreateRibbonDropDown();
			this.separator2 = this.Factory.CreateRibbonSeparator();
			this.AdjustGridBox = this.Factory.CreateRibbonCheckBox();
			this.GridSizeBox = this.Factory.CreateRibbonDropDown();
			this.AdjustNumberFormatBox = this.Factory.CreateRibbonCheckBox();
			this.NumberFormatBox = this.Factory.CreateRibbonDropDown();
			this.CheckColumnBox = this.Factory.CreateRibbonBox();
			this.ValueColumnBox = this.Factory.CreateRibbonBox();
			this.FormatColumnsBox = this.Factory.CreateRibbonBox();
			this.LocalBuildLabel = this.Factory.CreateRibbonLabel();
			this.GroupFile = this.Factory.CreateRibbonGroup();
			this.OpenAndRepair = this.Factory.CreateRibbonButton();
			this.GroupHelp = this.Factory.CreateRibbonGroup();
			this.AboutButton = this.Factory.CreateRibbonButton();
			this.TabEXLSXS.SuspendLayout();
			this.GroupEXLSXS.SuspendLayout();
			this.GroupFile.SuspendLayout();
			this.GroupHelp.SuspendLayout();
			this.StackBox.SuspendLayout();
			this.CheckColumnBox.SuspendLayout();
			this.ValueColumnBox.SuspendLayout();
			this.FormatColumnsBox.SuspendLayout();
			this.SuspendLayout();
			//
			// TabEXLSXS
			//
			this.TabEXLSXS.Groups.Add(this.GroupEXLSXS);
			this.TabEXLSXS.Groups.Add(this.GroupFile);
			this.TabEXLSXS.Groups.Add(this.GroupHelp);
			this.TabEXLSXS.KeyTip = "X";
			this.TabEXLSXS.Label = "EXLSXS";
			this.TabEXLSXS.Name = "TabEXLSXS";
			// 
			// GroupEXLSXS
			// 
			this.GroupEXLSXS.Items.Add(this.Finish);
			this.GroupEXLSXS.Items.Add(this.separator1);
			this.GroupEXLSXS.Items.Add(this.StackBox);
			this.GroupEXLSXS.Items.Add(this.separator2);
			this.GroupEXLSXS.Items.Add(this.FormatColumnsBox);
			this.GroupEXLSXS.Label = "仕上げ";
			this.GroupEXLSXS.Name = "GroupEXLSXS";
			// 
			// Finish
			// 
			this.Finish.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
			this.Finish.Image = global::EXLSXS.Properties.Resources.ExcelAddIn_64x64;
			this.Finish.Label = "全シートに\n適用";
			this.Finish.Name = "Finish";
			this.Finish.KeyTip = "A";
			this.Finish.ScreenTip = "全シートに適用";
			this.Finish.ShowImage = true;
			this.Finish.SuperTip = "選んだ表示モード・倍率・目盛線の表示をすべてのシートに揃え、各シートの A1 を選択して、先頭のシートを表示します。\r\n\r\n「フォントを揃える」「方眼紙にする」「表示形式を揃える」が ON のときは、確認のうえ、その書式もすべてのシート・すべてのセルに適用します。\r\n\r\n非表示のシートの表示と選択位置、保護されたシートの書式は変更しません。ブックを開くと使えます。";
			this.Finish.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.Finish_Click);
			// 
			// AdjustFontBox
			// 
			this.AdjustFontBox.Label = "フォントを揃える";
			this.AdjustFontBox.Name = "AdjustFontBox";
			this.AdjustFontBox.KeyTip = "F";
			this.AdjustFontBox.ScreenTip = "フォントを揃える";
			this.AdjustFontBox.SuperTip = "ブックのすべてのセルのフォントを、「フォント」で選んだフォントに揃えます。";
			// 
			// FontBox
			// 
			this.FontBox.Label = "フォント";
			this.FontBox.Name = "FontBox";
			this.FontBox.KeyTip = "T";
			this.FontBox.ScreenTip = "揃えるフォント";
			this.FontBox.SelectionChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.FontBox_SelectionChanged);
			this.FontBox.ShowItemImage = true;
			this.FontBox.ShowItemLabel = false;
			this.FontBox.ShowLabel = false;
			this.FontBox.SizeString = "BIZ UDPゴシック";
			this.FontBox.SuperTip = "「フォントを揃える」が ON のとき、すべてのシートのフォントをこの名前に揃えます。";
			// 
			// WindowViewBox
			// 
			this.WindowViewBox.Label = "表示モード";
			this.WindowViewBox.Name = "WindowViewBox";
			this.WindowViewBox.KeyTip = "V";
			this.WindowViewBox.ScreenTip = "表示モード";
			this.WindowViewBox.ShowLabel = true;
			this.WindowViewBox.SizeString = "改ページ プレビュー";
			this.WindowViewBox.SuperTip = "すべてのシートをこの表示モード(標準 / ページ レイアウト / 改ページ プレビュー)に揃えます。「変更しない」を選ぶと、各シートの表示モードはそのままです。";
			this.WindowViewBox.SelectionChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.WindowViewBox_SelectionChanged);
			// 
			// separator1
			// 
			this.separator1.Name = "separator1";
			// 
			// WindowZoomBox
			// 
			this.WindowZoomBox.Label = "倍率";
			this.WindowZoomBox.Name = "WindowZoomBox";
			this.WindowZoomBox.KeyTip = "P";
			this.WindowZoomBox.ScreenTip = "倍率";
			this.WindowZoomBox.ShowLabel = true;
			this.WindowZoomBox.SizeString = "改ページ プレビュー";
			this.WindowZoomBox.Text = null;
			this.WindowZoomBox.SuperTip = "すべてのシートの表示倍率をこの値(50%〜200%)に揃えます。一覧にない値も入力できます。「変更しない」を選ぶと、各シートの倍率はそのままです。";
			this.WindowZoomBox.TextChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.WindowZoomBox_TextChanged);
			//
			// GridlinesBox
			//
			this.GridlinesBox.Label = "目盛線";
			this.GridlinesBox.Name = "GridlinesBox";
			this.GridlinesBox.KeyTip = "L";
			this.GridlinesBox.ScreenTip = "目盛線";
			this.GridlinesBox.ShowLabel = true;
			this.GridlinesBox.SizeString = "改ページ プレビュー";
			this.GridlinesBox.SuperTip = "すべてのシートの目盛線(セルの区切り線)を表示するか非表示にするかを揃えます。「変更しない」を選ぶと、各シートの設定はそのままです。非表示のシートは変更しません。";
			this.GridlinesBox.SelectionChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.GridlinesBox_SelectionChanged);
			//
			// StackBox
			//
			this.StackBox.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
			this.StackBox.Items.Add(this.WindowViewBox);
			this.StackBox.Items.Add(this.WindowZoomBox);
			this.StackBox.Items.Add(this.GridlinesBox);
			this.StackBox.Name = "StackBox";
			//
			// separator2
			//
			this.separator2.Name = "separator2";
			//
			// AdjustGridBox
			//
			this.AdjustGridBox.Label = "方眼紙にする";
			this.AdjustGridBox.Name = "AdjustGridBox";
			this.AdjustGridBox.KeyTip = "G";
			this.AdjustGridBox.ScreenTip = "方眼紙にする";
			this.AdjustGridBox.SuperTip = "ブックのすべてのシートのすべてのセルの行の高さ・列の幅を、「マスのサイズ」で選んだ大きさの正方形に近い形に揃えます(ブックの既定フォントが Calibri 11 でない場合、正方形にならないことがあります)。";
			//
			// GridSizeBox
			//
			this.GridSizeBox.Label = "マスのサイズ";
			this.GridSizeBox.Name = "GridSizeBox";
			this.GridSizeBox.KeyTip = "M";
			this.GridSizeBox.ScreenTip = "マスのサイズ";
			this.GridSizeBox.ShowLabel = false;
			this.GridSizeBox.SizeString = "BIZ UDPゴシック";
			this.GridSizeBox.SelectionChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.GridSizeBox_SelectionChanged);
			this.GridSizeBox.SuperTip = "「方眼紙にする」が ON のとき、すべてのシートのセルをこのサイズの正方形に近い形に揃えます。";
			//
			// AdjustNumberFormatBox
			//
			this.AdjustNumberFormatBox.Label = "表示形式を揃える";
			this.AdjustNumberFormatBox.Name = "AdjustNumberFormatBox";
			this.AdjustNumberFormatBox.KeyTip = "N";
			this.AdjustNumberFormatBox.ScreenTip = "表示形式を揃える";
			this.AdjustNumberFormatBox.SuperTip = "ブックのすべてのシートのすべてのセルの表示形式を、「表示形式」で選んだ形式に揃えます。日付・時刻の形式以外を選ぶと、日付や時刻は数値として表示されます。";
			//
			// NumberFormatBox
			//
			this.NumberFormatBox.Label = "表示形式";
			this.NumberFormatBox.Name = "NumberFormatBox";
			this.NumberFormatBox.KeyTip = "K";
			this.NumberFormatBox.ScreenTip = "表示形式";
			this.NumberFormatBox.ShowLabel = false;
			this.NumberFormatBox.SizeString = "BIZ UDPゴシック";
			this.NumberFormatBox.SelectionChanged += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.NumberFormatBox_SelectionChanged);
			this.NumberFormatBox.SuperTip = "「表示形式を揃える」が ON のとき、すべてのシートのセルの表示形式をこの形式に揃えます。";
			//
			// CheckColumnBox
			//
			this.CheckColumnBox.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
			this.CheckColumnBox.Items.Add(this.AdjustFontBox);
			this.CheckColumnBox.Items.Add(this.AdjustGridBox);
			this.CheckColumnBox.Items.Add(this.AdjustNumberFormatBox);
			this.CheckColumnBox.Name = "CheckColumnBox";
			//
			// ValueColumnBox
			//
			this.ValueColumnBox.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Vertical;
			this.ValueColumnBox.Items.Add(this.FontBox);
			this.ValueColumnBox.Items.Add(this.GridSizeBox);
			this.ValueColumnBox.Items.Add(this.NumberFormatBox);
			this.ValueColumnBox.Name = "ValueColumnBox";
			//
			// FormatColumnsBox
			//
			this.FormatColumnsBox.BoxStyle = Microsoft.Office.Tools.Ribbon.RibbonBoxStyle.Horizontal;
			this.FormatColumnsBox.Items.Add(this.CheckColumnBox);
			this.FormatColumnsBox.Items.Add(this.ValueColumnBox);
			this.FormatColumnsBox.Name = "FormatColumnsBox";
			//
			// LocalBuildLabel
			//
			this.LocalBuildLabel.Label = "⚠ ローカル実行版";
			this.LocalBuildLabel.Name = "LocalBuildLabel";
			this.LocalBuildLabel.ScreenTip = "ローカル実行版";
			this.LocalBuildLabel.SuperTip = "この EXLSXS はローカルでビルドされたバージョンです。Cloudflare R2 で配信されている正式なインストール版ではありません。";
			this.LocalBuildLabel.Visible = false;
			//
			// GroupFile
			//
			this.GroupFile.Items.Add(this.OpenAndRepair);
			this.GroupFile.Label = "ファイル";
			this.GroupFile.Name = "GroupFile";
			//
			// OpenAndRepair
			//
			this.OpenAndRepair.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
			this.OpenAndRepair.Label = "開いて修復";
			this.OpenAndRepair.Name = "OpenAndRepair";
			this.OpenAndRepair.KeyTip = "R";
			this.OpenAndRepair.OfficeImageId = "FileCompactAndRepairDatabase";
			this.OpenAndRepair.ScreenTip = "開いて修復";
			this.OpenAndRepair.ShowImage = true;
			this.OpenAndRepair.SuperTip = "壊れたブックを選び、Excel の「開いて修復する」と同じ処理で開きます。修復できない場合は、セルの値や数式だけを抽出して開くこともできます。";
			this.OpenAndRepair.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.OpenAndRepair_Click);
			//
			// GroupHelp
			//
			this.GroupHelp.Items.Add(this.AboutButton);
			this.GroupHelp.Items.Add(this.LocalBuildLabel);
			this.GroupHelp.Label = "ヘルプ";
			this.GroupHelp.Name = "GroupHelp";
			//
			// AboutButton
			//
			this.AboutButton.ControlSize = Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
			this.AboutButton.Label = "バージョン\n情報";
			this.AboutButton.Name = "AboutButton";
			this.AboutButton.KeyTip = "H";
			this.AboutButton.OfficeImageId = "Info";
			this.AboutButton.ScreenTip = "バージョン情報";
			this.AboutButton.ShowImage = true;
			this.AboutButton.SuperTip = "EXLSXS のバージョンと製品のホームページを表示します。";
			this.AboutButton.Click += new Microsoft.Office.Tools.Ribbon.RibbonControlEventHandler(this.AboutButton_Click);
			//
			// MyRibbon
			//
			this.Name = "MyRibbon";
			this.RibbonType = "Microsoft.Excel.Workbook";
			this.Tabs.Add(this.TabEXLSXS);
			this.Load += new Microsoft.Office.Tools.Ribbon.RibbonUIEventHandler(this.MyRibbon_Load);
			this.TabEXLSXS.ResumeLayout(false);
			this.TabEXLSXS.PerformLayout();
			this.GroupEXLSXS.ResumeLayout(false);
			this.GroupEXLSXS.PerformLayout();
			this.GroupFile.ResumeLayout(false);
			this.GroupFile.PerformLayout();
			this.GroupHelp.ResumeLayout(false);
			this.GroupHelp.PerformLayout();
			this.StackBox.ResumeLayout(false);
			this.StackBox.PerformLayout();
			this.CheckColumnBox.ResumeLayout(false);
			this.CheckColumnBox.PerformLayout();
			this.ValueColumnBox.ResumeLayout(false);
			this.ValueColumnBox.PerformLayout();
			this.FormatColumnsBox.ResumeLayout(false);
			this.FormatColumnsBox.PerformLayout();
			this.ResumeLayout(false);
		}

		#endregion

		internal Microsoft.Office.Tools.Ribbon.RibbonTab TabEXLSXS;
		internal Microsoft.Office.Tools.Ribbon.RibbonGroup GroupEXLSXS;
		internal Microsoft.Office.Tools.Ribbon.RibbonButton Finish;
		internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox AdjustFontBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonDropDown FontBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonDropDown WindowViewBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonSeparator separator1;
		internal Microsoft.Office.Tools.Ribbon.RibbonComboBox WindowZoomBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonBox StackBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonDropDown GridlinesBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonSeparator separator2;
		internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox AdjustGridBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonDropDown GridSizeBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonCheckBox AdjustNumberFormatBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonDropDown NumberFormatBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonBox CheckColumnBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonBox ValueColumnBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonBox FormatColumnsBox;
		internal Microsoft.Office.Tools.Ribbon.RibbonLabel LocalBuildLabel;
		internal Microsoft.Office.Tools.Ribbon.RibbonGroup GroupFile;
		internal Microsoft.Office.Tools.Ribbon.RibbonButton OpenAndRepair;
		internal Microsoft.Office.Tools.Ribbon.RibbonGroup GroupHelp;
		internal Microsoft.Office.Tools.Ribbon.RibbonButton AboutButton;
	}

	partial class ThisRibbonCollection
	{
		internal MyRibbon MyRibbon
		{
			get { return this.GetRibbon<MyRibbon>(); }
		}
	}
}

using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace EXLSXS
{
	public partial class AboutBox : Form
	{
		private const string HomePageUrl = "https://exlsxs.kagayoi.com";

		public AboutBox()
		{
			this.InitializeComponent();
			this.Text = $"{Globals.ThisAddIn.AssemblyTitle} のバージョン情報";
			this.ProductNameLabel.Text = Globals.ThisAddIn.AssemblyProduct;
			this.VersionLabel.Text = $"バージョン {Globals.ThisAddIn.PublishVersion}";
			this.CopyrightLabel.Text = $"{Globals.ThisAddIn.AssemblyCopyright} All rights reserved.";

			// 画面倍率に追従させるため、画像の大きさと折り返し幅はフォントの高さから決める。
			int unit = this.Font.Height;
			this.pictureBox1.Size = new Size(unit * 3, unit * 3);
			this.DisclaimerLabel.MaximumSize = new Size(unit * 22, 0);
		}

		private void OKButton_Click(object sender, EventArgs e)
		{
			base.Close();
		}

		private void HomePageButton_Click(object sender, EventArgs e)
		{
			try
			{
				Process.Start(new ProcessStartInfo(HomePageUrl) { UseShellExecute = true });
			}
			catch (Exception ex)
			{
				UIHelper.ShowErrorDialog(ex, $"ブラウザーを開けませんでした。次のアドレスを開いてください: {HomePageUrl}");
			}
		}
	}
}

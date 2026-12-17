namespace EXLSXS
{
	public partial class AboutBox : global::System.Windows.Forms.Form
	{
		protected override void Dispose(bool disposing)
		{
			if (disposing && this.components != null)
			{
				this.components.Dispose();
			}
			base.Dispose(disposing);
		}

		// 固定座標を使わず AutoSize の行だけで組む (画面倍率 200% で文字が重ならないようにするため)。
		private void InitializeComponent()
		{
			this.components = new global::System.ComponentModel.Container();
			this.layout = new global::System.Windows.Forms.TableLayoutPanel();
			this.pictureBox1 = new global::System.Windows.Forms.PictureBox();
			this.ProductNameLabel = new global::System.Windows.Forms.Label();
			this.VersionLabel = new global::System.Windows.Forms.Label();
			this.CopyrightLabel = new global::System.Windows.Forms.Label();
			this.DisclaimerLabel = new global::System.Windows.Forms.Label();
			this.buttonRow = new global::System.Windows.Forms.FlowLayoutPanel();
			this.HomePageButton = new global::System.Windows.Forms.Button();
			this.OKButton = new global::System.Windows.Forms.Button();
			((global::System.ComponentModel.ISupportInitialize)this.pictureBox1).BeginInit();
			this.layout.SuspendLayout();
			this.buttonRow.SuspendLayout();
			base.SuspendLayout();
			//
			// layout
			//
			this.layout.AutoSize = true;
			this.layout.AutoSizeMode = global::System.Windows.Forms.AutoSizeMode.GrowAndShrink;
			this.layout.ColumnCount = 2;
			this.layout.Controls.Add(this.pictureBox1, 0, 0);
			this.layout.Controls.Add(this.ProductNameLabel, 1, 0);
			this.layout.Controls.Add(this.VersionLabel, 1, 1);
			this.layout.Controls.Add(this.CopyrightLabel, 1, 2);
			this.layout.Controls.Add(this.DisclaimerLabel, 0, 3);
			this.layout.Controls.Add(this.buttonRow, 0, 4);
			this.layout.SetRowSpan(this.pictureBox1, 3);
			this.layout.SetColumnSpan(this.DisclaimerLabel, 2);
			this.layout.SetColumnSpan(this.buttonRow, 2);
			this.layout.Name = "layout";
			this.layout.Padding = new global::System.Windows.Forms.Padding(16);
			this.layout.RowCount = 5;
			//
			// pictureBox1
			//
			this.pictureBox1.Image = global::EXLSXS.Properties.Resources.ExcelAddIn_64x64;
			this.pictureBox1.Margin = new global::System.Windows.Forms.Padding(0, 0, 12, 0);
			this.pictureBox1.Name = "pictureBox1";
			this.pictureBox1.SizeMode = global::System.Windows.Forms.PictureBoxSizeMode.Zoom;
			this.pictureBox1.TabStop = false;
			//
			// ProductNameLabel
			//
			this.ProductNameLabel.AutoSize = true;
			this.ProductNameLabel.Name = "ProductNameLabel";
			//
			// VersionLabel
			//
			this.VersionLabel.AutoSize = true;
			this.VersionLabel.Name = "VersionLabel";
			//
			// CopyrightLabel
			//
			this.CopyrightLabel.AutoSize = true;
			this.CopyrightLabel.Name = "CopyrightLabel";
			//
			// DisclaimerLabel
			//
			this.DisclaimerLabel.AutoSize = true;
			this.DisclaimerLabel.Margin = new global::System.Windows.Forms.Padding(3, 16, 3, 16);
			this.DisclaimerLabel.Name = "DisclaimerLabel";
			this.DisclaimerLabel.Text = "本ソフトに関連して直接又は間接に被ったいかなる損害についても、EXLSXS は一切責任を負いません。";
			//
			// buttonRow
			//
			this.buttonRow.Anchor = global::System.Windows.Forms.AnchorStyles.Right;
			this.buttonRow.AutoSize = true;
			this.buttonRow.AutoSizeMode = global::System.Windows.Forms.AutoSizeMode.GrowAndShrink;
			this.buttonRow.Controls.Add(this.HomePageButton);
			this.buttonRow.Controls.Add(this.OKButton);
			this.buttonRow.Name = "buttonRow";
			this.buttonRow.WrapContents = false;
			//
			// HomePageButton
			//
			this.HomePageButton.AutoSize = true;
			this.HomePageButton.Name = "HomePageButton";
			this.HomePageButton.Padding = new global::System.Windows.Forms.Padding(8, 2, 8, 2);
			this.HomePageButton.TabIndex = 1;
			this.HomePageButton.Text = "製品のホームページを開く";
			this.HomePageButton.UseVisualStyleBackColor = true;
			this.HomePageButton.Click += new global::System.EventHandler(this.HomePageButton_Click);
			//
			// OKButton
			//
			this.OKButton.AutoSize = true;
			this.OKButton.Name = "OKButton";
			this.OKButton.Padding = new global::System.Windows.Forms.Padding(8, 2, 8, 2);
			this.OKButton.TabIndex = 0;
			this.OKButton.Text = "OK";
			this.OKButton.UseVisualStyleBackColor = true;
			this.OKButton.Click += new global::System.EventHandler(this.OKButton_Click);
			//
			// AboutBox
			//
			base.AcceptButton = this.OKButton;
			base.CancelButton = this.OKButton;
			base.AutoScaleDimensions = new global::System.Drawing.SizeF(7f, 18f);
			base.AutoScaleMode = global::System.Windows.Forms.AutoScaleMode.Font;
			this.AutoSize = true;
			this.AutoSizeMode = global::System.Windows.Forms.AutoSizeMode.GrowAndShrink;
			base.Controls.Add(this.layout);
			this.Font = new global::System.Drawing.Font("メイリオ", 9f, global::System.Drawing.FontStyle.Regular, global::System.Drawing.GraphicsUnit.Point, 128);
			base.FormBorderStyle = global::System.Windows.Forms.FormBorderStyle.FixedDialog;
			base.MaximizeBox = false;
			base.MinimizeBox = false;
			base.Name = "AboutBox";
			base.ShowIcon = false;
			base.ShowInTaskbar = false;
			base.SizeGripStyle = global::System.Windows.Forms.SizeGripStyle.Hide;
			base.StartPosition = global::System.Windows.Forms.FormStartPosition.CenterParent;
			this.Text = "AboutBox";
			((global::System.ComponentModel.ISupportInitialize)this.pictureBox1).EndInit();
			this.layout.ResumeLayout(false);
			this.layout.PerformLayout();
			this.buttonRow.ResumeLayout(false);
			this.buttonRow.PerformLayout();
			base.ResumeLayout(false);
			base.PerformLayout();
		}

		private global::System.ComponentModel.IContainer components;

		private global::System.Windows.Forms.TableLayoutPanel layout;

		private global::System.Windows.Forms.PictureBox pictureBox1;

		private global::System.Windows.Forms.Label ProductNameLabel;

		private global::System.Windows.Forms.Label VersionLabel;

		private global::System.Windows.Forms.Label CopyrightLabel;

		private global::System.Windows.Forms.Label DisclaimerLabel;

		private global::System.Windows.Forms.FlowLayoutPanel buttonRow;

		private global::System.Windows.Forms.Button HomePageButton;

		private global::System.Windows.Forms.Button OKButton;
	}
}

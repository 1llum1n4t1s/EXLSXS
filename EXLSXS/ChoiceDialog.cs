using System.Drawing;
using System.Windows.Forms;

namespace EXLSXS
{
	// 操作の名前を書いたボタンで選ばせる小さなダイアログ (MessageBox の「はい / いいえ」を使わないため)。
	// 画面倍率に左右されないよう、固定座標を使わず AutoSize のレイアウトだけで組む。
	internal static class ChoiceDialog
	{
		// 押されたボタンの番号を返す。Esc と閉じるボタンは cancelIndex。
		public static int Show(IWin32Window owner, string title, string message, Icon icon, string[] buttons, int defaultIndex, int cancelIndex)
		{
			using (Form form = new Form())
			{
				form.Text = title;
				form.Font = SystemFonts.MessageBoxFont;
				form.FormBorderStyle = FormBorderStyle.FixedDialog;
				form.MaximizeBox = false;
				form.MinimizeBox = false;
				form.ShowIcon = false;
				form.ShowInTaskbar = false;
				form.StartPosition = FormStartPosition.CenterParent;
				form.AutoSize = true;
				form.AutoSizeMode = AutoSizeMode.GrowAndShrink;

				int unit = form.Font.Height;
				int selected = cancelIndex;

				TableLayoutPanel layout = new TableLayoutPanel
				{
					AutoSize = true,
					AutoSizeMode = AutoSizeMode.GrowAndShrink,
					ColumnCount = 2,
					Padding = new Padding(unit)
				};
				PictureBox picture = new PictureBox
				{
					Image = icon.ToBitmap(),
					SizeMode = PictureBoxSizeMode.Zoom,
					Size = new Size(unit * 2, unit * 2),
					Margin = new Padding(0, 0, unit, unit)
				};
				Label label = new Label
				{
					Text = message,
					AutoSize = true,
					MaximumSize = new Size(unit * 24, 0),
					Margin = new Padding(0, 0, 0, unit),
					UseMnemonic = false
				};
				FlowLayoutPanel buttonRow = new FlowLayoutPanel
				{
					AutoSize = true,
					AutoSizeMode = AutoSizeMode.GrowAndShrink,
					WrapContents = false,
					Anchor = AnchorStyles.Right
				};

				for (int i = 0; i < buttons.Length; i++)
				{
					int index = i;
					Button button = new Button
					{
						Text = buttons[i],
						AutoSize = true,
						Padding = new Padding(unit / 2, unit / 8, unit / 2, unit / 8),
						UseVisualStyleBackColor = true
					};
					button.Click += (sender, e) =>
					{
						selected = index;
						form.Close();
					};
					buttonRow.Controls.Add(button);
					if (i == cancelIndex)
					{
						form.CancelButton = button;
					}

					if (i == defaultIndex)
					{
						form.AcceptButton = button;
						form.Shown += (sender, e) => button.Focus();
					}
				}

				layout.Controls.Add(picture, 0, 0);
				layout.Controls.Add(label, 1, 0);
				layout.Controls.Add(buttonRow, 0, 1);
				layout.SetColumnSpan(buttonRow, 2);
				form.Controls.Add(layout);

				form.ShowDialog(owner);
				picture.Image.Dispose();
				return selected;
			}
		}
	}
}

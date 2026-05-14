using System;
using System.Drawing;
using System.Windows.Forms;

namespace OHLD
{
    public static class CustomMessageBox
    {
        /// <summary>
        /// 显示大号字体提示框
        /// </summary>
        /// <param name="text">提示内容</param>
        /// <param name="caption">标题</param>
        /// <param name="fontSize">字体大小，默认14</param>
        /// <returns>DialogResult.OK / Cancel</returns>
        public static DialogResult Show(string text, string caption, int fontSize, MessageBoxButtons buttons, MessageBoxIcon icon)
        {
            Form msgForm = new Form();
            Label msgLabel = new Label();
            PictureBox picIcon = new PictureBox();
            Button btnOk = new Button();
            Button btnCancel = new Button();

            msgForm.Text = caption;
            msgForm.Size = new Size(680, 220);
            msgForm.StartPosition = FormStartPosition.CenterParent;
            msgForm.FormBorderStyle = FormBorderStyle.FixedDialog;
            msgForm.MinimizeBox = false;
            msgForm.MaximizeBox = false;
            msgForm.ShowInTaskbar = false;

            // 警告图标
            picIcon.Image = SystemIcons.Warning.ToBitmap();
            picIcon.Size = new Size(40, 40);
            picIcon.Location = new Point(20, 20);
            picIcon.SizeMode = PictureBoxSizeMode.StretchImage;

            // 大字体文字
            msgLabel.Text = text;
            msgLabel.Font = new Font("微软雅黑", fontSize, FontStyle.Regular);
            msgLabel.Location = new Point(70, 20);
            msgLabel.Size = new Size(580, 180);

            // 确定按钮
            btnOk.Text = "确定";
            btnOk.DialogResult = DialogResult.OK;
            btnOk.Size = new Size(110, 40);
            btnOk.Location = new Point(420, 240);
            btnOk.Font = new Font("微软雅黑", 11);

            // 取消按钮
            btnCancel.Text = "取消";
            btnCancel.DialogResult = DialogResult.Cancel;
            btnCancel.Size = new Size(110, 40);
            btnCancel.Location = new Point(530, 240);
            btnCancel.Font = new Font("微软雅黑", 11);

            msgForm.Controls.Add(picIcon);
            msgForm.Controls.Add(msgLabel);
            msgForm.Controls.Add(btnOk);
            msgForm.Controls.Add(btnCancel);

            msgForm.AcceptButton = btnOk;
            msgForm.CancelButton = btnCancel;

            DialogResult result = msgForm.ShowDialog();

            picIcon.Dispose();
            msgLabel.Dispose();
            btnOk.Dispose();
            btnCancel.Dispose();
            msgForm.Dispose();

            return result;
        }

    }
}

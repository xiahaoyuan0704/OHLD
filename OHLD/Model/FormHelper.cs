using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OHLD.Model
{
    public class FormHelper
    {
        public static Form _waitForm;

        // ========== 新增：创建等待提示框的方法 ==========
        public static void ShowWaitForm()
        {
            // 创建提示框Form
            _waitForm = new Form
            {
                Text = "处理中",
                Size = new Size(300, 100),
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedSingle, // 固定大小，不可调整
                MaximizeBox = false,
                MinimizeBox = false,
                ControlBox = false, // 隐藏关闭按钮，防止用户手动关闭
                TopMost = true // 置顶显示
            };

            // 添加提示标签
            Label lblWait = new Label
            {
                Text = "处理中，请稍等……",
                Font = new Font("微软雅黑", 12, FontStyle.Regular),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter
            };
            _waitForm.Controls.Add(lblWait);

            // 异步显示提示框（不阻塞主线程）
            Task.Run(() =>
            {
                if (_waitForm != null && !_waitForm.IsDisposed)
                {
                    _waitForm.ShowDialog();
                }
            });
        }

        // ========== 新增：关闭等待提示框的方法 ==========
        public static void CloseWaitForm()
        {
            if (_waitForm != null && !_waitForm.IsDisposed)
            {
                _waitForm.Invoke(new Action(() =>
                {
                    _waitForm.Close();
                    _waitForm.Dispose();
                }));
                _waitForm = null;
            }
        }

        public static void FormVis(string tableName, string tipContent)
        {
            Form tipForm = new Form();
            tipForm.Text = tableName;
            tipForm.Size = new Size(800, 600);
            tipForm.StartPosition = FormStartPosition.CenterParent;
            tipForm.FormBorderStyle = FormBorderStyle.FixedDialog;
            tipForm.MaximizeBox = false;
            tipForm.MinimizeBox = false;
            tipForm.Padding = new Padding(20);

            TextBox txtTip = new TextBox();
            txtTip.Dock = DockStyle.Fill;
            txtTip.Padding = new Padding(10);
            txtTip.Font = new Font("宋体", 14);
            txtTip.Text = tipContent;
            txtTip.Multiline = true;
            txtTip.ReadOnly = true;
            txtTip.ScrollBars = ScrollBars.Vertical;
            txtTip.WordWrap = true;
            txtTip.BorderStyle = BorderStyle.None;
            txtTip.BackColor = tipForm.BackColor;
            tipForm.Controls.Add(txtTip);

            // ===================== 关键在这里 =====================
            tipForm.Shown += (s, e) =>
            {
                txtTip.SelectionStart = 0;
                txtTip.SelectionLength = 0;
            };
            // ======================================================

            txtTip.BringToFront();
            tipForm.ShowDialog();
        }

    }
}

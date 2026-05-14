using System;
using System.Windows.Forms;

namespace OHLD.UI
{
    public partial class ProgressBarForm : Form
    {
        public delegate void UpdateProgressDelegate(int value);
        public event UpdateProgressDelegate OnUpdateProgress;
        public ProgressBarForm()
        {
            InitializeComponent();
        }

        public void UpdateProgress(int value)
        {

            if (progressBar1.InvokeRequired)
            {
                progressBar1.Invoke(new Action<int>(UpdateProgress), value);
            }
            else
            {
                progressBar1.Value = value;
                OnUpdateProgress?.Invoke(value);
            }
        }
        // 可选：更新进度文本
        public void UpdateText(string text)
        {
            if (this.InvokeRequired)
            {
                this.Invoke(new Action<string>(UpdateText), text);
            }
            else
            {
                this.Text = text;
                this.Refresh();
            }
        }
        private void ProgressBarForm_Load(object sender, EventArgs e)
        {

        }
    }
}

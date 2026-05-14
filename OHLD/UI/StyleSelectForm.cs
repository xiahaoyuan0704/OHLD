using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OHLD.UI
{
    public partial class StyleSelectForm : Form
    {

        private RadioButton radOption1, radOption2, radOption3, radOption4;
        private Button btnConfirm;
        public string SelectedStyle { get; private set; }

        public StyleSelectForm()
        {

            Text = "选择图纸类别";
            Size = new System.Drawing.Size(350, 220);
            StartPosition = FormStartPosition.CenterParent;

            // 初始化RadioButton
            radOption1 = new RadioButton { Text = "常用金具串图", Location = new Point(20, 20), Width = 200 };
            radOption2 = new RadioButton { Text = "常用接地装置施工图", Location = new Point(20, 50), Width = 200 };
            radOption3 = new RadioButton { Text = "常用防振设施施工图", Location = new Point(20, 80), Width = 200 };
            radOption4 = new RadioButton { Text = "其他标准图", Location = new Point(20, 110), Width = 200 };

            // 确认按钮
            btnConfirm = new Button { Text = "确认", Location = new Point(120, 140), DialogResult = DialogResult.OK };
            btnConfirm.Click += (s, e) =>
            {
                if (radOption1.Checked) SelectedStyle = radOption1.Text;
                else if (radOption2.Checked) SelectedStyle = radOption2.Text;
                else if (radOption3.Checked) SelectedStyle = radOption3.Text;
                else if (radOption4.Checked) SelectedStyle = radOption4.Text;
                else SelectedStyle = "常用金具串图"; // 默认值
                DialogResult = DialogResult.OK;
            };

            // 添加控件到窗体
            Controls.AddRange(new Control[] { radOption1, radOption2, radOption3, radOption4, btnConfirm });
            InitializeComponent();
        }

        private void StyleSelectForm_Load(object sender, EventArgs e)
        {

        }
    }
}

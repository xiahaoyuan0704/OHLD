using OHLD.Common;
using OHLD.Model;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OHLD.UI
{
    public partial class GLD : Form
    {
        //表格工具
        private OleExcel excelUtil01 = new OleExcel();
        public static List<string> ProjDataHead = new List<string> { "杆塔编号", "塔型(直1耐2)", "杆塔型式", "呼高m", "档距m", "水平档距m", "垂直档距m", "代表档距m", "气象区", "地形",
                "是否为三级舞动区", "是否为三跨区", "是否为稀有覆冰区", "稀有覆冰气温℃", "稀有覆冰风速m/s", "稀有覆冰导线冰厚mm", "稀有覆冰地线冰厚mm", "导线计算平均对地高度m", "地线计算平均对地高度m", "导线型号",
                "导线挂点高差m", "导线分裂数", "导线安全系数", "导线平均运行张力系数", "导线绝缘子串1", "导线串1V串夹角°", "导线串1绝缘子材质", "导线串1绝缘子型号", "导线串1每肢绝缘子片数", "导线绝缘子串2",
                "导线串2V串夹角°", "导线串2绝缘子材质", "导线串2绝缘子型号", "导线串2每肢绝缘子片数", "地线型号", "地线挂点高差m", "地线分裂数", "地线安全系数", "地线平均运行张力系数", "地线绝缘子串1",
                "地线串1绝缘子材质", "地线串1绝缘子型号", "地线串1每肢绝缘子片数", "地线绝缘子串2", "地线串2绝缘子材质", "地线串2绝缘子型号", "地线串2每肢绝缘子片数", "跳线串型号", "V型跳线串夹角°", "跳线串绝缘子材质",
                "跳线绝缘子型号", "跳线串绝缘子每肢片数", "悬垂串重锤片数", "导线间隔棒数", "后导每相防振锤数", "前导每相防振锤数", "后地每根防振锤数", "前地每根防振锤数", "转角度数°", "后侧垂直档距m",
                "前侧垂直档距m","防舞增重系数%" };
        public static List<string> TowerDataHead = new List<string> { "杆塔模块", "杆塔模块类别", "杆塔型式", "塔型(直1耐2)", "呼高m", "规划水平档距m", "规划垂直档距m", "中下导线距m", "上下导线距m", "地线支架高m",
                 "下导线相数", "中导线相数", "上导线相数", "地线根数" };

        public static List<string> UnbalanceDataHead = new List<string> { "杆塔编号", "导线_不均匀冰(N/根)", "导线_三跨验冰(N/根)", "导线_稀有覆冰(N/根)", "地线_不均匀冰(N/根)", "地线_三跨验冰(N/根)", "地线_稀有覆冰(N/根)" };
        public static List<string> ProjDataPrompt = new List<string>
                                                {
                                                    "本塔设计编号，不能为空",
                                                    "本塔塔型，只能是1或2",
                                                    "本塔具体型号，不能为空",
                                                    "本塔呼高m",
                                                    "本塔前侧档距，只能是数字，且不能为空",
                                                    "本塔水平档距，只能是数字，且不能为空",
                                                    "本塔垂直档距，只能是数字，且不能为空",
                                                    "本塔代表档距，只能是数字，且不能为空",
                                                    "本塔前侧当气象区，必须是数据库中有的气象区",
                                                    "本塔前侧档地形，只能是‘平丘’或‘山地’",

                                                    "本塔前侧档是否为三级舞动区，只能是‘是’或‘否’",
                                                    "本塔前侧档是否为三跨区，只能是‘是’或‘否’",
                                                    "本塔前侧档是否为稀有覆冰，只能是‘是’或‘否’",
                                                    "本塔前侧档气温，如‘是否为稀有覆冰列’为‘是’，则只能是数字，且不能为空",
                                                    "本塔前侧档风速，如‘是否为稀有覆冰列’为‘是’，则只能是数字，且不能为空",
                                                    "本塔前侧档导线冰厚，如‘是否为稀有覆冰列’为‘是’，则只能是数字，且不能为空",
                                                    "本塔前侧档地线冰厚，如‘是否为稀有覆冰列’为‘是’，则只能是数字，且不能为空",
                                                    "本塔前侧档导线计算高度，只能是数字，且不能为空",
                                                    "本塔前侧档地线计算高度，只能是数字，且不能为空",
                                                    "本塔前侧档导线型号",

                                                    "前侧塔挂点高度减本塔挂点高度",
                                                    "本塔前侧档导线分裂数，必须为正整数",
                                                    "本塔前侧档导线安全系数，只能是大于1的数字",
                                                    "本塔前侧档平均运行张力，只能是小于1的数字，例如0.25",
                                                    "本塔为直线塔则为悬垂串，本塔为耐张塔则为本塔后侧耐张串",
                                                    "V串填写，非V串则不填",
                                                    "","","",
                                                    "本塔为耐张塔则不能为空，填写前侧耐张串，本塔为直线塔则不填",

                                                    "V串填写，非V串则不填",
                                                    "","","",
                                                    "本塔前侧档地线型号",
                                                    "前侧塔挂点高度减本塔挂点高度",
                                                    "通常填1","","",
                                                    "本塔为直线塔则为悬垂串，本塔为耐张塔则为本塔后侧耐张串",

                                                    "","","",
                                                     "本塔为直线塔则不要填写，否则会把地线当孤立档计算，本塔为耐张塔则为本塔后侧耐张串",
                                                     "","","","","","",

                                                     "","",
                                                     "每串悬垂串的重锤片数，为空或填数字",
                                                     "本塔前侧每相导线的间隔棒数，为空或填数字",
                                                    "","","","",
                                                    "只能为空或数字",
                                                    "可以不填仅供参考",
                                                    "可以不填仅供参考",
                                                    "本塔前侧档无防舞装置则为空或写0，有防舞装置，例：整体增重6%，则填6"
                                                };
        public static List<string> TowerDataPrompt = new List<string> { "可为空，例：5C1", "不能为空，例：SJ3-3", "", "只能是1或2", "填写数字,也可为空", "", "填写数字,也可为空", "比下相高度高一层的定为中相，如无填0，也可为空", "比下相高度高两层的定为上相，如无填0，也可为空", "指地线挂点至最上一层导线挂点的垂距" };
        public static List<string> GTMXBHeader = new List<string> {"杆塔编号", "塔位里程m", "塔位高程m", "杆塔型式", "杆塔呼高m", "桩号", "档距m", "参考线长m", "不含耐张串线长m", "水平档距m",
                        "垂直档距m", "施工基面m", "耐张段长度/代表档距m", "转角度数", "接地型式", "导线金具串型", "导线金具串数", "导线绝缘子材质", "导线绝缘子型号", "导线绝缘子每肢片数",
                        "跳线金具串型", "跳线金具串数量", "跳线绝缘子材质", "跳线绝缘子型号", "跳线绝缘子每肢片数", "地线金具串型", "地线金具串数量", "地线绝缘子材质", "地线绝缘子型号", "地线绝缘子每肢片数",
                        "悬垂串重锤片数", "跳线串重锤片数", "导地线接头", "导线间隔棒数", "导线防振锤数", "地线防振锤数", "交叉跨越物", "气象区", "导线型号", "地线型号",
                        "总相数", "转角/度", "转角/分", "转角/秒", "导线安全系数", "地线安全系数","单侧垂直档距m"};
        public int col_GTMXBHeader = GTMXBHeader.Count;
        public GLD()
        {
            InitializeComponent();
            this.FormClosing += GLD_FormClosing;
            tabControl1.SelectedIndexChanged += TabControl1_SelectedIndexChanged;
            DataGridViewHelper.EnableDoubleBuffering(this.DG_ProjData);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.EnableDoubleBuffering(this.DG_TowerData);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.AddRowNumbers(this.DG_ProjData);//datagridview添加行号
            DataGridViewHelper.AddRowNumbers(this.DG_TowerData);//datagridview添加行号

            RightClick();// 创建右键菜单
        }
        private void RightClick()
        {
            ContextMenuStrip contextMenu1 = new ContextMenuStrip();
            ToolStripMenuItem importProjItem = new ToolStripMenuItem("导入工程数据");
            ToolStripMenuItem checkProjItem = new ToolStripMenuItem("检查工程数据");
            ToolStripMenuItem exportProjItem = new ToolStripMenuItem("导出工程数据");
            ToolStripMenuItem exportItemD = new ToolStripMenuItem("导出定位检查表");
            ToolStripMenuItem deleteItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem SaveProjItem = new ToolStripMenuItem("保存");

            //contextMenu1.Items.AddRange(new ToolStripItem[] { importProjItem, checkProjItem, exportProjItem, exportItemD, deleteItem, SaveProjItem });
            //DG_ProjData.ContextMenuStrip = contextMenu1;// 为DataGridView分配右键菜单

            //importProjItem.Click += (sender, e) =>
            //{
            //    Imput_projData(); // 这里添加导入逻辑
            //};// 这里添加导入逻辑
            //checkProjItem.Click += (sender, e) =>
            //{
            //    bool isDataValid = CheckProjData();
            //    if (!isDataValid)
            //    {
            //        MessageBox.Show("校验通过");
            //    }
            //};

            //exportProjItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("工程数据", DG_ProjData); };// 这里添加导出逻辑
            //exportItemD.Click += (sender, e) => { ExportPositionChecklist(); };//添加导出逻辑
            //deleteItem.Click += (sender, e) =>
            //{
            //    DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_ProjData);// 这里添加删除逻辑
            //};
            //SaveProjItem.Click += (sender, e) => {
            //    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_ProjData, "towerload_projdata", Global.LocalConnectionString);
            //};//添加保存逻辑

            //ContextMenuStrip contextMenu2 = new ContextMenuStrip();
            //ToolStripMenuItem importTowerItem = new ToolStripMenuItem("导入杆塔数据");
            //ToolStripMenuItem checkTowerItem = new ToolStripMenuItem("检查杆塔数据");
            //ToolStripMenuItem exportTowerItem = new ToolStripMenuItem("导出杆塔数据");
            //ToolStripMenuItem deleteTowerItem = new ToolStripMenuItem("删除行");
            //ToolStripMenuItem SaveTowerItem = new ToolStripMenuItem("保存");
            //contextMenu2.Items.AddRange(new ToolStripItem[] { importTowerItem, checkTowerItem, exportTowerItem, deleteTowerItem, SaveTowerItem });// 将菜单项添加到菜单中
            //DG_TowerData.ContextMenuStrip = contextMenu2;// 为DataGridView分配右键菜单

            //importTowerItem.Click += (sender, e) =>
            //{
            //    string sheetName = "荷载计算用杆塔参数表";
            //    bool importSuccess = ExcelHelper.ImportExcel(sheetName, TowerDataHead, DG_TowerData);
            //    if (!importSuccess)
            //    {
            //        return;
            //    }
            //    tabControl1.SelectedTab = tabPage2;//切换到第1个选项卡
            //    bool isDataValid = CheckTowerData();
            //    if (!isDataValid)
            //    {
            //        MessageBox.Show("校验通过");
            //    }
            //};// 添加导入逻辑
            //checkTowerItem.Click += (sender, e) =>
            //{
            //    bool isDataValid = CheckTowerData();
            //    if (!isDataValid)
            //    {
            //        MessageBox.Show("校验通过");
            //    }
            //};
            //exportTowerItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("荷载计算用杆塔参数表", DG_TowerData); };//添加导出逻辑
            //deleteTowerItem.Click += (sender, e) =>
            //{
            //    DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_TowerData);// 这里添加删除逻辑
            //};
            //SaveTowerItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerData, "towerload_towerdata", Global.LocalConnectionString); };//添加保存逻辑                                                                                                  //

        }

        private void GLD_Load(object sender, EventArgs e)
        {

        }
        /// <summary>
        /// TabControl变化的时候，对应的注释也产生变化
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void TabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            // 当选中的是 tabPage1 时
            if (tabControl1.SelectedTab == tabPage1)
            {
                Remark.Text = "注：1.上表“代表档距”及其之后的列，如无特殊说明，均指该塔前侧的参数。";
            }
            // 可根据需要添加其他选项卡切换时的文本设置逻辑
            else if (tabControl1.SelectedTab == tabPage2)
            {
                Remark.Text = "注：1.杆塔模块、杆塔模块类别、规划水平档距、规划垂直档距可不填写；\n    2.如为交流单回塔则中下导线距填左右导线垂距(通常为0)，上下导线距填中导对下导垂距，\n    地线支架高为地线对最上层导线的垂距。";
            }
        }

        private void GLD_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中
        {
            // 弹出确认对话框
            DialogResult result = MessageBox.Show("退出前是否保存“工程数据”表和“杆塔数据”表的数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            switch (result)
            {
                case DialogResult.Yes:
                    // 执行保存操作
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_ProjData, "towerload_projdata", Global.LocalConnectionString);
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerData, "towerload_towerdata", Global.LocalConnectionString);
                    MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
                case DialogResult.Cancel:
                    // 取消关闭操作
                    e.Cancel = true;
                    return;
            }
        }
    }
}

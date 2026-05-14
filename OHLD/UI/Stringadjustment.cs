using System;
using MySql.Data.MySqlClient;
using OHLD.Common;
using OHLD.Model;
using OHLD.Model.Structure;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.OleDb;//连接本地access数据库需要使用这个命名空间
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using System.IO;
using PdfiumViewer;

namespace OHLD.UI
{
    public partial class Stringadjustment : Form
    {
        public static List<string> ProjDataHead = new List<string> { "杆塔编号", "杆塔型式", "转角度数(°)", "导线串挂点位置", "导线耐张绝缘子串型" };
        public static List<string> HangingDataHead = new List<string> { "杆塔模块", "杆塔模块类别", "塔上每个金具串挂点数", "挂点1所在位置(转角内侧or转角外侧)", "挂点1 S(mm)", "挂点1 L(mm)", "挂点2所在位置(转角内侧or转角外侧)", "挂点2 S(mm)", "挂点2 L(mm)","挂点3所在位置(转角内侧or转角外侧)",
                  "挂点3 S(mm)", "挂点3 L(mm)", "挂点4所在位置(转角内侧or转角外侧)", "挂点4 S(mm)", "挂点4 L(mm)", "挂点5所在位置(转角内侧or转角外侧)", "挂点5 S(mm)", "挂点5 L(mm)", "挂点6所在位置(转角内侧or转角外侧)", "挂点6 S(mm)", 
                    "挂点6 L(mm)",};
        public static List<string> MidDataHead = new List<string> { "杆塔编号", "杆塔型式", "转角度数(°)", "导线串挂点位置", "挂点名称","相邻挂孔间距S(mm)", "相邻挂孔投影间距L(mm)", "理论调长值d1(mm)", "导线绝缘子串型" };
        public static List<string> ProjDataPrompt = new List<string>
                                                {
                                                    "考虑塔前后侧可能为不同耐张串和不同转角角度，所以每塔默认有两行数据，不能为空",
                                                    "本塔塔型，不能为空",
                                                    "转角度数，此处默认为线路中心线的转角角度，允许根据实际情况修改，必须为数字(如没有度数则填0)",
                                                    "填写前侧或后侧，不能为空",
                                                    "耐张串型号，不能为空"
                                                };
        public static List<string> TowerHangingDataPrompt = new List<string>
                                                {
                                                    "杆塔模块，可为空",
                                                    "杆塔模块类别不包括呼高，例如【220-GD21D-DJ2-21】对应的杆塔模块类别为【220-GD21D-DJ2】，不能为空",
                                                    "选择1、2、3，对应单挂点、双挂点、三挂点",
                                                    "参见【帮助】、【导线挂点名称规则示意图】，挂点1对应“转角外侧”，如导线横担无坡脚，则只需填写挂点1。",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "参见【帮助】、【导线挂点名称规则示意图】，挂点2对应单回塔“塔身”，对应双回塔“转角外侧”，如导线横担无坡脚，则只需填写挂点1。",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "参见【帮助】、【导线挂点名称规则示意图】，挂点3对应单回塔“转角内侧”，对应双回塔“转角外侧”，如导线横担无坡脚，则只需填写挂点1。",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "参见【帮助】、【导线挂点名称规则示意图】，挂点4对应“转角内侧”，如导线横担无坡脚，则只需填写挂点1。",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "参见【帮助】、【导线挂点名称规则示意图】，挂点5对应“转角内侧”，如导线横担无坡脚，则只需填写挂点1。",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "参见【帮助】、【导线挂点名称规则示意图】，挂点6对应“转角内侧”，如导线横担无坡脚，则只需填写挂点1。",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                    "单位mm，且要求S≥L，参见【帮助】、【耐张塔挂点SL值示意图】",
                                                };
        public static List<string> MidDataPrompt = new List<string>
                                                {
                                                    "每塔按照前后侧编号，前侧和后侧均对应一个杆塔编号",
                                                    "每塔按照前后侧编号，前侧和后侧均对应一个杆塔型式",
                                                    "转角度数，该数字仅用于得到【理论调长值d1】列数据",
                                                    "前侧or后侧",
                                                    "所有挂点名称来自【耐张串调长用杆塔挂点数据】表",
                                                    "所有S值来自【耐张串调长用杆塔挂点数据】表",
                                                    "所有L值来自【耐张串调长用杆塔挂点数据】表",
                                                    "理论调长值d1根据S、L、转角度数计算得到，最终计算前可以根据实际情况修改",
                                                    "导线绝缘子串型，必须为数据库中标准串型，且注意特殊字符均为半角输入"   
                                                };

        public Stringadjustment()
        {
            InitializeComponent();
            this.FormClosing += Stringadjustment_FormClosing;
            tabControl1.SelectedIndexChanged += TabControl1_SelectedIndexChanged;

            DataGridViewHelper.EnableDoubleBuffering(this.DG_ProjData);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.EnableDoubleBuffering(this.DG_HangingData);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.EnableDoubleBuffering(this.DG_MidData);// 打开双缓冲区，使得datagridview刷新速度更快

            DataGridViewHelper.AddRowNumbers(this.DG_ProjData);//datagridview添加行号
            DataGridViewHelper.AddRowNumbers(this.DG_HangingData);//datagridview添加行号
            DataGridViewHelper.AddRowNumbers(this.DG_MidData);//datagridview添加行号
            RightClick();// 创建右键菜单
        }

        private void Stringadjustment_Load(object sender, EventArgs e)
        {
            this.Text = OverHLDesign.Tablename;//给窗体命名
            DataGridViewHelper.BindColumnTooltips(DG_ProjData, ProjDataPrompt);//给DataGridView每一列设置注释提醒
            DataGridViewHelper.BindColumnTooltips(DG_HangingData, TowerHangingDataPrompt);//给DataGridView每一列设置注释提醒
            DataGridViewHelper.BindColumnTooltips(DG_MidData, MidDataPrompt);//给DataGridView每一列设置注释提醒
            // 1 连接本地数据库，填写工程数据相关参数
            string query = "SELECT * FROM stringadjustment_projdata";
            int Col = 5;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, ProjDataHead, Col, DG_ProjData);
            foreach (DataGridViewColumn column in DG_ProjData.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }

            // 2 连接本地数据库，填写杆塔数据相关参数
            query = "SELECT * FROM stringadjustment_hangingdata";
            Col = 21;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, HangingDataHead, Col, DG_HangingData);

            // 3 连接本地数据库，填写中间计算成果参数
            query = "SELECT * FROM stringadjustment_middata";
            Col = 9;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, MidDataHead, Col, DG_MidData);
            foreach (DataGridViewColumn column in DG_MidData.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }

            tabPage1.Text = "耐张串调长用工程数据";
            tabPage2.Text = "耐张串调长用杆塔挂点数据";
            tabPage3.Text = "耐张串理论调长值";

            DG_ProjData.Columns[0].Width = 200;   // 第1列宽度80
            DG_ProjData.Columns[1].Width = 200;  // 第2列宽度120
            DG_ProjData.Columns[2].Width = 200;  // 第3列宽度150
            DG_ProjData.Columns[3].Width = 200;   // 第4列宽度90
            DG_ProjData.Columns[4].Width = 420;  // 第5列宽度100

            DG_MidData.Columns[0].Width = 100;   // 第1列宽度80
            DG_MidData.Columns[1].Width = 150;   // 第1列宽度80
            DG_MidData.Columns[2].Width = 100;   // 第1列宽度80
            DG_MidData.Columns[3].Width = 120;   // 第1列宽度80
            DG_MidData.Columns[4].Width = 150;   // 第1列宽度80
            DG_MidData.Columns[8].Width = 300;   // 第1列宽度80
        }

        private void TabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            // 当选中的是 tabPage1 时
            if (tabControl1.SelectedTab == tabPage1)
            {
                Remark00.Text = "注：上表转角度数为按线路中心坐标取值；\n    如存在进出构架、分支、水平变垂直等特殊档，请手动作图量取每相耐张串理论调长值，并在 第4步 理论调长值计算 完成后的“理论调长值”表修改“理论调长值”列的数字。";
            }
            // 可根据需要添加其他选项卡切换时的文本设置逻辑
            else if (tabControl1.SelectedTab == tabPage2)
            {
                Remark00.Text = "注：1.上表挂点所在位置列，请填写“转角外侧”、“转角内侧”、位于塔身处的挂点填写“塔身”\n    2.分别针对：转角外侧、转角内侧、塔身，挂点的挂孔有几种S、L组合，就填写几种。";
            }
            else if (tabControl1.SelectedTab == tabPage3)
            {
                Remark00.Text = "注：1.如存在进出构架、分支、水平变垂直等特殊档，请导出该表为某塔的某相添加不同的“理论调长值”后导入。";
            }
        }
        private void RightClick()
        {
            //1、耐张串调长用工程数据的右键
            ContextMenuStrip contextMenu1 = new ContextMenuStrip();
            ToolStripMenuItem importProjItem = new ToolStripMenuItem("导入耐张串调长用工程数据");
            ToolStripMenuItem checkProjItem = new ToolStripMenuItem("检查耐张串调长用工程数据");
            ToolStripMenuItem exportProjItem = new ToolStripMenuItem("导出耐张串调长用工程数据");
            ToolStripMenuItem deleteProjItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem SaveProjItem = new ToolStripMenuItem("保存");
            contextMenu1.Items.AddRange(new ToolStripItem[] { importProjItem, checkProjItem, exportProjItem, deleteProjItem,SaveProjItem });
            DG_ProjData.ContextMenuStrip = contextMenu1;// 为DataGridView分配右键菜单

            importProjItem.Click += (sender, e) =>
            {
                importProjData();
            };// 这里添加导入逻辑
            checkProjItem.Click += (sender, e) =>
            {
                bool isDataValid = CheckProjData();// 这里添加检查逻辑
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
                Remark00.Visible = true;
            };

            exportProjItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("耐张串调长用工程数据", DG_ProjData); };// 添加导出逻辑
            deleteProjItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_ProjData);// 这里添加删除逻辑
            };
            SaveProjItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_ProjData, "stringadjustment_projdata", Global.LocalConnectionString);
            };// 添加保存逻辑

                //2、耐张串调长用杆塔挂点数据的右键
            ContextMenuStrip contextMenu2 = new ContextMenuStrip();
            ToolStripMenuItem importItem = new ToolStripMenuItem("导入耐张串调长用杆塔挂点数据");
            ToolStripMenuItem checkItem = new ToolStripMenuItem("检查耐张串调长用杆塔挂点数据");
            ToolStripMenuItem exportItem = new ToolStripMenuItem("导出耐张串调长用杆塔挂点数据");
            ToolStripMenuItem deleteItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem SaveItem = new ToolStripMenuItem("保存");
            contextMenu2.Items.AddRange(new ToolStripItem[] { importItem, checkItem, exportItem, deleteItem,SaveItem });// 将菜单项添加到菜单中
            DG_HangingData.ContextMenuStrip = contextMenu2;// 为DataGridView分配右键菜单

            importItem.Click += (sender, e) =>
            {
                string sheetName = "耐张串调长用杆塔挂点数据";
                bool importSuccess = ExcelHelper.ImportExcel(sheetName, HangingDataHead, DG_HangingData);
                if (!importSuccess)
                {
                    return;
                }
                tabControl1.SelectedTab = tabPage2;//切换到第1个选项卡
                bool isDataValid = CheckHangingData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }

            };// 添加导入逻辑
            checkItem.Click += (sender, e) =>
            {
                bool isDataValid = CheckHangingData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
                Remark00.Visible = true;
            };
            exportItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("耐张串调长用杆塔挂点数据", DG_HangingData); };//添加导出逻辑
            deleteItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_HangingData);// 这里添加删除逻辑
            };
            SaveItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_HangingData, "stringadjustment_hangingdata", Global.LocalConnectionString); };//添存储逻辑
                                                                                                                                                                                    //3、耐张串调长用杆塔挂点数据的右键
            ContextMenuStrip contextMenu3 = new ContextMenuStrip();
            ToolStripMenuItem importMidData = new ToolStripMenuItem("导入耐张串理论调长值");
            ToolStripMenuItem checkMidData = new ToolStripMenuItem("检查耐张串理论调长值");
            ToolStripMenuItem exportMidData = new ToolStripMenuItem("导出耐张串理论调长值");
            ToolStripMenuItem deleteMidItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem SaveMidItem = new ToolStripMenuItem("保存");
            contextMenu3.Items.AddRange(new ToolStripItem[] { importMidData, checkMidData, exportMidData, deleteMidItem,SaveMidItem });// 将菜单项添加到菜单中
            DG_MidData.ContextMenuStrip = contextMenu3;// 为DataGridView分配右键菜单

            importMidData.Click += (sender, e) =>
            {
                string sheetName = "耐张串理论调长值";
                bool importSuccess = ExcelHelper.ImportExcel(sheetName, MidDataHead, DG_MidData);
                if (!importSuccess)
                {
                    return;
                }
                bool isDataValid = CheckMidData();// 添加检查逻辑
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };// 添加导入逻辑
            checkMidData.Click += (sender, e) =>
            {
                bool isDataValid = CheckMidData();// 添加检查逻辑
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
                Remark00.Visible = true;
            };
            exportMidData.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("耐张串理论调长值", DG_MidData); };//添加导出逻辑
            deleteMidItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_HangingData);// 这里添加删除逻辑
            };
            SaveMidItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_MidData, "stringadjustment_middata", Global.LocalConnectionString); };//添加导出逻辑
        }

        private bool CheckProjData()
        {
            bool jud_TowerNumber = false;//杆塔编号
            bool jud_TowerModuleType = false;//杆塔模块类别
            bool jud_LineAngle = false;//转角角度
            bool jud_Str_Model = false;//金具串型号

            DG_ProjData.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage1;//切换到第3个选项卡
            for (int i = 0; i < DG_ProjData.Rows.Count; i++)
            {
                object cellValue = DG_ProjData.Rows[i].Cells[0].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 1杆塔编号，如果为空
                {
                    DG_ProjData.Rows[i].Cells[0].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerNumber = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[0].Style.BackColor = Color.White; }

                cellValue = DG_ProjData.Rows[i].Cells[1].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 2杆塔模块类别，如果为空
                {
                    DG_ProjData.Rows[i].Cells[1].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerModuleType = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[1].Style.BackColor = Color.White; }

                cellValue = DG_ProjData.Rows[i].Cells[2].Value;//HangingP_Loc，只能是空、或者数字
                if (MathLibrary.IsNullOrEmpty(cellValue) || TowerLoad.IsNumeric(cellValue.ToString()))// 3。转角度数可为空
                {
                    DG_ProjData.Rows[i].Cells[2].Style.BackColor = Color.White;
                }
                else
                {
                    DG_ProjData.Rows[i].Cells[2].Style.BackColor = Color.Red;
                    jud_LineAngle = true;
                }
            }

            object[] ARR1 = DataGridViewHelper.GetDistinctColumn(4, DG_ProjData);//获取第4列所有不重复的值
            object[] ARR2 = DataGridViewHelper.FilterNonDatabaseElements(ARR1, Global.SQLConnectionString, "insulator_string", "Model");//过滤出数据库中不存在的值
            for (int i = 0; i < DG_ProjData.Rows.Count; i++)
            {
                // 1. 先获取单元格值并做空值判断（和参考代码格式完全一致）
                object cellValue = DG_ProjData.Rows[i].Cells[4].Value;
                bool isFirstOrLastRow = (i == 0 || i == DG_ProjData.Rows.Count - 1);
                bool isCellValueEmpty = MathLibrary.IsNullOrEmpty(cellValue);
                // 2. 首行/最后一行且值为空 → 直接设为白色，跳过循环
                if (isFirstOrLastRow && isCellValueEmpty)
                {
                    DG_ProjData.Rows[i].Cells[4].Style.BackColor = Color.White;
                    continue;
                }

                // 3. 原有逻辑：数组循环对比（和参考代码格式统一）
                for (int j = 0; j < ARR2.Length; j++)
                {
                    // 空值安全处理：避免空值调用ToString()
                    string cellText = cellValue?.ToString() ?? "";
                    string arrText = ARR2[j].ToString();

                    if (cellText != arrText)
                    {
                        DG_ProjData.Rows[i].Cells[4].Style.BackColor = Color.White;
                    }
                    else
                    {
                        DG_ProjData.Rows[i].Cells[4].Style.BackColor = Color.Red;
                        jud_Str_Model = true;
                        break; // 匹配到后跳出循环，和参考代码逻辑一致
                    }
                }
            }

            if (jud_TowerNumber == true)
            {
                DG_ProjData.Columns[0].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[0].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TowerModuleType == true)
            {
                DG_ProjData.Columns[1].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[1].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_LineAngle == true)
            {
                DG_ProjData.Columns[2].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[2].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Str_Model == true)
            {
                DG_ProjData.Columns[4].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[4].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            bool isAllValid = jud_TowerNumber || jud_TowerModuleType || jud_LineAngle || jud_Str_Model;

            // 3. 只在校验失败时弹出提示框，通过时不弹窗
            if (isAllValid)
            {
                MessageBox.Show("表头行标红列其下方标红色的单元格有错误，请手动修改，或修改Excel表后重新导入",
                                "数据校验失败",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning); // 加图标更直观
            }

            // 4. 返回校验结果，供主程序判断下一步逻辑
            return isAllValid;

        }
        private bool CheckMidData()// 添加检查逻辑
        {
            bool jud_Adj_d1 = false;//理论调长值d1(mm)
            bool jud_Str_Model = false;//金具串型号

            DG_MidData.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage3;//切换到第3个选项卡

            for (int i = 0; i < DG_MidData.Rows.Count; i++)//第一个和最后一个可以为空，因为构架和另一侧构架前侧有可能不挂串
            {
                object cellValue = DG_MidData.Rows[i].Cells[7].Value;

                // 新增逻辑：判断是否是第0行/最后一行且值为空
                bool isFirstOrLastRow = (i == 0 || i == DG_MidData.Rows.Count - 1);
                bool isCellValueEmpty = MathLibrary.IsNullOrEmpty(cellValue);

                // 核心逻辑：优先处理空值场景，再处理数字校验
                if (isFirstOrLastRow && isCellValueEmpty)
                {
                    // 第0行/最后一行且值为空 → 设为白色
                    DG_MidData.Rows[i].Cells[7].Style.BackColor = Color.White;
                }
                else if (!TowerLoad.IsNumeric(cellValue?.ToString() ?? ""))// 理论调长值d1(mm)，如果不是数字
                {
                    // 非空且不是数字 → 设为红色
                    DG_MidData.Rows[i].Cells[7].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_Adj_d1 = true;
                }
                else
                {
                    // 是数字（或非首/尾行且空值）→ 设为白色
                    DG_MidData.Rows[i].Cells[7].Style.BackColor = Color.White;
                }
            }
            object[] ARR1 = DataGridViewHelper.GetDistinctColumn(8, DG_MidData);//获取第8列所有不重复的值
            object[] ARR2 = DataGridViewHelper.FilterNonDatabaseElements(ARR1, Global.SQLConnectionString, "insulator_string", "Model");//过滤出数据库中不存在的值
            for (int i = 0; i < DG_MidData.Rows.Count; i++)
            {
                // 1. 先获取单元格值并做空值判断
                object cellValue = DG_MidData.Rows[i].Cells[8].Value;
                bool isFirstOrLastRow = (i == 0 || i == DG_MidData.Rows.Count - 1);                
                bool isCellValueEmpty = MathLibrary.IsNullOrEmpty(cellValue);

                // 2. 新增规则：首行/最后一行且值为空 → 直接设为白色，跳过后续循环
                if (isFirstOrLastRow && isCellValueEmpty)
                {
                    DG_MidData.Rows[i].Cells[8].Style.BackColor = Color.White;
                    continue; // 跳过当前行的数组对比循环
                }

                // 3. 原有逻辑：非空值时执行数组对比（兼容空值，避免ToString()异常）
                for (int j = 0; j < ARR2.Length; j++)
                {
                    // 空值安全处理：如果cellValue为空，转为空字符串再对比
                    string cellText = cellValue?.ToString() ?? "";
                    string arrText = ARR2[j].ToString();

                    if (cellText != arrText)
                    {
                        DG_MidData.Rows[i].Cells[8].Style.BackColor = Color.White;
                    }
                    else
                    {
                        DG_MidData.Rows[i].Cells[8].Style.BackColor = Color.Red;
                        jud_Str_Model = true;
                        break;
                    }
                }
            }

            if (jud_Adj_d1 == true)
            {
                DG_MidData.Columns[7].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_MidData.Columns[7].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Str_Model == true)
            {
                DG_MidData.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_MidData.Columns[8].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            bool isAllValid = jud_Adj_d1||jud_Str_Model;
            if (isAllValid)
            {
                MessageBox.Show("表头行标红列其下方标红色的单元格有错误，请手动修改，或导出Excel表后修改后重新导入",
                                "数据校验失败",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning); // 加图标更直观
            }
            return isAllValid;
        }
        private bool CheckHangingData()
        {
            bool jud_TowerModuleType = false;//杆塔模块类别
            bool jud_HangingNumPerStr = false;//每个导线耐张串的挂点数
            bool jud_HangingP_Loc = false;//挂点1所在位置
            bool jud_HangingP = false;//挂点尺寸(mm)

            DG_HangingData.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage2;//切换到第2个选项卡

            for (int i = 0; i < DG_HangingData.Rows.Count; i++)
            {
                object cellValue = DG_HangingData.Rows[i].Cells[1].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 杆塔类型，如果为空
                {
                    DG_HangingData.Rows[i].Cells[1].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerModuleType = true;
                }
                else
                { DG_HangingData.Rows[i].Cells[1].Style.BackColor = Color.White; }

                cellValue = DG_HangingData.Rows[i].Cells[2].Value;//挂点数，不能为空，只能是2或3
                if (MathLibrary.IsNullOrEmpty(cellValue) || !TowerLoad.IsNumeric(cellValue.ToString()) || (cellValue.ToString() != "2" && cellValue.ToString() != "3"))
                {
                    DG_HangingData.Rows[i].Cells[2].Style.BackColor = Color.Red;
                    jud_HangingNumPerStr = true;
                }
                else
                { DG_HangingData.Rows[i].Cells[2].Style.BackColor = Color.White; }
                for (int j = 1; j <= 6; j++)
                {
                    cellValue = DG_HangingData.Rows[i].Cells[j * 3].Value;//HangingP_Loc，只能是空、外、内、塔身
                    if (MathLibrary.IsNullOrEmpty(cellValue) ||cellValue.ToString() == "转角外侧" || cellValue.ToString() == "转角内侧" ||cellValue.ToString() == "塔身")// 可为空
                    { 
                        DG_HangingData.Rows[i].Cells[j * 3].Style.BackColor = Color.White;
                    }
                    else
                    {
                        DG_HangingData.Rows[i].Cells[j * 3].Style.BackColor = Color.Red;
                        jud_HangingP_Loc = true;
                    }
                }
                for (int k = 1; k <= 2; k++)
                {
                    for (int j = 1; j <= 6; j++)
                    {
                        cellValue = DG_HangingData.Rows[i].Cells[j * 3 + k].Value;//HangingP01_L和S，只能是空或者数字
                        if (MathLibrary.IsNullOrEmpty(cellValue) || TowerLoad.IsNumeric(cellValue.ToString()))// 可为空,可为数字
                        {
                            DG_HangingData.Rows[i].Cells[j * 3 + k].Style.BackColor = Color.White;
                        }
                        else
                        {
                            DG_HangingData.Rows[i].Cells[j * 3 + k].Style.BackColor = Color.Red;
                            jud_HangingP = true;
                        }
                    }
                }
            }

            if (jud_TowerModuleType == true)
            {
                DG_HangingData.Columns[1].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_HangingData.Columns[1].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_HangingNumPerStr == true)
            {
                DG_HangingData.Columns[2].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_HangingData.Columns[2].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_HangingP_Loc == true)
            {
                MessageBox.Show("挂点所在位置 列红色单元格有错误(只能是空、转角内侧、转角外侧、塔身)，请修改");
            }
            else
            {
                for (int i = 1; i <= 6; i++)
                { DG_HangingData.Columns[i * 3].HeaderCell.Style.BackColor = Color.LightGreen; }// 设置背景颜色为绿色
            }

            if (jud_HangingP == true)
            {
                MessageBox.Show("挂点 S(mm)或挂点 L(mm) 列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            {
                for (int i = 1; i <= 6; i++)
                {
                    for (int j = 1; j <= 2; j++)
                    {
                        DG_HangingData.Columns[i * 3 + j].HeaderCell.Style.BackColor = Color.LightGreen; // 设置背景颜色为绿色
                    }
                }
            }
            bool isAllValid = jud_TowerModuleType || jud_HangingNumPerStr || jud_HangingP_Loc || jud_HangingP;
            // 3. 只在校验失败时弹出提示框，通过时不弹窗
            if (isAllValid)
            {
                MessageBox.Show("表头行标红列其下方标红色的单元格有错误，请手动修改，或修改Excel表后重新导入",
                                "数据校验失败",
                                MessageBoxButtons.OK,
                                MessageBoxIcon.Warning); // 加图标更直观
            }
            return isAllValid;
        }
        /// <summary>
        /// 用杆塔明细表生成,已进行释放Com修改
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void 用杆塔明细表生成ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string sheetNameGTMXB = "本工程杆塔明细表";
            // 1. 先弹出确认-取消提示框
            DialogResult confirmResult = MessageBox.Show(
                $"请准备包含表名为【{sheetNameGTMXB}】和【MXB】的excel文件\r\n并且其中没有名为【工程数据_材料统计用】的工作表\r\n是否继续选择文件？",
                "导入确认",
                MessageBoxButtons.OKCancel,
                MessageBoxIcon.Warning);
            // 点击取消或关闭提示框（右上角×），不弹出文件选择框
            if (confirmResult != DialogResult.OK)
                return;
            // 2. 初始化文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Excel files (*.xls,*.xlsx,*.xlsm)|*.xls;*.xlsx;*.xlsm",
                Title = $"请选择包含【{sheetNameGTMXB}】名称的excel文件",
                FilterIndex = 1,
                DefaultExt = "xlsx",
                Multiselect = false,
                RestoreDirectory = true,
                CheckFileExists = true,
                CheckPathExists = true
            };

            // 3. 显示文件选择对话框：取消选择则返回
            if (openFileDialog.ShowDialog() != DialogResult.OK)
                return;

            // 显示对话框，并检查用户是否点击了“打开”按钮
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlGTMXB = null;
            Excel.Worksheet xlPPara = null;
            Excel.Worksheet xlProjData = null;  // 新增的工程数据表
            Excel.Worksheet xlHangingData = null; // 新增的挂点数据表
            Excel.Sheets xlWorkSheets = null;
            Excel.Worksheet tempSheet = null;   // 遍历用临时工作表

            string excelFilePath = openFileDialog.FileName;// 获取选中的文件路径

            try
            {
                xlApp = new Excel.Application();
                xlApp.DisplayAlerts = false;
                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                xlWorkSheets = xlWorkBook.Sheets;
                bool hasGTMXB = false;          // 是否有【本工程杆塔明细表】
                bool hasProjData = false;       // 是否有【耐张串调长用工程数据】
                bool hasHangingData = false;    // 是否有【耐张串调长用杆塔挂点数据】

                foreach (Excel.Worksheet sheet in xlWorkSheets)
                {
                    tempSheet = sheet; // 临时引用，方便释放
                    if (tempSheet.Name == "本工程杆塔明细表")
                        hasGTMXB = true;
                    if (tempSheet.Name == "耐张串调长用工程数据")
                        hasProjData = true;
                    if (tempSheet.Name == "耐张串调长用杆塔挂点数据")
                        hasHangingData = true;

                    ExcelHelper.ReleaseObject(tempSheet); // 遍历后立即释放临时sheet
                    tempSheet = null;
                }

                // 校验结果：不满足则终止操作
                if (!hasGTMXB)
                {
                    MessageBox.Show("表里缺少名为“本工程杆塔明细表”的工作表，本操作终止");
                    xlApp.Visible = true;
                    return;
                }
                if (hasProjData)
                {
                    MessageBox.Show("表里已有名为“耐张串调长用工程数据”的工作表，本操作终止");
                    xlApp.Visible = true;
                    return;
                }
                if (hasHangingData)
                {
                    MessageBox.Show("表里已有名为“耐张串调长用杆塔挂点数据”的工作表，本操作终止");
                    xlApp.Visible = true;
                    return;
                }
                xlGTMXB = xlWorkBook.Sheets[sheetNameGTMXB] as Excel.Worksheet;

                int rowGTMXB = 0;//本工程杆塔明细表的行数
                object[,] arrGTMXB;
                (arrGTMXB, rowGTMXB) = ExcelHelper.LoadExcelData(excelFilePath, sheetNameGTMXB, 17);//将本工程杆塔明细表导入二维数组，行数也取出来放到变量rowmxb

                string[] arr = new string[] {"杆塔编号", "塔位里程m", "塔位高程m", "杆塔型式", "杆塔呼高m", "桩号", "档距m", "参考线长m", "不含耐张串线长m", "水平档距m",
                    "垂直档距m", "施工基面m", "耐张段长度/代表档距m", "转角度数", "接地型式", "导线金具串型", "导线金具串数"};
                int cols = arr.Length;

                //比对二维数组的第一行(也就是表头行)与arr数组的每一个元素是不是一致，作为要导入的列是否有问题的判断
                bool jud_TableHead = false;
                for (int i = 1; i <= cols; i++)
                {
                    if (!Convert.ToString(arrGTMXB[1, i]).Contains(arr[i - 1]))
                    {
                        jud_TableHead = true;
                        ExcelHelper.SetCellBackColor(xlGTMXB, 1, i, Color.Red);
                        MessageBox.Show("第" + (i) + "列有问题，其表头行应该包含'" + arr[i-1] + "'相关内容，本操作终止，请检查文件");
                        continue;
                    }
                }
                if (jud_TableHead == true)
                {
                    MessageBox.Show("“本工程杆塔明细表”中的表头行与 安徽院通用的杆塔明细表 表头行不一致（列数、表头行文字均不允许修改），请检查！");
                    xlApp.Visible = true;
                    return;
                }
                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();
                progressForm.Text = "开始处理表格，请稍等……";

                //1、开始处理工程参数表
                xlProjData = (Excel.Worksheet)xlWorkBook.Sheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                xlProjData.Name = "耐张串调长用工程数据";//在表格中添加名为"工程数据"的新表
                ExcelHelper.SetRangeValue(xlProjData, 1, 1, 1, 5, ProjDataHead.ToArray()); //表头行文本格式
                ExcelHelper.AddCellComment(xlProjData, 1, 3, "程序:\n暂全部按线路中心线取转角度数，如存在进出构架、分支、水平变垂直等特殊档，可逐相增加单元格行数，为每相添加不同的转角度数");
                ExcelHelper.AddCellComment(xlProjData, 1, 5, "程序:\n注意：请确保耐张串为数据库中已有的串型，否则无法进行调长计算");


                object[,] ProjArr = new object[rowGTMXB * 2, 5]; // 列数根据实际需求调整
                int targetRow = 0;
                for (int i = 2; i < rowGTMXB; i++)
                {
                    object cellValue = arrGTMXB[i + 1, 13];
                    if (!MathLibrary.IsNullOrEmpty(cellValue)) // 如果不是空
                    {
                        // 第一步：处理 arrGTMXB[i,42]、arrGTMXB[i,43]、arrGTMXB[i,44] 的空值和数字校验
                        double num42 = 0, num43 = 0, num44 = 0;
                        bool isInvalid = false;

                        // 处理第42列（索引42）
                        if (arrGTMXB[i, 42] != null && !string.IsNullOrEmpty(arrGTMXB[i, 42].ToString().Trim()))
                        {
                            if (!double.TryParse(arrGTMXB[i, 42].ToString().Trim(), out num42))
                            {
                                isInvalid = true; // 不是数字，标记为非法
                            }
                        }
                        // 为空则默认0，无需额外处理

                        // 处理第43列（索引43）
                        if (arrGTMXB[i, 43] != null && !string.IsNullOrEmpty(arrGTMXB[i, 43].ToString().Trim()))
                        {
                            if (!double.TryParse(arrGTMXB[i, 43].ToString().Trim(), out num43))
                            {
                                isInvalid = true;
                            }
                        }

                        // 处理第44列（索引44）
                        if (arrGTMXB[i, 44] != null && !string.IsNullOrEmpty(arrGTMXB[i, 44].ToString().Trim()))
                        {
                            if (!double.TryParse(arrGTMXB[i, 44].ToString().Trim(), out num44))
                            {
                                isInvalid = true;
                            }
                        }

                        // 第二步：赋值计算结果或标记非法
                        if (isInvalid)
                        {
                            ProjArr[targetRow * 2, 2] = "非法数字";
                            ProjArr[targetRow * 2 + 1, 2] = "非法数字";
                        }
                        else
                        {
                            // 正常计算：度 + 分/60 + 秒/3600（适配角度转换逻辑）
                            ProjArr[targetRow * 2, 2] = num42 + num43 / 60 + num44 / 3600;
                            ProjArr[targetRow * 2 + 1, 2] = num42 + num43 / 60 + num44 / 3600;
                        }

                        // 其他列赋值（保留原有逻辑，仅优化格式）
                        ProjArr[targetRow * 2, 0] = arrGTMXB[i, 1];
                        ProjArr[targetRow * 2 + 1, 0] = arrGTMXB[i, 1];
                        ProjArr[targetRow * 2, 1] = arrGTMXB[i, 4];
                        ProjArr[targetRow * 2 + 1, 1] = arrGTMXB[i, 4];
                        ProjArr[targetRow * 2, 3] = "后侧";
                        ProjArr[targetRow * 2 + 1, 3] = "前侧";
                        ProjArr[targetRow * 2, 4] = arrGTMXB[i, 16];
                        ProjArr[targetRow * 2 + 1, 4] = arrGTMXB[i + 1, 16];

                        targetRow++;
                    }
                }
                ExcelHelper.SetRangeValue(xlProjData, 2, 1, rowGTMXB * 2, 5, ProjArr);//将二维数组一次性写入Excel文件
                //2、开始处理挂点参数表
                xlHangingData = (Excel.Worksheet)xlWorkBook.Sheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                xlHangingData.Name = "耐张串调长用杆塔挂点数据";//在表格中添加名为"工程数据"的新表
                ExcelHelper.SetRangeValue(xlHangingData, 1, 1, 1, 21, HangingDataHead.ToArray()); //表头行文本格式
                string[] Arr = new string[rowGTMXB]; // 列数根据实际需求调整
                for (int i = 2; i < rowGTMXB; i++)
                {
                    object cellValue = arrGTMXB[i + 1, 13];
                    if (cellValue != null && !string.IsNullOrEmpty(cellValue.ToString()))//如果不是空
                    {
                        Arr[targetRow] = arrGTMXB[i, 4].ToString();
                        targetRow++;
                    }
                }
                string[] LArr = ProcessArray(Arr);
                string[,] HangingArr =  ConvertToHangingArray(LArr);
                //ExcelHelper.SetRangeValue(xlHangingData, 2, 2, HangingArr.GetLength(0), HangingArr.GetLength(1), HangingArr);//将二维数组一次性写入Excel文件
                ExcelHelper.SetRangeValue(xlHangingData, 2, 2, HangingArr.Length, 1, HangingArr);//将二维数组一次性写入Excel文件
                progressForm.Close();
                xlApp.DisplayAlerts = true;                
                MessageBox.Show("已生成名为“耐张串调长用工程数据”和“耐张串调长用杆塔挂点数据”的表，请补充完善后，进入第2步 导入工程数据表，和第3步 导入杆塔挂点数据");
                xlApp.Visible = true;
            }
            catch (Exception ex)
            {
                // 步骤1：空引用校验，避免xlApp未初始化导致新异常
                if (xlApp != null)
                {
                    xlApp.Visible = true; // 异常时也显示Excel，方便用户排查问题
                }
                MessageBox.Show($"操作失败：{ex.Message}\n详细信息：{ex.StackTrace}");
            }
            finally// 强制垃圾回收
            {
                ExcelHelper.ReleaseObject(tempSheet);
                ExcelHelper.ReleaseObject(xlGTMXB);
                ExcelHelper.ReleaseObject(xlPPara);
                ExcelHelper.ReleaseObject(xlProjData);
                ExcelHelper.ReleaseObject(xlHangingData);
                ExcelHelper.ReleaseObject(xlWorkSheets);

                // 2. 释放工作簿（无论是否可见，都要释放）
                if (xlWorkBook != null)
                {
                    try
                    {
                        // 仅当Excel不可见时，自动保存并关闭（可见时由用户手动操作）
                        if (xlApp != null && !xlApp.Visible)
                        {
                            xlWorkBook.Close(SaveChanges: true);
                        }
                    }
                    finally
                    {
                        ExcelHelper.ReleaseObject(xlWorkBook);
                    }
                }

                // 3. 释放Excel应用（仅后台运行时退出）
                if (xlApp != null)
                {
                    try
                    {
                        if (!xlApp.Visible)
                        {
                            xlApp.Quit();
                        }
                    }
                    finally
                    {
                        ExcelHelper.ReleaseObject(xlApp);
                    }
                }

                // 4. 强制GC回收残留资源
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
            }            
        }

        /// <summary>
        /// 完成耐张串调长计算
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void Start_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckMidData();
            if (isDataValid)
                return;
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Sheets xlWorkSheets = null; // 单独声明，便于finally释放
            Excel.Worksheet lastSheet = null;
            bool keepExcelOpen = false; // ✅ 声明在try外面，默认false（异常时默认关闭Excel）
            try
            {
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    return;
                }
                int lastrowMD = DG_MidData.Rows.Count;//确定MidData的行数 
                if (lastrowMD == 0)
                {
                    MessageBox.Show("请先计算或者导入“理论调长值”！");
                    return;
                }
                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);//创建工作簿            
                xlApp.Visible = false;//不显示Excel界面
                xlApp.DisplayAlerts = false; // 禁用警告提示
                xlWorkSheets = xlWorkBook.Sheets;//获取工作表集合

                while (xlWorkSheets.Count > 1) // 删除多余工作表（保留第一个）
                {
                    lastSheet = (Excel.Worksheet)xlWorkSheets[xlWorkSheets.Count];
                    lastSheet.Delete();
                } 
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets[1];
                xlWorkSheet.Name = "耐张串调长计算表";

                object[,] Larr = new object[lastrowMD, 9];//9列二维数组，用于盛放界面上DG_MidData的内容
                Larr = DataGridViewHelper.PutOutArr(this.DG_MidData, 9);
                object[,] MidData = RemoveFirstRow(Larr);//去掉表头行
                object[] str = DataGridViewHelper.GetDistinctColumn(8, this.DG_MidData);//获取第8列的不重复项
                object[,] HardwareAdj = new object[str.Length, 8];//创建一个二维数组，用来存储能查到的所有不同绝缘子串的Model、挂点数、PT\DB\P板型号，和相应调长尺寸。

                for (int i = 0; i < str.Length; i++)//将不同的金具串型的调长金具型号和调长金具对应的调节尺寸放在数组里。
                {
                    var strValue = str[i]?.ToString()?.Trim();
                    if (!string.IsNullOrEmpty(strValue))
                    {
                        string query01 = "SELECT * FROM insulator_string WHERE Model = @Model";//根据绝缘子串Model，查询绝缘子串调长金具
                        var parameters = new List<MySqlParameter>{ new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = strValue }};
                        InsulatorString insulatorString = Global.dbSystem.GetDataTable(query01, parameters.ToArray()).ToSingleModel<InsulatorString>();
                        if (insulatorString != null && insulatorString.Mounting_pointnum != 1)//如果查询到该绝缘子串，且挂点数不为1，挂点为1的话，不需要调长，就没必要统计调长金具了
                        {
                            HardwareAdj[i, 0] = insulatorString.Model;//绝缘子串型号
                            HardwareAdj[i, 1] = insulatorString.Mounting_pointnum;//挂点数
                            HardwareAdj[i, 2] = insulatorString.TensionStrP;//耐张串用P板
                            HardwareAdj[i, 3] = insulatorString.TensionStrPT;//耐张串用PT板
                            HardwareAdj[i, 4] = insulatorString.TensionStrDB;//耐张串用DB板
                            ProcessHardwareAdj(HardwareAdj, i, 2, 5);  // 处理P板（输入索引1，目标索引4）//存入的是object型，调用时：int[] intArray = (int[])str1[rowIndex, targetColIndex];
                            ProcessHardwareAdj(HardwareAdj, i, 3, 6);  // 处理PT板（输入索引2，目标索引5）
                            ProcessHardwareAdj(HardwareAdj, i, 4, 7);  // 处理DB板（输入索引3，目标索引6）
                        }
                    }
                }
                object[,] Result_in = new object[lastrowMD, 6];//内联调整板型号及尺寸
                object[,] Result_out = new object[lastrowMD, 8];//外联调整板型号及尺寸
                object[,] Result_mostout = new object[lastrowMD, 8];//最外联调整板型号及尺寸
                bool chaochu = false;//判断理论调长值是不是超出了能够计算得到的数值范围
                bool strYes = false;//判断是不是有串存在
                bool threeHangingPoint = false;//判断是不是有三挂点串

                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();

                for (int i = 0; i < lastrowMD; i++)
                {
                    if (lastrowMD <= 0) continue;
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (lastrowMD-1)));
                    progressForm.Text = $"正在处理excel表格格式，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新

                    if (TowerLoad.IsNumeric(MidData[i, 7].ToString()))//如果第7列调整长度列是数字，则进行计算
                    { 
                        for (int j = 0; j < str.Length; j++)
                        {
                            if(str[j] != null  && MidData[i, 8].ToString() == str[j].ToString() && HardwareAdj[j, 0] == null)//如果在newStr中找到了对应的串，且在HardwareAdj中找不到对应的内容，则说明该串不存在于数据库，或者有这个串，但是串不可调长 
                            {
                                this.DG_MidData.Rows[i].Cells[8].Style.BackColor = Color.Red;
                                this.DG_MidData.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                                strYes = true;//串不存在
                            }
                            else if (MidData[i, 8] != null && HardwareAdj[j, 0] != null && MidData[i, 8].ToString() == HardwareAdj[j, 0].ToString())
                            {
                                Result_in[i, 0] = HardwareAdj[j, 2];
                                Result_in[i, 2] = HardwareAdj[j, 3];
                                Result_in[i, 4] = HardwareAdj[j, 4];

                                Result_out[i, 0] = HardwareAdj[j, 2];
                                Result_out[i, 2] = HardwareAdj[j, 3];
                                Result_out[i, 4] = HardwareAdj[j, 4];
                                int[] P = (int[])HardwareAdj[j, 5];
                                int[] PT = (int[])HardwareAdj[j, 6];
                                int[] DB = (int[])HardwareAdj[j, 7];
                                int[] RESULT = FindSumPairs(Convert.ToInt16(MidData[i, 7]), 2, DB, PT, P);                                
                                Result_in[i, 1] = RESULT != null ? RESULT[2] : 0; // 判断返回结果是否为null，如是则返回0
                                Result_in[i, 3] = RESULT != null ? RESULT[1] : 0; // 判断返回结果是否为null，如是则返回0
                                Result_in[i, 5] = RESULT != null ? RESULT[0] : 0; // 判断返回结果是否为null，如是则返回0

                                Result_out[i, 1] = RESULT != null ? RESULT[5] : 0; // 判断返回结果是否为null，如是则返回0
                                Result_out[i, 3] = RESULT != null ? RESULT[4] : 0; // 判断返回结果是否为null，如是则返回0
                                Result_out[i, 5] = RESULT != null ? RESULT[3] : 0; // 判断返回结果是否为null，如是则返回0
                                Result_out[i, 6] = (RESULT != null ? RESULT[6] : 0) + Convert.ToInt16(MidData[i, 7]);
                                Result_out[i, 7] =RESULT != null ? RESULT[6] : 0; 
                                
                                if (Convert.ToInt16(HardwareAdj[j, 1]) == 3)//如果挂点数为3，则在外联基础上处理最外联调整板型号及尺寸
                                {
                                    threeHangingPoint = true;
                                    Result_mostout[i, 0] = HardwareAdj[j, 2];
                                    Result_mostout[i, 2] = HardwareAdj[j, 3];
                                    Result_mostout[i, 4] = HardwareAdj[j, 4];
                                    if (Convert.ToInt16(MidData[i, 7])>= 0)//如果大与0，则内侧最短、外侧长、最外侧更长。没有问题
                                    {
                                        int[] MID = { Convert.ToInt16(Result_out[i, 1]), Convert.ToInt16(Result_out[i, 3]), Convert.ToInt16(Result_out[i, 5]) };
                                        int[] RESULT_1 = FindSumPairsMostOut(Convert.ToInt16(MidData[i, 7]), 2, DB, PT, P,MID);//返回一个数组包含4个数字
                                        Result_mostout[i, 1] = RESULT_1 != null ? RESULT_1[2] : 0; // 判断返回结果是否为null，如是则返回0
                                        Result_mostout[i, 3] = RESULT_1 != null ? RESULT_1[1] : 0; // 判断返回结果是否为null，如是则返回0
                                        Result_mostout[i, 5] = RESULT_1 != null ? RESULT_1[0] : 0; // 判断返回结果是否为null，如是则返回0
                                        Result_mostout[i, 6] = (RESULT_1 != null ? RESULT_1[3] : 0) + Convert.ToInt16(MidData[i, 7]);
                                        Result_mostout[i, 7] = RESULT_1 != null ? RESULT_1[3] : 0; // 判断返回结果是否为null，如是则返回0
                                    }
                                    else if (Convert.ToInt16(MidData[i, 7]) < 0)//如果小于0，则内侧最长、外侧短、最外侧更短。
                                    {
                                        int[] MID = { Convert.ToInt16(Result_in[i, 1]), Convert.ToInt16(Result_in[i, 3]), Convert.ToInt16(Result_in[i, 5]) };
                                        int[] RESULT_1 = FindSumPairsMostOut(-Convert.ToInt16(MidData[i, 7]), 2, DB, PT, P, MID);//返回一个数组包含4个数字
                                        Result_mostout[i, 1] = RESULT_1 != null ? RESULT_1[2] : 0; // 判断返回结果是否为null，如是则返回0
                                        Result_mostout[i, 3] = RESULT_1 != null ? RESULT_1[1] : 0; // 判断返回结果是否为null，如是则返回0
                                        Result_mostout[i, 5] = RESULT_1 != null ? RESULT_1[0] : 0; // 判断返回结果是否为null，如是则返回0
                                        Result_mostout[i, 6] = -(RESULT_1 != null ? RESULT_1[3] : 0) + Convert.ToInt16(MidData[i, 7]);
                                        Result_mostout[i, 7] = RESULT_1 != null ? RESULT_1[3] : 0; // 判断返回结果是否为null，如是则返回0

                                        int P_1 = Convert.ToInt16(Result_mostout[i, 1]);
                                        int PT_1 = Convert.ToInt16(Result_mostout[i, 3]);
                                        int DB_1 = Convert.ToInt16(Result_mostout[i, 5]);

                                        Result_mostout[i, 1] = Convert.ToInt16(Result_out[i, 1]);
                                        Result_mostout[i, 3] = Convert.ToInt16(Result_out[i, 3]);
                                        Result_mostout[i, 5] = Convert.ToInt16(Result_out[i, 5]);

                                        Result_out[i, 1] = Convert.ToInt16(Result_in[i, 1]);
                                        Result_out[i, 3] = Convert.ToInt16(Result_in[i, 3]);
                                        Result_out[i, 5] = Convert.ToInt16(Result_in[i, 5]);

                                        Result_in[i, 1] = P_1;
                                        Result_in[i, 3] = PT_1;
                                        Result_in[i, 5] = DB_1;
                                    }
                                }
                                break;
                            }
                        }
                        if (Convert.ToInt16(Result_in[i, 1]) == 0)//如果Result_in[i, 1]) == 0说明差值超出了可以计算的范围，需要标出来
                        { 
                            this.DG_MidData.Rows[i].Cells[7].Style.BackColor = Color.Red; //超范围的数字标出来
                            chaochu = true;
                        }
                    }
                }
                if (chaochu == true)//差值的表头行也涂红色
                {
                    //MessageBox.Show("有理论调长值超出可计算范围情况，界面单元格已标注红色，且excel表计算值均为0，请检查！");
                    this.DG_MidData.Columns[7].HeaderCell.Style.BackColor = Color.Red; 
                }

                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 1, MidData.GetLength(0), MidData.GetLength(1), MidData);
                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 10, Result_in.GetLength(0), Result_in.GetLength(1), Result_in);
                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 16, Result_out.GetLength(0), Result_out.GetLength(1), Result_out);

                string[,] arrCANS1 = new string[4, 2] {
                    {"注：1、“转角外侧”横担理论调长值计算公式：d1=S*Sin((A/2 + ACOS((L/S))", ""},
                    {"    2、非“转角外侧”横担理论调长值计算公式：d1=S*Sin((A/2 - ACOS((L/S))", ""},
                    {"    3、实际调长值计算公式：d2=（P外+PT外+DB外）-（P内+PT内+DB内）", ""},
                    {DateTime.Now.ToString("生成时间"), DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")},
                };
                ExcelHelper.SetRangeValue(xlWorkSheet, lastrowMD + 3, 1, 4, 2, arrCANS1);

                List<string> excelHouHead = new List<string> { "P板型号", "P板长度(mm)", "PT板型号", "PT板长度(mm)", "DB板型号", "DB板长度(mm)", "P板型号", "P板长度(mm)", "PT板型号", "PT板长度(mm)", "DB板型号", "DB板长度(mm)", "实际调长值d2(mm)", "实际调长值与理论调长值之差(mm)" };
                string[] excelHead = MidDataHead.Concat(excelHouHead).ToArray();//拼接成一个一维数组。
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, 1, excelHead.Length, excelHead);

                for (int i = 1; i <= 9; i++)
                { 
                    ExcelHelper.MergeCells(xlWorkSheet, 1, i, 2, 1); 
                }
                ExcelHelper.MergeCells(xlWorkSheet, 1, 10, 1, 6);
                ExcelHelper.MergeCells(xlWorkSheet, 1, 16, 1, 8);
                ExcelHelper.SetCellValue(xlWorkSheet, 1, 10, "内联调整板");
                ExcelHelper.SetCellValue(xlWorkSheet, 1, 16, "外联调整板");
                if (threeHangingPoint == true)//如果挂点数为3，则显示最外联调整板
                {
                    ExcelHelper.SetCellValue(xlWorkSheet, 1, 16, "双挂点串的外联调整板/三挂点串的中联调整板");
                    ExcelHelper.SetCellValue(xlWorkSheet, 1, 24, "三挂点串的外联调整板");
                    ExcelHelper.MergeCells(xlWorkSheet, 1, 24, 1, 8);

                    string[] excelthreeHHead = { "P板型号", "P板长度(mm)", "PT板型号", "PT板长度(mm)", "DB板型号", "DB板长度(mm)", "实际调长值d2(mm)", "实际调长值与理论调长值之差(mm)" };
                    ExcelHelper.SetRangeValue(xlWorkSheet, 2, 24, 1, excelthreeHHead.Length, excelthreeHHead);

                    ExcelHelper.SetBordersLine(xlWorkSheet, $"X1:AE{lastrowMD + 2}", Excel.XlLineStyle.xlContinuous);// 设置边框
                    ExcelHelper.SetRangeBackColor(xlWorkSheet, $"X1:AE{lastrowMD + 2}", Color.LightGray);//表格底色改为天蓝色

                    ExcelHelper.SetRangeValue(xlWorkSheet, 3, 24, Result_mostout.GetLength(0), Result_out.GetLength(1), Result_mostout);//将最外联二维数组一次性写入Excel
                    ExcelHelper.SetRangeFontColor(xlWorkSheet, $"Y3:Y{lastrowMD + 2}", Color.Red);
                    ExcelHelper.SetRangeFontColor(xlWorkSheet, $"AA3:AA{lastrowMD + 2}", Color.Red);
                    ExcelHelper.SetRangeFontColor(xlWorkSheet, $"AC3:AC{lastrowMD + 2}", Color.Red);
                }

                for (int j = 1; j <= 4; j++)//从第3行开始处理，处理到lastrowMD+2行结束，处理1-4列    
                { 
                    ExcelMerge(xlWorkSheet, 3,lastrowMD+2, j);
                }
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A1:W{lastrowMD + 2}", Excel.XlLineStyle.xlContinuous);
                ExcelHelper.SetRangeBackColor(xlWorkSheet, $"J1:O{lastrowMD + 2}", Color.SkyBlue);
                ExcelHelper.SetRangeBackColor(xlWorkSheet, $"P1:W{lastrowMD + 2}", Color.LightGreen);
                ExcelHelper.SetRangeFontColor(xlWorkSheet, $"K3:K{lastrowMD + 2}", Color.Red);
                ExcelHelper.SetRangeFontColor(xlWorkSheet, $"M3:M{lastrowMD + 2}", Color.Red);
                ExcelHelper.SetRangeFontColor(xlWorkSheet, $"O3:O{lastrowMD + 2}", Color.Red);
                ExcelHelper.SetRangeFontColor(xlWorkSheet, $"Q3:Q{lastrowMD + 2}", Color.Red);
                ExcelHelper.SetRangeFontColor(xlWorkSheet, $"S3:S{lastrowMD + 2}", Color.Red);
                ExcelHelper.SetRangeFontColor(xlWorkSheet, $"U3:U{lastrowMD + 2}", Color.Red);
                ExcelHelper.SetRangeFontColor(xlWorkSheet, $"W3:W{lastrowMD + 2}", Color.Red);

                ExcelHelper.SetHorizontalAlignment(xlWorkSheet, $"1:{lastrowMD + 2}", Excel.XlHAlign.xlHAlignCenter);//全部文字水平居中
                ExcelHelper.SetVerticalAlignment(xlWorkSheet, "1:2", Excel.XlVAlign.xlVAlignCenter);// 第一、二行垂直居中、文字自动换行
                ExcelHelper.SetWrapText(xlWorkSheet, "1:2", true);//自动换行
                ExcelHelper.SetRowHeight(xlWorkSheet, "2:2", 90);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "B:B", 20);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "E:E", 15);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "F:AE", 6);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "I:I", 25);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "L:L", 13);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "N:N", 13);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "R:R", 13);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "T:T", 13);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "Z:Z", 13);
                ExcelHelper.SetColumnWidth(xlWorkSheet, "AB:AB", 13);
                
                tabControl1.SelectedTab = tabPage3;//切换到第1个选项卡
                if (chaochu == true && strYes == true)//串不存在)//差值的表头行也涂红色
                {
                    Remark00.Text = "注：1、有理论调长值超出可计算范围情况，界面中“理论调长值”单元格已标注红色，且excel表计算值均为0，请检查;\n    2、有绝缘子串未在数据库中查到或不可调长，界面中“导线绝缘子串”单元格已标注红色，请检查。";
                    Remark00.ForeColor = Color.Red;
                }
                else if (chaochu == true && strYes == false)//串存在)//差值的表头行也涂红色
                {
                    Remark00.Text = "注：1、有理论调长值超出可计算范围情况，界面中“理论调长值”单元格已标注红色，且excel表计算值均为0，请检查;";
                    Remark00.ForeColor = Color.Red;
                }
                else if (chaochu == false && strYes == true)//串不存在)//差值的表头行也涂红色
                {
                    Remark00.Text = "注：1、有绝缘子串未在数据库中查到或不可调长，界面中“导线绝缘子串”单元格已标注红色，请检查。";
                    Remark00.ForeColor = Color.Red;
                }

                // 2添加“调长金具调长参数表”
                ExcelHelper.AddWorksheet(xlWorkSheets, 2, "调长金具调长参数表");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["调长金具调长参数表"];
                string[] ArrHardw = { "金具串型号", "调长金具型号", "长度1(mm)", "长度2(mm)", "长度3(mm)", "长度4(mm)", "长度5(mm)", "长度6(mm)", "长度7(mm)", "长度8(mm)", "长度9(mm)", "长度10(mm)", "长度11(mm)", "长度12(mm)", "长度13(mm)" };
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, ArrHardw.Length, ArrHardw);
                List<object[]> result = ConvertHardwareAdj(HardwareAdj);
                object[,] ARR = ConvertToListWithPadding(result);
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, ARR.GetLength(0), ARR.GetLength(1), ARR);//将基本信息二维数组一次性写入Excel文件

                // 2. 选择保存路径为桌面
                string savePath = Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
                string mlSourceFileName = "000耐张串补偿距离调整表.dwg"; // 数据库中的原始文件名
                string mlNewFileName = $"{Global.Config.ProInf.ProjNum}-D05-00X 耐张串补偿距离调整表.dwg"; // 新命名规则
                string mlFullPath = Path.Combine(savePath, mlNewFileName);
                // 保存文件
                try
                {
                    OverHLDesign.DownLoadFileDirect(mlFullPath, mlSourceFileName, Global.SQLConnectionString);
                    MessageBox.Show($"{Global.Config.ProInf.ProjNum}-D05-00X 耐张串补偿距离调整表.dwg已导出到桌面上！");
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"导出出错：{ex.Message}");
                }

                Program.UpdateLoginCount("生成耐张串调长表");//生成耐张串调长表计数
                progressForm.Close();
                keepExcelOpen = true; // 标记保留Excel
                xlApp.Visible = true;
                xlApp.DisplayAlerts = true; // 恢复Excel默认配置
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导出出错：{ex.Message}");
            }
            finally
            {
                // 1. 恢复Excel配置（必加）
                if (xlApp != null) { try { xlApp.DisplayAlerts = true; } catch { } }

                // 2. 关闭工作簿+释放（核心）
                // finally块里修改：
                if (xlWorkBook != null && !keepExcelOpen) // 仅非保留场景关闭
                {
                    try { xlWorkBook.Close(false); }
                    catch { }
                    ExcelHelper.ReleaseObject(xlWorkBook);
                }
                if (xlApp != null && !keepExcelOpen) // 仅非保留场景退出
                {
                    try { xlApp.Quit(); }
                    catch { }
                    ExcelHelper.ReleaseObject(xlApp);
                }

                // 2. 按逆序释放所有COM对象（子→父），确保无遗漏
                ExcelHelper.ReleaseObject(lastSheet);    // 释放工作表
                ExcelHelper.ReleaseObject(xlWorkSheet);    // 释放工作表
                ExcelHelper.ReleaseObject(xlWorkSheets);   // 释放工作表集合（新增）
                ExcelHelper.ReleaseObject(xlWorkBook);     // 释放工作簿
                ExcelHelper.ReleaseObject(xlApp);          // 释放Excel应用

                // 3. 强制垃圾回收，彻底清理COM对象
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }
        
        public static List<object[]> ConvertHardwareAdj(object[,] hardwareAdj)
        {
            if (hardwareAdj == null)
                throw new ArgumentNullException(nameof(hardwareAdj));

            int n = hardwareAdj.GetLength(0);
            var adj = new List<object[]>();

            for (int row = 0; row < n; row++)
            {
                // 获取原始行数据
                object col0 = hardwareAdj[row, 0];       // 第0列数据
                object col2 = hardwareAdj[row, 2];       // 第2列数据
                object col3 = hardwareAdj[row, 3];       // 第3列数据
                object col4 = hardwareAdj[row, 4];       // 第4列数据
                object[] arr5 = ConvertIntArrayToObjectArray(hardwareAdj[row, 5] as int[]);// 处理第5列（int[]类型）
                object[] arr6 = ConvertIntArrayToObjectArray(hardwareAdj[row, 6] as int[]);// 处理第6列（int[]类型）                
                object[] arr7 = ConvertIntArrayToObjectArray(hardwareAdj[row, 7] as int[]);// 处理第7列（int[]类型）

                // 验证数组类型
                if (arr5 == null)
                    arr5 = Array.Empty<object>();
                if (arr6 == null)
                    arr6 = Array.Empty<object>(); 
                if (arr7 == null)
                    arr7 = Array.Empty<object>(); 

                // 第一行：col0 + col2 + arr5元素
                int firstRowLength = 2 + arr5.Length;
                object[] firstRow = new object[firstRowLength];
                firstRow[0] = col0;
                firstRow[1] = col2;
                Array.Copy(arr5, 0, firstRow, 2, arr5.Length);
                adj.Add(firstRow);

                // 第二行：col0 + col3 + arr6元素
                int secondRowLength = 2 + arr6.Length;
                object[] secondRow = new object[secondRowLength];

                secondRow[1] = col3;
                Array.Copy(arr6, 0, secondRow, 2, arr6.Length);
                adj.Add(secondRow);

                // 第三行：col0 + col4 + arr7元素（注意：原需求第3行使用第5列数组）
                int thirdRowLength = 2 + arr7.Length;
                object[] thirdRow = new object[thirdRowLength];

                thirdRow[1] = col4;
                Array.Copy(arr7, 0, thirdRow, 2, arr7.Length);
                adj.Add(thirdRow);
            }

            return adj;
        }
        private static object[] ConvertIntArrayToObjectArray(int[] intArray)
        {
            if (intArray == null)
            {
                // 原始数组为null时，返回包含一个空字符串的数组
                return new object[] { "" };
            }

            // 将int数组元素转为object数组（int值直接装箱为object）
            object[] objectArray = new object[intArray.Length];
            for (int i = 0; i < intArray.Length; i++)
            {
                objectArray[i] = intArray[i]; // int自动装箱为object
            }
            return objectArray;
        }
        public static object[,] ConvertToListWithPadding(List<object[]> sourceList)
        {
            if (sourceList == null || sourceList.Count == 0)
                throw new ArgumentException("源列表不能为空或无数据");

            // 1. 计算最大列数
            int maxColumnCount = sourceList.Max(row => row?.Length ?? 0);

            // 2. 初始化二维数组（行数=列表行数，列数=最大列数）
            int rowCount = sourceList.Count;
            object[,] resultArray = new object[rowCount, maxColumnCount];

            // 3. 填充数据（不足的列补充空字符串""）
            for (int i = 0; i < rowCount; i++)
            {
                object[] currentRow = sourceList[i];
                for (int j = 0; j < maxColumnCount; j++)
                {
                    // 如果当前行的列数足够，则取对应值；否则补空字符串
                    resultArray[i, j] = (j < currentRow?.Length) ? currentRow[j] : "";
                }
            }

            return resultArray;
        }
        /// <summary>
        /// 为一个n行8列的二维数组str1。其第2、3、4列为调长金具型号，找到调长金具的调长尺寸，并形成一个一维数组，存入第5、6、7列。
        /// </summary>
        /// <param name="str1">包含金具串型、挂点数、P板、PT板、DB板型号的二维数组，包含</param>
        /// <param name="rowIndex">第多少行</param>
        /// <param name="inputColIndex">想查询的调长金具所在的列</param>
        /// <param name="targetColIndex">将查询的调长金具的调长值形成一维数组，并放在第targetColIndex列</param>
        private void ProcessHardwareAdj(object[,] str1, int rowIndex, int inputColIndex, int targetColIndex)
        {
            // 检查输入值是否有效
            var inputValue = str1[rowIndex, inputColIndex];
            string modelValue = inputValue?.ToString()?.Trim() ?? string.Empty;
            if (string.IsNullOrEmpty(modelValue))
                return;

            // 核心防注入：参数化SQL，用@Model占位符替代字符串拼接
            string query = "SELECT AdjustmentsNum, adj1, adj2, adj3, adj4, adj5, adj6, adj7, adj8, adj9, adj10, adj11, adj12, adj13 FROM hardware_adjlength WHERE Model = @Model";
            // 构造MySQL参数，显式指定字符类型，匹配数据库Model字段
            var parameters = new List<MySqlParameter> {new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = modelValue }};

            // 执行参数化查询，传递参数数组
            HardwAdj hardwareAdj = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwAdj>();
            if (hardwareAdj == null)
                return;

            // 构建调长数组（处理adj1到adj13）—— 原有逻辑完全保留
            int n = hardwareAdj.AdjustmentsNum;
            int[] arr = new int[n];
            for (int j = 0; j < n; j++)
            {
                // 根据索引获取对应的adj属性值（j从0开始对应adj1，j=1对应adj2...）
                var adjValue = GetAdjValue(hardwareAdj, j + 1);
                if (adjValue.HasValue)
                    arr[j] = adjValue.Value;
            }

            // 赋值到目标列 —— 原有逻辑完全保留
            str1[rowIndex, targetColIndex] = arr;
        }
        private int? GetAdjValue(HardwAdj adj, int index)
        {
            switch (index)
            {
                case 1: return adj.adj1;
                case 2: return adj.adj2;
                case 3: return adj.adj3;
                case 4: return adj.adj4;
                case 5: return adj.adj5;
                case 6: return adj.adj6;
                case 7: return adj.adj7;
                case 8: return adj.adj8;
                case 9: return adj.adj9;
                case 10: return adj.adj10;
                case 11: return adj.adj11;
                case 12: return adj.adj12;
                case 13: return adj.adj13;
                default: return null; // 超过13的索引返回null（避免越界）
            }
        }
        private void Stringadjustment_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中
        {
            // 弹出确认对话框
            DialogResult result = MessageBox.Show("退出前是否保存“耐张串调长用工程数据”表和“杆塔挂点数据”表的数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            switch (result)
            {
                case DialogResult.Yes:
                    // 执行保存操作
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_ProjData, "stringadjustment_projdata", Global.LocalConnectionString);
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_HangingData, "stringadjustment_hangingdata", Global.LocalConnectionString);
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_MidData, "stringadjustment_middata", Global.LocalConnectionString);
                    MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
                case DialogResult.Cancel:
                    // 取消关闭操作
                    e.Cancel = true;
                    return;
            }
        }

        private void 导入工程数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            importProjData();
        }
        private void importProjData()
        {
            string sheetName = "耐张串调长用工程数据";//导入的表名称
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, ProjDataHead, DG_ProjData);

            if (!importSuccess)
            {
                return;
            }

            tabControl1.SelectedTab = tabPage1;//切换到第1个选项卡

            foreach (DataGridViewColumn column in DG_ProjData.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }

            bool isDataValid = CheckProjData();// 这里添加检查逻辑
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }

        private void 检查工程数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckProjData();// 这里添加检查逻辑
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
            Remark00.Visible = true; 
        }

        private void 导出工程数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("耐张串调长用工程数据", DG_ProjData);
        }
        private void 计算理论调长值ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            int lastrowP = DG_ProjData.Rows.Count;//确定ProjData的行数
            int lastrowH = DG_ProjData.Rows.Count;//确定ProjData的行数
            //调用表中数据，调用数据库中的数据，计算调长值后，将相关内容存入数组中。
            if (lastrowP == 0)
            {
                MessageBox.Show($"耐张串调长用工程数据为空，请导入耐张串调长用工程数据后再进行计算。");
                return;
            }
            if (lastrowH == 0)
            {
                MessageBox.Show($"耐张串调长用挂点数据为空，请导入耐张串调长用挂点数据后再进行计算。");
                return;
            }
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_ProjData, "stringadjustment_projdata", Global.LocalConnectionString);//接下来要在本地数据库中查询数据，所以这里需将数据导入到本地数据库中
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_HangingData, "stringadjustment_hangingdata", Global.LocalConnectionString);//接下来要在本地数据库中查询数据，所以这里需将数据导入到本地数据库中

            ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
            progressForm.Show();
            //StrAdj_hangingdata strAdj_hangingdata = Global.dbProject.GetDataTable(query, null).ToSingleModel<StrAdj_hangingdata>();

            int totalRows = 0;
            for (int i = 0; i < lastrowP; i++)
            {
                // 关键：DataGridView单元格值空值兜底，避免null.ToString()报空引用异常
                var cellValue = DG_ProjData.Rows[i].Cells[1].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue.ToString().Trim()))
                {
                    continue; // 空值直接跳过，避免无效处理
                }
                string towerDesignModel = cellValue.ToString().Trim();
                string TowerModuleType = towerDesignModel;
                int lastHyphenIndex = towerDesignModel.LastIndexOf('-');
                if (lastHyphenIndex != -1)
                {
                    TowerModuleType = towerDesignModel.Substring(0, lastHyphenIndex);
                }
                // 核心防注入：Access参数化SQL，用?作为占位符（去掉所有拼接，这是关键！）
                string query = "SELECT * FROM stringadjustment_hangingdata WHERE TowerModuleType = ?";
                // 调用方法：传参数化SQL+连接串+截取后的TowerModuleType，方法内参数化生效
                int nullCount = CountNullFields(query, Global.LocalConnectionString, TowerModuleType);
                int hangA;
                if (nullCount > 15)//没有查到参数，也要留一行
                    hangA = 1;
                else
                    hangA = 6 - nullCount / 3; 
                totalRows += hangA; // 累加每行Arr1的行数，得到总行数
            }
            // 第二步：创建最终的拼接数组（总行列数：totalRows行，9列）
            object[,] resultArr = new object[totalRows, 9];
            int currentRow = 0; // 记录当前填充到resultArr的行索引
            int hangingPoint = 0;
            for (int i = 0; i < lastrowP; i++)
            {
                int progress = Math.Min(100, Math.Max(0, 100 * i / (lastrowP)));
                progressForm.Text = $"正在处理数据，请稍等……已完成{progress}%";
                progressForm.UpdateProgress(progress);//进度条启动更新

                var cellValue = DG_ProjData.Rows[i].Cells[1].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue.ToString().Trim()))
                {
                    // 若单元格为空，可根据业务选择continue跳过/或给默认值，这里推荐跳过无效行
                    continue;
                }
                string towerDesignModel = cellValue.ToString().Trim();
                string TowerModuleType= towerDesignModel;
                int lastHyphenIndex = towerDesignModel.LastIndexOf('-');// 找到最后一个"-"的位置
                if (lastHyphenIndex != -1)// 如果截取前缀部分（去掉最后一个"-"及其右边的内容）
                { TowerModuleType = towerDesignModel.Substring(0, lastHyphenIndex); }

                string query = "SELECT * FROM stringadjustment_hangingdata WHERE TowerModuleType = ?";
                int nullCount = CountNullFields(query, Global.LocalConnectionString, TowerModuleType);
                int hangA;
                bool jud = false;
                if (nullCount > 15)
                { 
                    hangA = 1;
                    jud= true;//当nullCount大于15时，说明没查到参数，将jud设为true
                }
                else
                { hangA = 6 - nullCount / 3; }
                object[,] Arr1 = new object[hangA, 9];

                for (int j = 0; j < hangA; j++)
                {
                    if (j == 0)
                    { 
                        Arr1[j, 0] = DG_ProjData.Rows[i].Cells[0].Value.ToString();//杆塔编号
                        Arr1[j, 1] = DG_ProjData.Rows[i].Cells[1].Value.ToString();//塔型
                        Arr1[j, 2] = DG_ProjData.Rows[i].Cells[2].Value.ToString();//转角度数
                        Arr1[j, 3] = DG_ProjData.Rows[i].Cells[3].Value.ToString();//导线挂点位置，后侧还是前侧     
                    }                                   
                    Arr1[j, 8] = DG_ProjData.Rows[i].Cells[4].Value.ToString();
                    if (jud == false)//查到了数据
                    {
                        for (int k = 0; k < hangA; k++)
                        {
                            if(k == j)
                            {
                                List<object> hangingP = GetColumnDataFromAccess(query, Global.LocalConnectionString, TowerModuleType, 3 * k + 3);
                                List<object> hangingS = GetColumnDataFromAccess(query, Global.LocalConnectionString, TowerModuleType, 3 * k + 4);
                                List<object> hangingL = GetColumnDataFromAccess(query, Global.LocalConnectionString, TowerModuleType, 3 * k + 5);
                                Arr1[j, 4] = $"挂点{k+1}_" + hangingP[0];
                                double theta = Convert.ToDouble(DG_ProjData.Rows[i].Cells[2].Value.ToString());
                                double S = Convert.ToDouble(hangingS[0]);
                                double L = Convert.ToDouble(hangingL[0]);
                                Arr1[j, 5] = S;
                                Arr1[j, 6] = L;
                                double dOut, dIn;
                                Calculated(theta, L, S, out dOut, out dIn);
                                string str = Arr1[j, 4].ToString();
                                if (str.Contains("外"))
                                { Arr1[j, 7] = dOut; }
                                else
                                { Arr1[j, 7] = dIn; }
                            }
                        }
                    }
                }
                // 将当前Arr1的所有行拼接到resultArr中
                for (int j = 0; j < hangA; j++)
                {
                    for (int col = 0; col < 9; col++) // 遍历9列
                    {
                        resultArr[currentRow, col] = Arr1[j, col];
                    }
                    currentRow++; // 移动到下一行准备填充
                }
                hangingPoint += hangA;
            }
            DataGridViewHelper.ShowDataArrInGridView(resultArr, DG_MidData);//将二维数组显示在DataGridView中
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_MidData, "stringadjustment_middata", Global.LocalConnectionString);//将DataGridView中的数据插入到Access数据库中

            progressForm.Close();
            MessageBox.Show("计算完毕，1.如存在进出构架、分支、水平变垂直等特殊档，请导出该表并添加单元格行数，为某塔的每相添加不同的调长长度后导入。");
            Remark00.Visible = true;
            tabControl1.SelectedTab = tabPage3;//切换到第1个选项卡
        }

        // 定义求L的方法，参数为角度杆塔转角角度:θ、角度α、长度S
        public static void Calculated(double theta, double L, double S,out double d_out, out double d_in)
        {
            double alpha = Math.Acos( L/S)*(180/Math.PI);
            double angleInRadians_out = Math.PI * ((180 - theta) / 2 - alpha) / 180;
            double angleInRadians_in = Math.PI * ((180 - theta) / 2 + alpha) / 180;
            d_out = Math.Round(S * Math.Cos(angleInRadians_out),0);
            d_in = Math.Round(S * Math.Cos(angleInRadians_in), 0);
        }
        private void 导入理论调长值ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string sheetName = "耐张串理论调长值";
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, MidDataHead, DG_MidData);
            if (!importSuccess)
            {
                return;
            }
            bool isDataValid = CheckMidData();// 添加检查逻辑
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }
        private void 检查理论调长值ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckMidData();// 添加检查逻辑
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
            Remark00.Visible = true;
        }

        private void 导出理论调长值ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("耐张串理论调长值", DG_MidData);
        }

        private void 导入杆塔数据表ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            importTowerHData();
        }
        private void importTowerHData()
        {
            string sheetName = "耐张串调长用杆塔挂点数据";
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, HangingDataHead, DG_HangingData);
            if (!importSuccess)
            {
                return;
            }
            tabControl1.SelectedTab = tabPage2;//切换到第1个选项卡
            bool isDataValid = CheckHangingData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }
        private void 检查杆塔数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckHangingData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
            Remark00.Visible = true;
        }

        private void 导出杆塔数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("耐张串调长用杆塔挂点数据", DG_HangingData);
        }

        /// <summary>
        /// 处理字符串数组，移除重复项
        /// </summary>
        /// <param name="sourceArray"></param>
        /// <returns></returns>
        public static string[] ProcessArray(string[] sourceArray)
        {
            // 验证输入
            if (sourceArray == null)
                throw new ArgumentNullException(nameof(sourceArray), "源数组不能为null");

            HashSet<string> uniqueSet = new HashSet<string>();

            foreach (string item in sourceArray)
            {
                // 处理null或空字符串
                if (string.IsNullOrEmpty(item))
                {
                    uniqueSet.Add(item);
                    continue;
                }

                // 找到最后一个'-'的位置
                int lastHyphenIndex = item.LastIndexOf('-');

                // 截取处理后的字符串
                string processed = lastHyphenIndex >= 0 ? item.Substring(0, lastHyphenIndex) : item;

                uniqueSet.Add(processed);
            }

            return uniqueSet.ToArray();
        }
        public static string[,] ConvertToHangingArray(string[] sourceArray)
        {
            // 验证输入数组是否为null
            if (sourceArray == null)
            {
                return new string[0, 1];
            }

            // 统计有效元素数量（非null且非空字符串）
            int validCount = 0;
            foreach (string item in sourceArray)
            {
                if (!string.IsNullOrEmpty(item))
                {
                    validCount++;
                }
            }

            // 创建结果二维数组
            string[,] resultArray = new string[validCount, 1];

            // 填充有效元素
            int resultIndex = 0;
            foreach (string item in sourceArray)
            {
                if (!string.IsNullOrEmpty(item))
                {
                    resultArray[resultIndex, 0] = item;
                    resultIndex++;
                }
            }

            return resultArray;
        }

        /// <summary>
        /// 查询的数据有几个空字段
        /// </summary>
        /// <param name="connectionString"></param>
        /// <param name="towerModuleType"></param>
        /// <returns></returns>
        public int CountNullFields(string query, string connectionString, string paramValue)
        {
            int nullFieldCount = 0;
            // 构建查询语句（建议使用参数化查询，避免SQL注入）
            using (OleDbConnection connection = new OleDbConnection(connectionString))
            {
                using (OleDbCommand command = new OleDbCommand(query, connection))
                {
                    // 添加参数，避免SQL注入（Access使用?作为参数占位符，按顺序匹配）
                    command.Parameters.AddWithValue("@TowerModuleType", paramValue);
                    try
                    {
                        connection.Open();
                        using (OleDbDataReader reader = command.ExecuteReader())
                        {
                            // 检查是否有数据
                            if (reader.Read()) // 读取第一条记录
                            {
                                // 遍历所有字段
                                for (int i = 0; i < reader.FieldCount; i++)
                                {
                                    // 判断字段是否为空（DBNull表示数据库中的空值）
                                    if (reader.IsDBNull(i))
                                    {
                                        nullFieldCount ++;
                                    }
                                }
                            }
                            else
                            {
                                nullFieldCount = 18;//查询结果为空，则返回18，表示所有字段都为空
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("查询出错：" + ex.Message);
                    }
                }
            }

            return nullFieldCount;
        }
        /// <summary>
        /// 获取access数据库第k列的数据
        /// </summary>
        /// <param name="connectionString"></param>
        /// <param name="towerModuleType"></param>
        /// <param name="k"></param>
        /// <returns></returns>
        public List<object> GetColumnDataFromAccess(string query, string connectionString, string towerModuleType, int k)
        {
            List<object> columnData = new List<object>(); // 存储第k列的所有数据

            try
            {
                // 构建参数化查询语句（避免SQL注入）
                using (OleDbConnection conn = new OleDbConnection(connectionString))
                {
                    conn.Open();
                    using (OleDbCommand cmd = new OleDbCommand(query, conn))
                    {
                        // 添加查询参数（Access支持参数化查询，防止注入）
                        cmd.Parameters.AddWithValue("@TowerModuleType", towerModuleType);
                        using (OleDbDataReader reader = cmd.ExecuteReader())
                        {
                            // 检查查询结果是否存在
                            if (!reader.HasRows)
                            {
                                Console.WriteLine($"未找到TowerModuleType为 '{towerModuleType}' 的数据");
                                return null;
                            }

                            // 检查目标列索引是否合法（避免超出表的实际列数）
                            if (k < 0 || k >= reader.FieldCount)
                            {
                                throw new ArgumentOutOfRangeException($"列索引k={k}超出范围，表实际列数为{reader.FieldCount}");
                            }

                            // 读取每行的第k列数据并添加到列表
                            while (reader.Read())
                            {
                                // 处理数据库空值（DBNull），可根据需要转换为null或空字符串
                                object value = reader.IsDBNull(k) ? null : reader.GetValue(k);
                                columnData.Add(value);
                            }
                        }
                    }
                }

                return columnData;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"查询失败：{ex.Message}");
                return null;
            }
        }
/// <summary>
/// 根据输入的D、step、arr_DB、arr_PT、arr_P、arr_W，找到最接近的sumW和sumN的差值
/// </summary>
/// <param name="D"></param>
/// <param name="step"></param>
/// <param name="arr_DB"></param>
/// <param name="arr_PT"></param>
/// <param name="arr_P"></param>
/// <param name="arr_W"></param>
/// <returns></returns>
        public int[] FindSumPairsMostOut(int D, int step, int[] arr_DB, int[] arr_PT, int[] arr_P, int[] arr_W)
        {
            // 处理null数组：替换为仅含0的数组（不参与计算，且无需循环）
            // 注：若业务中“不参与”表示忽略（即值为0），此处理等价
            int[] dbArray = arr_DB ?? new[] { 0 };
            int[] ptArray = arr_PT ?? new[] { 0 };
            int[] pArray = arr_P ?? new[] { 0 };

            // 标记哪些数组是原始null（用于后续判断是否参与计算）
            bool isDBnull = arr_DB == null;
            bool isPTnull = arr_PT == null;
            bool isPnull = arr_P == null;

            int currentStep = step;

            while (true)
            {
                // 循环sumW的组合（按DB→PT→P顺序，null数组仅循环一次0）
                foreach (int dbW in dbArray)
                {
                    foreach (int ptW in ptArray)
                    {
                        foreach (int pW in pArray)
                        {
                            // 计算sumW：仅非null数组的变量参与求和
                            int sumW = (isDBnull ? 0 : dbW) + (isPTnull ? 0 : ptW) + (isPnull ? 0 : pW);
                            int sumN = arr_W[0] + arr_W[1] + arr_W[2];

                            // 计算差值并检查条件
                            int diff = (sumW - sumN) - D;
                            int absDiff = Math.Abs(diff);

                            if (absDiff <= currentStep)
                            {
                                // 构造结果：null数组对应的变量值用0占位（或按需求调整）
                                return new int[] { isDBnull ? 0 : dbW, isPTnull ? 0 : ptW, isPnull ? 0 : pW, diff };
                            }
                        }
                    }
                }
                if (currentStep >= 16)
                {
                    return null; // 或返回一个特定标识数组，表示未找到结果
                }
                // 当前step未找到且未达10，翻倍继续
                currentStep *= 2;

                // （可选）添加最大step限制
                if (currentStep > 1000)
                    throw new InvalidOperationException("step过大，未找到符合条件的组合");
            }
        }
        public int[] FindSumPairs(int D, int step, int[] arr_DB, int[] arr_PT, int[] arr_P)
        {
            // 处理null数组：替换为仅含0的数组
            int[] dbArray = arr_DB ?? new[] { 0 };
            int[] ptArray = arr_PT ?? new[] { 0 };
            int[] pArray = arr_P ?? new[] { 0 };

            // 标记原始null数组（用于判断是否参与计算）
            bool isDBnull = arr_DB == null;
            bool isPTnull = arr_PT == null;
            bool isPnull = arr_P == null;

            // 拆分DB数组为中间部分（忽略两头）和全量部分
            int[] dbMiddle = dbArray.Length > 2
                ? dbArray.Skip(1).Take(dbArray.Length - 2).ToArray()
                : Array.Empty<int>();

            int currentStep = step;

            while (true)
            {
                // 第一阶段：DB用中间元素，PT和P用全量
                int[] result = CheckCombinations(
                    dbSource: dbMiddle.Length > 0 ? dbMiddle : dbArray,
                    ptSource: ptArray,
                    pSource: pArray,
                    currentStep: currentStep,
                    D: D,
                    isDBnull: isDBnull,
                    isPTnull: isPTnull,
                    isPnull: isPnull
                );

                // 第一阶段找到结果，直接返回
                if (result != null)
                    return result;

                // 第二阶段：所有数组用全量
                result = CheckCombinations(
                    dbSource: dbArray,
                    ptSource: ptArray,
                    pSource: pArray,
                    currentStep: currentStep,
                    D: D,
                    isDBnull: isDBnull,
                    isPTnull: isPTnull,
                    isPnull: isPnull
                );

                // 第二阶段找到结果，直接返回
                if (result != null)
                    return result;

                // 检查step上限
                if (currentStep >= 16)
                    return null;

                // 扩大step继续查找
                currentStep *= 2;
                if (currentStep > 1000)
                    throw new InvalidOperationException("step过大，未找到符合条件的组合");
            }
        }

        // 辅助方法：返回找到的结果数组，未找到则返回null
        private int[] CheckCombinations(
            int[] dbSource,
            int[] ptSource,
            int[] pSource,
            int currentStep,
            int D,
            bool isDBnull,
            bool isPTnull,
            bool isPnull)
        {
            foreach (int dbN in dbSource)
            {
                foreach (int ptN in ptSource)
                {
                    foreach (int pN in pSource)
                    {
                        int sumN = (isDBnull ? 0 : dbN) + (isPTnull ? 0 : ptN) + (isPnull ? 0 : pN);

                        foreach (int dbW in dbSource)
                        {
                            foreach (int ptW in ptSource)
                            {
                                foreach (int pW in pSource)
                                {
                                    int sumW = (isDBnull ? 0 : dbW) + (isPTnull ? 0 : ptW) + (isPnull ? 0 : pW);

                                    int diff = (sumW - sumN) - D;
                                    int absDiff = Math.Abs(diff);

                                    if (absDiff <= currentStep)
                                    {
                                        // 找到符合条件的组合，直接返回结果数组
                                        return new int[] {
                                    isDBnull ? 0 : dbN,
                                    isPTnull ? 0 : ptN,
                                    isPnull ? 0 : pN,
                                    isDBnull ? 0 : dbW,
                                    isPTnull ? 0 : ptW,
                                    isPnull ? 0 : pW,
                                    diff
                                };
                                    }
                                }
                            }
                        }
                    }
                }
            }
            // 未找到符合条件的组合
            return null;
        }
        /// <summary>
        /// 移除二维数组的第一行
        /// </summary>
        /// <param name="original">源二维数组</param>
        /// <returns></returns>
        public static object[,] RemoveFirstRow(object[,] original)
        {
            if (original == null || original.GetLength(0) <= 1)
                return original == null ? null : new object[0, original.GetLength(1)];

            int rows = original.GetLength(0), cols = original.GetLength(1);
            var result = new object[rows - 1, cols];
            for (int i = 1; i < rows; i++)
                for (int j = 0; j < cols; j++)
                    result[i - 1, j] = original[i, j];
            return result;
        }
        /// <summary>
        /// 合并EXCEL单元格,从哪一行开始合并、到哪一行结束，合并哪一列
        /// </summary>
        /// <param name="xlWorkSheet"></param>
        /// <param name="startRow">开始行</param>
        /// <param name="lastrowMD">结束行</param>
        /// <param name="col">合并哪一列</param>
        private static void ExcelMerge(Excel.Worksheet xlWorkSheet, int startRow, int lastrowMD, int col)
        {
            Excel.Range cellRange = null;    // 单个单元格Range
            Excel.Range mergeRange = null;   // 合并用的Range
            object startValue = null;
            object nextValue = null;

            try
            {
                while (startRow <= lastrowMD) // 确保起始行不超过总行数
                {
                    // ************************** 关键修改：使用try-finally释放单个单元格COM对象 **************************
                    try
                    {
                        cellRange = xlWorkSheet.Cells[startRow, col];
                        startValue = cellRange.Value;
                    }
                    finally
                    {
                        ExcelHelper.ReleaseObject(cellRange); // 释放单个单元格对象
                        cellRange = null;
                    }

                    if (startValue == null)
                    {
                        startRow++;
                        continue;
                    }

                    int endRow = startRow; // 初始化结束行为起始行

                    // 向下查找，直到遇到非空且不同的值
                    while (endRow + 1 <= lastrowMD) // 下一行不超过总行数
                    {
                        // ************************** 关键修改：释放下一行单元格COM对象 **************************
                        try
                        {
                            cellRange = xlWorkSheet.Cells[endRow + 1, col];
                            nextValue = cellRange.Value;
                        }
                        finally
                        {
                            ExcelHelper.ReleaseObject(cellRange);
                            cellRange = null;
                        }

                        // 若下一行是空值 或 与起始行值相同，则继续扩大范围
                        if (MathLibrary.IsNullOrEmpty(nextValue) || nextValue.ToString() == startValue.ToString())
                        {
                            endRow++;
                        }
                        else
                        {
                            break; // 遇到不同的非空值，停止查找
                        }
                    }

                    // 合并从startRow到endRow的第一列单元格（如果行数大于1才需要合并）
                    if (endRow > startRow)
                    {
                        // ************************** 关键修改：使用封装的MergeCells方法并释放对象 **************************
                        ExcelHelper.MergeCells(xlWorkSheet, startRow, col, endRow - startRow + 1, 1);
                    }

                    // 从下一个不同值的行开始继续处理
                    startRow = endRow + 1;
                }
            }
            catch (Exception ex)
            {
                // 可选：添加异常日志
                Console.WriteLine($"Excel合并单元格出错：{ex.Message}");
            }
            finally
            {
                // 最终兜底释放所有可能未释放的对象
                ExcelHelper.ReleaseObject(cellRange);
                ExcelHelper.ReleaseObject(mergeRange);
            }
        }

        private void 耐张串SL值示意图ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 固定文件名
            string targetFileName = "耐张塔导线耐张串挂点SL值示意图1.pdf";
            try
            {
                // 1. 从 MySQL 读取二进制 PDF
                byte[] pdfBytes = null;
                using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    conn.Open();
                    string sql = "SELECT binary_data FROM files_tu WHERE file_name = @fileName";
                    using (MySqlCommand cmd = new MySqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@fileName", targetFileName);
                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // 先获取字段索引 → 再判断是否为空 → 再读取二进制（修复版）
                                int binaryDataIndex = reader.GetOrdinal("binary_data");
                                if (!reader.IsDBNull(binaryDataIndex))
                                {
                                    pdfBytes = (byte[])reader.GetValue(binaryDataIndex);
                                }
                            }
                        }
                    }
                }

                // 2. 判断是否读到数据
                if (pdfBytes == null || pdfBytes.Length == 0)
                {
                    MessageBox.Show("数据库中未找到：" + targetFileName, "提示");
                    return;
                }

                // 3. 弹出窗口显示 PDF（你原来参考代码里的 PDF 预览窗体）
                Form pdfForm = new Form();
                pdfForm.Text = "耐张塔导线耐张串挂点SL值示意图";
                pdfForm.Size = new Size(900, 650);
                pdfForm.StartPosition = FormStartPosition.CenterParent;
                pdfForm.FormBorderStyle = FormBorderStyle.FixedDialog;
                pdfForm.MaximizeBox = true;
                pdfForm.MinimizeBox = true;

                // 创建PDF显示控件
                PdfViewer pdfViewer = new PdfViewer();
                pdfViewer.Dock = DockStyle.Fill;
                pdfForm.Controls.Add(pdfViewer);

                // 加载二进制PDF流
                MemoryStream ms = new MemoryStream(pdfBytes);
                pdfViewer.Document = PdfDocument.Load(ms);

                // 窗体关闭时释放资源
                pdfForm.FormClosed += (s, ev) =>
                {
                    ms.Dispose();
                    pdfViewer.Document?.Dispose();
                };

                // 显示PDF窗口（模态，最稳定）
                pdfForm.ShowDialog();
            }
            catch (Exception ex)
            {
                MessageBox.Show("加载PDF失败：" + ex.Message, "错误");
            }
        }

        private void 导线挂点命名规则示意图ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 固定文件名
            string targetFileName = "耐张塔导线挂点命名规则示意图1.pdf";
            try
            {
                // 1. 从 MySQL 读取二进制 PDF
                byte[] pdfBytes = null;
                using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    conn.Open();
                    string sql = "SELECT binary_data FROM files_tu WHERE file_name = @fileName";
                    using (MySqlCommand cmd = new MySqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@fileName", targetFileName);
                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // 先获取字段索引 → 再判断是否为空 → 再读取二进制（修复版）
                                int binaryDataIndex = reader.GetOrdinal("binary_data");
                                if (!reader.IsDBNull(binaryDataIndex))
                                {
                                    pdfBytes = (byte[])reader.GetValue(binaryDataIndex);
                                }
                            }
                        }
                    }
                }

                // 2. 判断是否读到数据
                if (pdfBytes == null || pdfBytes.Length == 0)
                {
                    MessageBox.Show("数据库中未找到：" + targetFileName, "提示");
                    return;
                }

                // 3. 弹出窗口显示 PDF（你原来参考代码里的 PDF 预览窗体）
                Form pdfForm = new Form();
                pdfForm.Text = "耐张塔导线挂点命名规则示意图";
                pdfForm.Size = new Size(900, 650);
                pdfForm.StartPosition = FormStartPosition.CenterParent;
                pdfForm.FormBorderStyle = FormBorderStyle.FixedDialog;
                pdfForm.MaximizeBox = true;
                pdfForm.MinimizeBox = true;

                // 创建PDF显示控件
                PdfViewer pdfViewer = new PdfViewer();
                pdfViewer.Dock = DockStyle.Fill;
                pdfForm.Controls.Add(pdfViewer);

                // 加载二进制PDF流
                MemoryStream ms = new MemoryStream(pdfBytes);
                pdfViewer.Document = PdfDocument.Load(ms);

                // 窗体关闭时释放资源
                pdfForm.FormClosed += (s, ev) =>
                {
                    ms.Dispose();
                    pdfViewer.Document?.Dispose();
                };

                // 显示PDF窗口（模态，最稳定）
                pdfForm.ShowDialog();
            }
            catch (Exception ex)
            {
                MessageBox.Show("加载PDF失败：" + ex.Message, "错误");
            }
        }

        private void 操作流程ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "操作流程";
            string lblProcess =
                $"1.第1步需向界面中【耐张串调长用工程数据】表导入“耐张串调长用工程数据”，格式为“.xls”“.xlsx”或“.xlsm”，其中需有名为“耐张串调长用工程数据”的工作表，且表头行必须与界面中【耐张串调长用工程数据】表头行完全一致。" +
                $"\r\n" +
                $"\r\n2.“耐张串调长用工程数据”文件可在菜单上【第1步 生成工程数据表】用含有“本工程杆塔明细表”的excel生成，生成后请注意部分列需手动补充数据。" +
                $"\r\n" +
                $"\r\n3.如无“本工程杆塔明细表”，可在【第2步 导入工程数据】下拉菜单导出(或右键导出)界面中的“耐张串调长用工程数据”，手动填写后再导入。" +
                $"\r\n" +
                $"\r\n4.“耐张串调长用工程数据”导入成功后程序会自动检查数据格式，表头行变绿则该列无格式错误(但不代表内容没有错误)；表头行变红则该列有错误；表头行不变色则说明未检查该列。" +
                $"\r\n" +
                $"\r\n5.对于档距较大的普通耐张塔，转角度数列填写该塔中心线的转角度即可。" +
                $"\r\n" +
                $"\r\n6.对于构架档、F塔连正常塔等水平布置连接垂直布置的档，可暂不设置转角角度，在【第4步 计算理论调长值】后，导出表格填写每相耐张串的理论调长值d1(该值可CAD作图后手动量取)。";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }
    }

}

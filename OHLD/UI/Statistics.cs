using MySql.Data.MySqlClient;
using OHLD.Common;
using OHLD.Model;
using OHLD.Model.Structure;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;//连接本地access数据库需要使用这个命名空间
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using System.IO;

namespace OHLD.UI
{
    public partial class Statistics : Form
    {

        //表格工具
        private OleExcel excelUtil01 = new OleExcel();
        public static List<string> StatisticsHead = new List<string> 
        { 
            "杆塔编号", "塔型(直1耐2)", "杆塔型式", "档距m","参考线长m","导线型号", "导线分裂数", "导线相数", "普通地线型号" ,"普通地线根数",
            "气象区","地形","接地型式", "导线绝缘子串1", "导线绝缘子串1数量","导线串1绝缘子材质", "导线串1绝缘子型号" ,"导线串1每肢绝缘子片数", "导线串1重锤片数","导线绝缘子串2",
            "导线绝缘子串2数量","导线串2绝缘子材质" ,"导线串2绝缘子型号","导线串2每肢绝缘子片数","导线串2重锤片数","地线绝缘子串1", "地线绝缘子串1数量","地线串1绝缘子材质", "地线串1绝缘子型号" ,"地线串1每肢绝缘子片数",
            "地线绝缘子串2","地线绝缘子串2数量","地线串2绝缘子材质" ,"地线串2绝缘子型号", "地线串2每肢绝缘子片数","跳线串1型号","跳线串1数量","跳线串1绝缘子材质","跳线串1绝缘子型号", "跳线串1绝缘子每肢片数",
            "跳线串1重锤片数","跳线串2型号","跳线串2数量","跳线串2绝缘子材质","跳线串2绝缘子型号", "跳线串2绝缘子每肢片数","跳线串2重锤片数","导线间隔棒数","后导每相防振锤数","前导每相防振锤数","后地每相防振锤数",
            "前地每相防振锤数"
        };
        public int col_StatisticsHead = StatisticsHead.Count;
        public static List<string> GTMXBHeader = new List<string> 
        {
            "杆塔编号", "塔位里程m", "塔位高程m", "杆塔型式", "杆塔呼高m", "桩号", "档距m", "参考线长m", "不含耐张串线长m", "水平档距m",
            "垂直档距m", "施工基面m", "耐张段长度/代表档距m", "转角度数", "接地型式", "导线金具串型", "导线金具串数", "导线绝缘子材质", "导线绝缘子型号", "导线绝缘子每肢片数",
            "跳线金具串型", "跳线金具串数量", "跳线绝缘子材质", "跳线绝缘子型号", "跳线绝缘子每肢片数", "地线金具串型", "地线金具串数量", "地线绝缘子材质", "地线绝缘子型号", "地线绝缘子每肢片数",
            "悬垂串重锤片数", "跳线串重锤片数", "导地线接头", "导线间隔棒数", "导线防振锤数", "地线防振锤数", "交叉跨越物", "气象区", "导线型号", "地线型号",
            "总相数", "转角/度", "转角/分", "转角/秒", "导线安全系数", "地线安全系数","单侧垂直档距m"
        };
        public int col_GTMXBHeader = GTMXBHeader.Count;

        public static List<string> StatisticsDataPrompt = new List<string>
        {
            "本塔编号，不能为空",
            "本塔塔型，只能是1或2",
            "本塔具体型号，不能为空",
            "本塔前侧档距m，只能是≥0的数字",
            "本塔前侧档参考线长m，只能是≥0的数字",
            "本塔前侧档导线型号，只能是数据库中有的导线型号",
            "本塔前侧档导线分裂数，只能是≥0的整数或空",
            "本塔前侧档导线相数，只能是≥0的整数或空",
            "本塔前侧档普通地线型号，只能是数据库中有的导线型号，且本统计程序不统计OPGW",
            "本塔前侧普通地线根数，只能是≥0的整数或空",

            "本塔前侧档气象条件名称",
            "本塔前侧档地形",
            "本塔接地型式",
            "导线串1串型，如本塔为直线塔则代表本塔悬垂串，如本塔为耐张塔则代表本塔后侧耐张串，只能是数据库中有的型号",
            "导线串1数量，只能是≥0的整数或空",
            "导线串1绝缘子材质", 
            "导线串1绝缘子型号" ,
            "导线串1每肢绝缘子片数，只能是≥0的整数或空",
            "每串导线串1的重锤片数，只能是≥0的整数或空",

            "导线串2串型，如本塔为直线塔且有两种不同的悬垂串则代表本塔的另一种悬垂串，如本塔为耐张塔则代表本塔前侧耐张串，只能是数据库中有的型号",
            "导线串2数量，只能是≥0的整数或空",
            "导线串2绝缘子材质",
            "导线串2绝缘子型号" ,
            "导线串2每肢绝缘子片数，只能是≥0的整数或空",
            "每串导线串2的重锤片数，只能是≥0的整数或空",

            "地线串1串型，如本塔为直线塔则代表本塔悬垂串，如本塔为耐张塔则代表本塔后侧耐张串",
            "地线串1数量，只能是数据库中有的型号",
            "地线串1绝缘子材质",
            "地线串1绝缘子型号" ,
            "地线串1每肢绝缘子片数，只能是≥0的整数或空",

            "地线串2串型，如本塔为直线塔且有两种不同的悬垂串则代表本塔的另一种悬垂串，如本塔为耐张塔则代表本塔前侧耐张串",
            "地线串2数量，只能是数据库中有的型号",
            "地线串2绝缘子材质",
            "地线串2绝缘子型号" ,
            "地线串2每肢绝缘子片数，只能是≥0的整数或空",

            "跳线串1串型，如本塔为直线塔则为空，如本塔为耐张塔则代表本塔一种跳线串，只能是数据库中有的型号",
            "跳线串1数量，只能是≥0的整数或空",
            "跳线串1绝缘子材质",
            "跳线串1绝缘子型号" ,
            "跳线串1每肢绝缘子片数，只能是≥0的整数或空",
            "每串跳线串1重锤片数，只能是≥0的整数或空",

            "跳线串2串型，如本塔为直线塔则为空，如本塔为耐张塔且有两种不同的跳线串则填写本单元格，只能是数据库中有的型号",
            "跳线串2数量，只能是≥0的整数或空",
            "跳线串2绝缘子材质",
            "跳线串2绝缘子型号" ,
            "跳线串2每肢绝缘子片数，只能是≥0的整数或空",
            "每串跳线串2重锤片数，只能是≥0的整数或空",

            "本塔前侧档导线间隔棒数，只能是≥0的整数或空,且如第6列“导线分裂数”为1，则这里不允许有数字",
            "本塔后导每根防振锤数，只能是≥0的整数或空",
            "本塔前导每根防振锤数，只能是≥0的整数或空",
            "本塔后地每根防振锤数，只能是≥0的整数或空",
            "本塔前地每根防振锤数，只能是≥0的整数或空"
        };
        public Statistics()
        {
            InitializeComponent();
            DataGridViewHelper.EnableDoubleBuffering(this.DG_Statistics);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.AddRowNumbers(this.DG_Statistics);//datagridview添加行号

            RightClick();// 创建右键菜单
            // 1. 禁用行交替背景色
            DG_Statistics.AlternatingRowsDefaultCellStyle.BackColor = Color.White;           

            this.FormClosing += Statistics_FormClosing;
            DG_Statistics.AllowUserToAddRows = false;
            DG_Statistics.AllowUserToDeleteRows = false;
            //this.DataGridView1.RowHeadersVisible = false;
            //this.DataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        }
        /// <summary>
        /// 合并单元格。形成杆塔明细表那样的错开合并单元格型式
        /// 
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>

        private void Statistics_Load(object sender, EventArgs e)
        {
            this.Text = OverHLDesign.Tablename;//给窗体命名
            DataGridViewHelper.BindColumnTooltips(DG_Statistics, StatisticsDataPrompt);//给DataGridView每一列设置注释提醒

            StartTower.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            EndTower.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读

            TowerCheck01.Checked = true;
            RearStr01.Checked = false;
            FrontStr01.Checked = true;
            FrontStr01.Enabled = false;//无法点击修改，你既然从这个塔开始，默认这个塔前侧的金具当然要算在统计范围内
            Txstr01.Checked = true;
            TowerCheck02.Checked = false;
            RearStr02.Checked = true;
            RearStr02.Enabled = false;//无法点击修改，你既然从这个塔开始，默认这个塔前侧的金具当然要算在统计范围内
            FrontStr02.Checked = false;
            Txstr02.Checked = false;

            // 6 连接本地数据库，填写材料明细表相关参数
            string query01 = "SELECT * FROM statistics_projdata";
            int Col = 52;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query01, StatisticsHead, Col, DG_Statistics);

            // ========== 核心修改1：数据绑定后立即设置格式化 ==========
            // 1. 先设置你需要的列格式（索引5）
            if (DG_Statistics.Columns.Count > 5) // 防止索引越界报错
            {
                DG_Statistics.Columns[5].DefaultCellStyle.Format = "F3";
            }

            // ========== 原有逻辑保留 ==========
            foreach (DataGridViewColumn column in DG_Statistics.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }
            DG_Statistics.Columns[0].Width = 120;// 确保第一列宽度足够显示合并内容
            DG_Statistics.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            StartTower.Items.Clear();
            // 确保DataGridView至少有数据
            if (DG_Statistics.Rows.Count > 1)
            {
                for (int i = 0; i < DG_Statistics.Rows.Count; i++)
                {
                    string cellValue = DG_Statistics.Rows[i].Cells[0].Value.ToString();// 假设第二列的数据是你想要添加到ComboBox的
                                                                                       // 添加到ComboBox
                    StartTower.Items.Add(cellValue);
                    EndTower.Items.Add(cellValue);
                }
                StartTower.Text = StartTower.Items[0].ToString();
                EndTower.Text = EndTower.Items[DG_Statistics.Rows.Count - 1].ToString();
            }

            // ========== 核心修改2：强制刷新（双重保障） ==========
            DG_Statistics.Refresh();
            DG_Statistics.ClearSelection(); // 可选：清除默认选中，不影响格式化
        }
        private void StartTower_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (StartTower.Text != "")
            { EndTower.Text = StartTower.Text; }
        }
        /// <summary>
        /// 用杆塔明细表生成,已考虑释放Com
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void 用杆塔明细表生成ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string sheetNameGTMXB = "本工程杆塔明细表";
            // 1. 先弹出确认-取消提示框
            DialogResult confirmResult = MessageBox.Show(
                $"请准备包含表名为【{sheetNameGTMXB}】的excel文件\r\n并且其中没有名为【工程数据_材料统计用】的工作表\r\n是否继续选择文件？",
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
            Excel.Sheets xlWorkSheets = null;
            string excelFilePath = openFileDialog.FileName;// 获取选中的文件路径
            try
            {
                xlApp = new Excel.Application();
                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                xlWorkSheets = xlWorkBook.Sheets;
                bool judGTMXB = false;//作为是否有本工程杆塔明细表的判断
                bool judProjData = false;//作为是否有工程数据的判断

                // 修正：遍历工作表时收集临时对象，避免泄漏
                List<Excel.Worksheet> tempSheets = new List<Excel.Worksheet>();
                foreach (Excel.Worksheet sheet in xlWorkSheets)
                {
                    tempSheets.Add(sheet);
                    if (sheet.Name == sheetNameGTMXB) { judGTMXB = true; }
                    if (sheet.Name == "工程数据_材料统计用") { judProjData = true; }
                }
                // 释放临时sheet对象
                foreach (var sheet in tempSheets)
                {
                    ExcelHelper.ReleaseObject(sheet);
                }
                tempSheets.Clear();

                // 工作表存在性校验（无修改）
                if (judGTMXB == false)
                {
                    MessageBox.Show($"表里缺少名为【{sheetNameGTMXB}】的工作表，本操作终止");
                    xlApp.Visible = true;
                    return;
                }
                if (judProjData == true)
                {
                    MessageBox.Show("表里已有名为【工程数据_材料统计用】的工作表，本操作终止");
                    xlApp.Visible = true;
                    return;
                }

                xlGTMXB = xlWorkBook.Sheets[sheetNameGTMXB] as Excel.Worksheet;

                int rowGTMXB = 0;//本工程杆塔明细表的行数
                object[,] arrGTMXB;
                (arrGTMXB, rowGTMXB) = ExcelHelper.LoadExcelData(excelFilePath, sheetNameGTMXB, 47);//将本工程杆塔明细表导入二维数组，行数也取出来放到变量rowmxb
                int rowproj = (rowGTMXB - 1) / 2;//杆塔明细表中每个杆塔对应两行数据，再加上表头行，现在工程数据表要每个杆塔对应一行数据，所以减1除以2
                string[] arr = GTMXBHeader.ToArray();
                //比对二维数组的第一行(也就是表头行)与arr数组的每一个元素是不是一致，作为要导入的列是否有问题的判断
                bool jud_TableHead = false;
                for (int i = 1; i <= GTMXBHeader.Count; i++)
                {
                    if (!Convert.ToString(arrGTMXB[1, i]).Contains(arr[i - 1]))
                    {
                        jud_TableHead = true;
                        xlGTMXB.Cells[1, i].Interior.Color = ColorTranslator.ToOle(Color.Red);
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

                xlPPara = (Excel.Worksheet)xlWorkBook.Sheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                xlPPara.Name = "工程数据_材料统计用";//在表格中添加名为"工程数据"的新表
                ExcelHelper.SetRangeValue(xlPPara, 1, 1, 1, StatisticsHead.Count, StatisticsHead.ToArray());//从第1行第1列单元格开始，给其后方的1行、StatisticsHead.Count列单元格赋值二维数组StatisticsHead.ToArray()。
                ExcelHelper.AddCellComment(xlPPara, 1, 10, $"程序:\n仅指普通地线不包括OPGW光缆,暂按{Global.Config.ProInf.ProjGroundwire}取值，请根据实际情况修改");

                ExcelHelper.SetRangeBackColor(xlPPara, "A1:AY1", Color.Yellow);
                ExcelHelper.SetRangeBackColor(xlPPara, "E1:I1", Color.LightGreen);
                ExcelHelper.SetRangeBackColor(xlPPara, "M1:X1", Color.LightGreen);
                ExcelHelper.SetRangeBackColor(xlPPara, "AI1:AT1", Color.LightGreen);
                // 动态范围也完全兼容（拼接字符串即可）
                ExcelHelper.SetRangeBackColor(xlPPara, $"I2:I{rowproj + 1}", Color.Red);//地线根数列用红色字体

                ExcelHelper.SetColumnWidth(xlPPara, "A:AZ", 12);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "E:E", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "H:H", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "M:M", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "P:P", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "S:S", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "V:V", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "AI:AI", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "AL:AL", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "AO:AO", 25);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "AR:AR", 25);//设置列宽

                ExcelHelper.SetHorizontalAlignment(xlPPara, "A1:AZ" + (rowproj + 1), Excel.XlHAlign.xlHAlignCenter);//水平居中
                ExcelHelper.SetBordersLine(xlPPara, $"A1:AZ{rowproj + 1}", Excel.XlLineStyle.xlContinuous);// 设置边框

                object[,] ProjArr = new object[rowproj, StatisticsHead.Count];//工程数据，由杆塔明细表确定行数
                for (int i = 0; i < rowproj; i++)//将杆塔明细表中的数据和导入MXB中的数据处理好后放入ProjArr的二维数组里，然后将这个二维数组直接赋值到excel表，这样快。
                {
                    if (rowproj <= 0) continue;
                    if (i % 10 == 0 || i == rowproj - 1) // 每处理10条数据更新一次进度条，减少UI损耗
                    {
                        int progress = Math.Min(100, Math.Max(0, 100 * i / rowproj));
                        progressForm.Text = $"正在处理excel表格格式，请稍等……已完成{progress}%";
                        progressForm.UpdateProgress(progress);
                    }
                    ProjArr[i, 0] = arrGTMXB[i * 2 + 2, 1]; //杆塔编号arrGTMXB的第1行是表头，第2行是内容
                    if (!MathLibrary.IsNullOrEmpty(Convert.ToString(arrGTMXB[i * 2 + 1, 13])))//按照耐张段，把耐张塔用2表示，直线塔用1表示
                    { ProjArr[i, 1] = 2; }
                    else
                    { ProjArr[i, 1] = 1; }
                    ProjArr[i, 2] = arrGTMXB[i * 2 + 2, 4]; //杆塔型式
                    ProjArr[i, 3] = arrGTMXB[i * 2 + 3, 7];///档距
                    ProjArr[i, 4] = arrGTMXB[i * 2 + 3, 8];///参考线长
                    ProjArr[i, 5] = arrGTMXB[i * 2 + 3, 39];//导线型号
                    ProjArr[i, 6] = Global.Config.ProInf.ProjWire;//导线分裂数
                    ProjArr[i, 7] = arrGTMXB[i * 2 + 3, 41];//导线相数
                    ProjArr[i, 8] = arrGTMXB[i * 2 + 3, 40]; //地线型号
                    ProjArr[i, 9] = 1; //地线根数

                    ProjArr[i, 9] = arrGTMXB[i * 2 + 3, 38]; //气象区
                    //ProjArr[i, 11] = arrGTMXB[i * 2 + 2, 10]; //地形
                    ProjArr[i, 12] = arrGTMXB[i * 2 + 2, 15]; //接地型式

                    ProjArr[i, 13] = arrGTMXB[i * 2 + 2, 16]; //导线绝缘子串1型号
                    ProjArr[i, 14] = arrGTMXB[i * 2 + 2, 17]; //导线绝缘子串1数量
                    ProjArr[i, 15] = arrGTMXB[i * 2 + 2, 18];//导线串1绝缘子类型
                    ProjArr[i, 16] = arrGTMXB[i * 2 + 2, 19];//导线串1绝缘子型号
                    ProjArr[i, 17] = arrGTMXB[i * 2 + 2, 20]; //导线串1绝缘子片数
                        
                    ProjArr[i, 18] = arrGTMXB[i * 2 + 2, 31]; //每只悬垂串重锤片数
                    ProjArr[i, 19] = arrGTMXB[i * 2 + 3, 16];//导线绝缘子串2型号
                    ProjArr[i, 20] = arrGTMXB[i * 2 + 3, 17];//导线绝缘子串2数量
                    ProjArr[i, 21] = arrGTMXB[i * 2 + 3, 18];//导线串2绝缘子类型
                    ProjArr[i, 22] = arrGTMXB[i * 2 + 3, 19];//导线串2绝缘子型号
                    ProjArr[i, 23] = arrGTMXB[i * 2 + 3, 20];//导线串2绝缘子片数
                    ProjArr[i, 24] = arrGTMXB[i * 2 + 3, 31]; //每只悬垂串重锤片数

                    ProjArr[i, 25] = arrGTMXB[i * 2 + 2, 26]; //地线绝缘子串1型号
                    ProjArr[i, 26] = arrGTMXB[i * 2 + 2, 27]; //地线绝缘子串1数量
                    ProjArr[i, 27] = arrGTMXB[i * 2 + 2, 28]; //地线串1绝缘子类型
                    ProjArr[i, 28] = arrGTMXB[i * 2 + 2, 29]; //地线串1绝缘子型号
                    ProjArr[i, 29] = arrGTMXB[i * 2 + 2, 30]; //地线串1绝缘子片数
                    ProjArr[i, 30] = arrGTMXB[i * 2 + 3, 26]; //地线绝缘子串2型号
                    ProjArr[i, 31] = arrGTMXB[i * 2 + 3, 27]; //地线绝缘子串2数量
                    ProjArr[i, 32] = arrGTMXB[i * 2 + 3, 28]; //地线串2绝缘子类型
                    ProjArr[i, 33] = arrGTMXB[i * 2 + 3, 29]; //地线串2绝缘子型号
                    ProjArr[i, 34] = arrGTMXB[i * 2 + 3, 30]; //地线串2绝缘子片数

                    ProjArr[i, 35] = arrGTMXB[i * 2 + 2, 21]; //导线跳线绝缘子串1型号
                    ProjArr[i, 36] = arrGTMXB[i * 2 + 2, 22]; //导线跳线绝缘子串1数量
                    ProjArr[i, 37] = arrGTMXB[i * 2 + 2, 23]; //导线跳线串1绝缘子类型
                    ProjArr[i, 38] = arrGTMXB[i * 2 + 2, 24]; //导线跳线串1绝缘子型号
                    ProjArr[i, 39] = arrGTMXB[i * 2 + 2, 25]; //导线跳线串1绝缘子片数
                    ProjArr[i, 40] = arrGTMXB[i * 2 + 2, 32]; //导线跳线1重锤片数
                    ProjArr[i, 41] = arrGTMXB[i * 2 + 3, 21]; //导线跳线绝缘子串2型号
                    ProjArr[i, 42] = arrGTMXB[i * 2 + 3, 22]; //导线跳线绝缘子串2数量
                    ProjArr[i, 43] = arrGTMXB[i * 2 + 3, 23]; //导线跳线串2绝缘子类型
                    ProjArr[i, 44] = arrGTMXB[i * 2 + 3, 24]; //导线跳线串2绝缘子型号
                    ProjArr[i, 45] = arrGTMXB[i * 2 + 3, 25]; //导线跳线串2绝缘子片数

                    // 每只跳线串重锤片数
                    object TxHammer1 = arrGTMXB[i * 2 + 2, 32];
                    object TxHammer2 = arrGTMXB[i * 2 + 3, 32];
                    if (MathLibrary.IsNullOrEmpty(TxHammer2) || !TowerLoad.IsNumeric(TxHammer2.ToString() ?? ""))
                    {
                        ProjArr[i, 46] = arrGTMXB[i * 2 + 2, 32]; 
                    }
                    else//不排除设计人员在合并的单元格内，将两种不同的跳线串用的重锤片数量相同，设计人员贵并未一个单元格，这就导致后一种跳线串对应的重锤数量为空，这时候就强制取单元格的上一个数据
                    {
                        ProjArr[i, 46] = arrGTMXB[i * 2 + 3, 32];
                    }
                    string protectfittings = Convert.ToString(arrGTMXB[i * 2 + 3, 34]);
                    ProjArr[i, 47] = ProcessStarString(protectfittings);//导线间隔棒
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 2, 35]);//后侧导线防振锤
                    ProjArr[i, 48] = ProcessStarString(protectfittings);
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 3, 35]);//前侧导线防振锤
                    ProjArr[i, 49] = ProcessStarString(protectfittings);
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 2, 36]);//后侧地线防振锤
                    ProjArr[i, 50] = ProcessStarString(protectfittings);
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 3, 36]);//前侧地线防振锤
                    ProjArr[i, 51] = ProcessStarString(protectfittings);
                }  
                ExcelHelper.SetRangeValue(
                    xlPPara,                // 目标工作表（原代码的xlPPara）
                    2,                      // 起始行：第2行（对应Cells[2,1]的行）
                    1,                      // 起始列：第1列（对应Cells[2,1]的列）
                    rowproj,                // 行数：rowproj行（对应Resize(rowproj, ...)的行数）
                    StatisticsHead.Count,   // 列数：StatisticsHead.Count列（对应Resize(..., StatisticsHead.Count)的列数）
                    ProjArr                 // 要赋值的二维数组（原代码的ProjArr）
                );

                progressForm.Close();
                MessageBox.Show($"已完成，请注意修改H列‘普通地线根数’并检查其他列，\n进入第2步 导入{xlPPara.Name}");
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
                ExcelHelper.ReleaseObject(xlWorkSheets);
                ExcelHelper.ReleaseObject(xlGTMXB);
                ExcelHelper.ReleaseObject(xlPPara);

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
        /// 处理带*的字符串，有效数字格式返回乘积，无效格式返回原始字符串
        /// </summary>
        /// <param name="inputStr">待处理的原始字符串（如"2*3"、"A*8"）</param>
        /// <returns>处理结果（乘积整数或原始字符串）</returns>
        private object ProcessStarString(string inputStr)
        {
            // 空值直接返回（无需后续处理）
            if (string.IsNullOrEmpty(inputStr))
            {
                return null;
            }
            // 分割字符串
            string[] arr1 = inputStr.Split('*');
            int num1, num2;

            // 校验：分割为2部分，且两个部分都能转换为有效整数（去除两端空格提升兼容性）
            bool isNum1Valid = int.TryParse(arr1.Length > 0 ? arr1[0].Trim() : "", out num1);
            bool isNum2Valid = int.TryParse(arr1.Length > 1 ? arr1[1].Trim() : "", out num2);

            // 分支处理：返回乘积或原始字符串
            if (arr1.Length == 2 && isNum1Valid && isNum2Valid)
            {
                return num1 * num2; // 有效格式，返回乘积
            }
            else
            {
                return inputStr; // 无效格式，返回原始字符串
            }
        }

        private void 导入材料统计表ToolStripMenuItem_Click_1(object sender, EventArgs e)
        {
            importProj();
        }

        private void importProj()
        {
            // ========== 第一步：极简清空ComboBox（只保留最核心的清空逻辑） ==========
            // 1. 解除所有绑定（基础操作）
            StartTower.DataSource = null;
            EndTower.DataSource = null;
            // 2. 清空Items（核心）
            StartTower.Items.Clear();
            EndTower.Items.Clear();
            // 3. 重置显示状态
            StartTower.Text = "";
            EndTower.Text = "";

            // ========== 第二步：导入Excel（保留原有逻辑） ==========
            string sheetName = "工程数据_材料统计用";
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, StatisticsHead, DG_Statistics);
            if (!importSuccess)
            {
                return;
            }
            foreach (DataGridViewColumn column in DG_Statistics.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }

            // ========== 第三步：极简读取数据（只读DataGridView有效行） ==========
            List<string> towerList = new List<string>();
            // 遍历DataGridView，只取非NewRow的行
            foreach (DataGridViewRow row in DG_Statistics.Rows)
            {
                if (row.IsNewRow) continue; // 跳过新增行
                                            // 读取第一列，兼容空值
                string towerName = row.Cells[0].Value?.ToString().Trim() ?? "";
                towerList.Add(towerName);
            }

            // ========== 第四步：极简填充ComboBox（只做添加操作） ==========
            if (towerList.Count > 0)
            {
                StartTower.Items.AddRange(towerList.ToArray());
                EndTower.Items.AddRange(towerList.ToArray());
                // 默认选中第一/最后一行
                StartTower.SelectedIndex = 0;
                EndTower.SelectedIndex = towerList.Count - 1;
            }
            else
            {
                MessageBox.Show("未读取到杆塔数据");
            }

            // 校验逻辑保留（方便你排查）
            bool isDataValid = CheckProjData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }

        private void 检查工程数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckProjData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过"); 
            }
        }

        private void 导出工程数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("工程数据_材料统计用", DG_Statistics);
        }

        /// <summary>
        /// 检查项目数据是否完整
        /// </summary>
        private bool CheckProjData()
        {
            bool jud_TowerType = DataGridViewHelper.ValidateTowerTypeCell(dataGridView: DG_Statistics, 1);// 调用通用方法校验 塔型（单元格1）
            bool jud_Span = DataGridViewHelper.ValidateNonNegativeDoubleCell(dataGridView: DG_Statistics, 3);// 调用通用方法校验 档距（单元格3）
            bool jud_LineLength = DataGridViewHelper.ValidateNonNegativeDoubleCell(dataGridView: DG_Statistics, 4);// 调用通用方法校验 参考线长（单元格4）
            bool jud_WireName = DataGridViewHelper.CheckColumnDataExists(cols: 5, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "wire", columnName: "name");
            bool jud_WireBundle = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 6);// 调用通用方法校验 导线分裂数（单元格6）
            bool jud_PhaseNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 7);// 调用通用方法校验 导线相数（单元格7）
            bool jud_BWireName = DataGridViewHelper.CheckColumnDataExists(cols: 8, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "wire", columnName: "name");
            bool jud_BWireNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 9);// 调用通用方法校验 普通地线根数（单元格9）
            bool jud_GroundType = DataGridViewHelper.CheckColumnDataExists(cols: 12, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "ground_device", columnName: "Model");//接地型式
            bool jud_WireStr01_Type = DataGridViewHelper.CheckColumnDataExists(cols: 13, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            bool jud_WireStr01_Num = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 14);// 调用通用方法校验 导线串1数量（单元格14）
            bool jud_WireStr01_insNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 17);// 调用通用方法校验 导线串1每肢绝缘子片数（单元格17）
            bool jud_WireStr01_Hammer = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 18);// 调用通用方法校验 导线串1重锤片数（单元格18）
            bool jud_WireStr02_Type = DataGridViewHelper.CheckColumnDataExists(cols: 19, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            bool jud_WireStr02_Num = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 20);// 调用通用方法校验 导线串2数（单元格20）
            bool jud_WireStr02_insNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 23);// 调用通用方法校验 导线串2每肢绝缘子片数（单元格23）
            bool jud_WireStr02_Hammer = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 24);// 调用通用方法校验 导线串2重锤片数（单元格24）
            bool jud_BWireStr01_Type = DataGridViewHelper.CheckColumnDataExists(cols: 25, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            bool jud_BWireStr01_Num = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 26);// 调用通用方法校验 地线串1数（单元格26）
            bool jud_BWireStr01_insNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 29);// 调用通用方法校验 地线串1每肢绝缘子片数（单元格29）
            bool jud_BWireStr02_Type = DataGridViewHelper.CheckColumnDataExists(cols: 30, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            bool jud_BWireStr02_Num = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 31);// 调用通用方法校验 地线串2数（单元格31）
            bool jud_BWireStr02_insNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 34);// 调用通用方法校验 地线串2每肢绝缘子片数（单元格34）
            bool jud_TxStr01_Type = DataGridViewHelper.CheckColumnDataExists(cols: 35, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            bool jud_TxStr01_Num = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 36 );// 调用通用方法校验 跳线串1数（单元格36）
            bool jud_TxStr01_insNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 39 );// 调用通用方法校验 跳线串1每肢绝缘子片数（单元格39）
            bool jud_TxStr01_Hammer = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 40 );// 调用通用方法校验 跳线串1重锤片数（单元格40）
            bool jud_TxStr02_Type = DataGridViewHelper.CheckColumnDataExists(cols: 41, dataGridView: DG_Statistics, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            bool jud_TxStr02_Num = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 42 );// 调用通用方法校验 跳线串2数（单元格42）
            bool jud_TxStr02_insNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 45 );// 调用通用方法校验 跳线串2每肢绝缘子片数（单元格45）
            bool jud_TxStr02_Hammer = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 46 );// 调用通用方法校验 跳线串2重锤片数（单元格46）
            bool jud_SpacerNum = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 47 );// 调用通用方法校验 导线间隔棒数（单元格47）
            bool jud_SpacerNum1 = DataGridViewHelper.ValidateColumn47ByColumn6(dataGridView: DG_Statistics);//还要检查如果第6列是“单线”则第47列必须为0
            bool jud_WireVibrationDamper_Back = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 48 );// 调用通用方法校验 后导防振锤数量（单元格48）
            bool jud_WireVibrationDamper_Front = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 49 );// 调用通用方法校验 前导防振锤数量（单元格49）
            bool jud_BWireVibrationDamper_Back = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 50 );// 调用通用方法校验 后地防振锤数量（单元格50）
            bool jud_BWireVibrationDamper_Front = DataGridViewHelper.ValidatePositiveIntegerCell(dataGridView: DG_Statistics, 51 );// 调用通用方法校验 前地防振锤数量（单元格51）

            // 2. 先判断是否所有校验都通过
            bool isAllValid = jud_TowerType || jud_Span || jud_LineLength || jud_WireName || jud_WireBundle || jud_PhaseNum || jud_BWireName || jud_BWireNum || jud_GroundType ||
                            jud_WireStr01_Type || jud_WireStr01_Num || jud_WireStr01_insNum || jud_WireStr01_Hammer ||
                            jud_WireStr02_Type || jud_WireStr02_Num || jud_WireStr02_insNum || jud_WireStr02_Hammer ||
                            jud_BWireStr01_Type || jud_BWireStr01_Num || jud_BWireStr01_insNum ||
                            jud_BWireStr02_Type || jud_BWireStr02_Num || jud_BWireStr02_insNum ||
                            jud_TxStr01_Type || jud_TxStr01_Num || jud_TxStr01_insNum || jud_TxStr01_Hammer ||
                            jud_TxStr02_Type || jud_TxStr02_Num || jud_TxStr02_insNum || jud_TxStr02_Hammer ||
                            jud_SpacerNum || jud_SpacerNum1|| jud_WireVibrationDamper_Back || jud_WireVibrationDamper_Front || jud_BWireVibrationDamper_Back || jud_BWireVibrationDamper_Front;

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

        /// <summary>
        /// 导出材料统计表
        /// </summary>
        private void ExportStatistics()
        {
            DataGridViewHelper.PutOutExcel("工程数据_材料统计用", DG_Statistics);
        }
        private void Statistics_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中
        {
            // 弹出确认对话框
            DialogResult result = MessageBox.Show("退出前是否保存“工程数据_材料统计用”表的数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            switch (result)
            {
                case DialogResult.Yes:
                    // 执行保存操作
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_Statistics, "statistics_projdata", Global.LocalConnectionString);
                    MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
                case DialogResult.Cancel:
                    // 取消关闭操作
                    e.Cancel = true;
                    return;
            }
        }

        /// <summary>
        /// DataGridView分配右键菜单
        /// </summary>
        private void RightClick()
        {
            ContextMenuStrip contextMenu1 = new ContextMenuStrip();
            ToolStripMenuItem importProjItem = new ToolStripMenuItem("导入");
            ToolStripMenuItem checkProjItem = new ToolStripMenuItem("检查");
            ToolStripMenuItem exportProjItem = new ToolStripMenuItem("导出");
            ToolStripMenuItem deleteProjItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem saveProjItem = new ToolStripMenuItem("保存");
            contextMenu1.Items.AddRange(new ToolStripItem[] { importProjItem, checkProjItem, exportProjItem, deleteProjItem, saveProjItem });
            DG_Statistics.ContextMenuStrip = contextMenu1;// 为DataGridView分配右键菜单

            importProjItem.Click += (sender, e) => 
            {
                importProj();
            };// 这里添加导入逻辑
            checkProjItem.Click += (sender, e) => {
                bool isDataValid = CheckProjData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }

                Remark.Visible = true;
            };
            exportProjItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("工程数据_材料统计用", DG_Statistics); };// 这里添加导出逻辑
            deleteProjItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_Statistics);// 这里添加删除逻辑
            };
            saveProjItem.Click += (sender, e) => {
                DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_Statistics, "statistics_projdata", Global.LocalConnectionString);
            };//添加保存逻辑
        }

        /// <summary>
        /// 材料统计策略接口：规范所有材料统计的核心行为
        /// </summary>
        public interface IMaterialStatisticsStrategy
        {
            /// <summary>
            /// 生成当前行的分组键（用于分组统计，可支持多列组合分组）
            /// </summary>
            /// <param name="row">DataGridView当前行</param>
            /// <returns>分组键（返回null/空则跳过当前行）</returns>
            string GenerateGroupKey(DataGridViewRow row);

            /// <summary>
            /// 计算当前行的材料统计值（单行的有效数据值）
            /// </summary>
            /// <param name="row">DataGridView当前行</param>
            /// <returns>单行统计值</returns>
            double CalculateRowValue(DataGridViewRow row);
        }
        /// <summary>
        /// 新策略0：档距统计 - 按第0列的两个筛选值确定第3列的统计区间
        /// 核心逻辑：仅统计【起始行(包含) → 结束行(不包含)】之间的行，结束行及之后的所有行都不统计
        /// </summary>
        public class SpanStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义
            private readonly int _filterColumnIndex = 0;    // 筛选列（第0列）
            private readonly int _targetColumnIndex = 3;    // 目标统计列（第3列）

            // 用于存储ComboBox选中的值
            private string _startFilterValue;
            private string _endFilterValue;

            // 关键标记：是否已经找到起始行（找到后才开始统计）
            private bool _isStartCounting = false;

            /// <summary>
            /// 构造函数 - 传入ComboBox选中的起始和结束筛选值
            /// </summary>
            /// <param name="startFilterValue">ComboBox1选中的第0列值</param>
            /// <param name="endFilterValue">ComboBox2选中的第0列值</param>
            public SpanStrategy(string startFilterValue, string endFilterValue)
            {
                _startFilterValue = startFilterValue?.Trim() ?? string.Empty;
                _endFilterValue = endFilterValue?.Trim() ?? string.Empty;
            }

            /// <summary>
            /// 生成分组键 - 精准控制仅统计起始行到结束行之间的行
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                // 1. 验证当前行第0列的值
                object filterValue = row.Cells[_filterColumnIndex].Value;
                if (MathLibrary.IsNullOrEmpty(filterValue))
                {
                    return null; // 空值行跳过
                }
                string currentFilterValue = filterValue.ToString().Trim();

                // 2. 标记起始行和结束行
                bool isStartRow = currentFilterValue.Equals(_startFilterValue);
                bool isEndRow = currentFilterValue.Equals(_endFilterValue);

                // 3. 核心区间控制逻辑
                if (isStartRow)
                {
                    // 找到起始行：标记开始统计，且当前行需要计入统计
                    _isStartCounting = true;
                    return "区间汇总";
                }

                if (isEndRow)
                {
                    // 找到结束行：标记停止统计，且当前行不计入统计
                    _isStartCounting = false;
                    return null;
                }
                // 4. 非起始/结束行：仅当标记为"开始统计"时，才计入汇总
                return _isStartCounting ? "区间汇总" : null;
            }

            /// <summary>
            /// 计算行值 - 返回当前行第3列的数值
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row)
            {
                // 提取第3列的数值，为空则默认为0
                return GetCellDoubleValue(row, _targetColumnIndex);
            }

            /// <summary>
            /// 辅助方法：安全获取单元格的double值
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int columnIndex)
            {
                object cellValue = row.Cells[columnIndex].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    return 0;
                }
                double result = 0;
                double.TryParse(cellValue.ToString().Trim(), out result);
                return result;
            }

            /// <summary>
            /// 重置筛选值和统计标记（用于ComboBox值变更时重新统计）
            /// </summary>
            public void ResetFilterValues(string startValue, string endValue)
            {
                _startFilterValue = startValue?.Trim() ?? string.Empty;
                _endFilterValue = endValue?.Trim() ?? string.Empty;
                _isStartCounting = false; // 重置统计标记，避免多次统计时状态污染
            }
        }

        /// <summary>
        /// 新策略1：杆塔数量分类统计，按第1列(1/2)分组统计第2列内容出现次数
        /// 修正：_TowerCheck01="no"时从起始塔下一行开始统计，"√"时包含起始塔
        /// 修复：用复合分隔符代替单下划线，避免第2列内容含_导致拆分错误
        /// </summary>
        public class NumberContentStatisticsStrategy : IMaterialStatisticsStrategy
        {
            private readonly int _numberColumnIndex = 1;  // 第1列（索引从0开始）
            private readonly int _contentColumnIndex = 2; // 第2列（索引从0开始）
            private readonly int _towerColumnIndex = 0;   // 塔名列（第0列）

            // 【关键新增】定义复合分隔符（和导线/地线/绝缘子统计保持统一）
            private readonly string _separator = "|#|";     // 复合分隔符，避免和内容中的_冲突

            // 区间筛选参数
            private string _startTowerValue;    // ComboBox1选中的起始塔值
            private string _endTowerValue;      // ComboBox2选中的终止塔值
            private bool _includeStartTower;    // 是否包含起始塔（_TowerCheck01="√"）
            private bool _includeEndTower;      // 是否包含终止塔（_TowerCheck02="√"）

            // 统计区间标记（新增：标记是否找到起始塔，用于处理"下一行开始"逻辑）
            private bool _isStartTowerFound = false;
            private bool _isInStatisticsRange = false;

            /// <summary>
            /// 构造函数 - 传入区间筛选参数
            /// </summary>
            public NumberContentStatisticsStrategy(string startTowerValue, string endTowerValue,
                                                  bool includeStartTower, bool includeEndTower)
            {
                _startTowerValue = startTowerValue?.Trim() ?? string.Empty;
                _endTowerValue = endTowerValue?.Trim() ?? string.Empty;
                _includeStartTower = includeStartTower;
                _includeEndTower = includeEndTower;
            }
            public string GenerateGroupKey(DataGridViewRow row)
            {
                // ========== 第一步：区间筛选核心逻辑（修正重点） ==========
                // 1. 获取当前行塔名
                object towerValue = row.Cells[_towerColumnIndex].Value;
                if (MathLibrary.IsNullOrEmpty(towerValue))
                {
                    return null; // 空塔名跳过
                }
                string currentTower = towerValue.ToString().Trim();

                // 2. 标记起始塔/终止塔
                bool isStartTower = currentTower.Equals(_startTowerValue);
                bool isEndTower = currentTower.Equals(_endTowerValue);

                // 3. 起始塔处理逻辑（核心修正）
                if (isStartTower)
                {
                    _isStartTowerFound = true; // 标记"已找到起始塔"
                                               // 包含起始塔：直接开始统计；不包含：仅标记找到，下一行才开始
                    _isInStatisticsRange = _includeStartTower;
                    // 包含则生成键，不包含则跳过当前行
                    return _includeStartTower ? GenerateNumberContentKey(row) : null;
                }

                // 4. 起始塔已找到，但未到终止塔（处理"下一行开始"）
                if (_isStartTowerFound && !isEndTower)
                {
                    _isInStatisticsRange = true; // 起始塔下一行开始，持续统计
                }

                // 5. 终止塔处理逻辑
                if (isEndTower)
                {
                    string key = _includeEndTower ? GenerateNumberContentKey(row) : null;
                    // 重置所有标记，终止后续统计
                    _isInStatisticsRange = false;
                    _isStartTowerFound = false;
                    return key;
                }

                // 6. 非起始/终止塔：仅在统计区间内才生成键
                if (!_isInStatisticsRange)
                {
                    return null;
                }
                // ========== 第二步：原有1/2分组统计逻辑 ==========
                return GenerateNumberContentKey(row);
            }

            /// <summary>
            /// 封装原有分组键生成逻辑（修改拼接方式）
            /// </summary>
            private string GenerateNumberContentKey(DataGridViewRow row)
            {
                object numberValue = row.Cells[_numberColumnIndex].Value;
                if (MathLibrary.IsNullOrEmpty(numberValue))
                {
                    return null;
                }
                string numberStr = numberValue.ToString().Trim();
                if (numberStr != "1" && numberStr != "2")
                {
                    return null;
                }

                object contentValue = row.Cells[_contentColumnIndex].Value;
                if (MathLibrary.IsNullOrEmpty(contentValue))
                {
                    return null;
                }
                string contentStr = contentValue.ToString().Trim();

                // 【修改点1】用复合分隔符拼接，代替单下划线（兼容C#7.3）
                return string.Format("{0}{1}{2}", numberStr, _separator, contentStr);
            }

            public double CalculateRowValue(DataGridViewRow row)
            {
                return 1; // 统计个数
            }

            /// <summary>
            /// 整理统计结果（修改拆分逻辑）
            /// </summary>
            public Dictionary<string, Dictionary<string, double>> GetFormattedResult(Dictionary<string, double> rawResult)
            {
                Dictionary<string, Dictionary<string, double>> formattedResult = new Dictionary<string, Dictionary<string, double>>();
                formattedResult["1"] = new Dictionary<string, double>();
                formattedResult["2"] = new Dictionary<string, double>();

                foreach (var item in rawResult)
                {
                    // 【修改点2】用复合分隔符拆分，避免内容含_导致拆分错误
                    string[] parts = item.Key.Split(new[] { _separator }, StringSplitOptions.RemoveEmptyEntries);
                    // 容错：必须是2部分（数字+内容）才处理
                    if (parts.Length != 2) continue;

                    string number = parts[0];
                    string content = parts[1];

                    if (formattedResult.ContainsKey(number))
                    {
                        formattedResult[number][content] = item.Value;
                    }
                }
                return formattedResult;
            }

            /// <summary>
            /// 重置筛选参数和标记（关键：避免多次统计状态污染）
            /// </summary>
            public void ResetFilterParams(string startTowerValue, string endTowerValue,
                                         bool includeStartTower, bool includeEndTower)
            {
                _startTowerValue = startTowerValue?.Trim() ?? string.Empty;
                _endTowerValue = endTowerValue?.Trim() ?? string.Empty;
                _includeStartTower = includeStartTower;
                _includeEndTower = includeEndTower;
                // 必须重置所有标记
                _isInStatisticsRange = false;
                _isStartTowerFound = false;
            }
        }

        /// <summary>
        /// 新策略2：导线统计，根据区间内5、6、7列组合分组，统计第4列数据之和 + 第1列数字为2的个数
        /// 核心逻辑：仅统计【起始行(包含) → 结束行(不包含)】之间的行，按5/6/7列组合分组汇总
        /// 修复：用复合分隔符代替单下划线，避免列值含_导致拆分错误
        /// </summary>
        public class wireStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义
            private readonly int _filterColumnIndex = 0;    // 筛选列（第0列，用于确定区间）
            private readonly int _sumColumnIndex = 4;       // 求和列（第4列）
            private readonly int _countColumnIndex = 1;     // 计数列（第1列，统计值为2的个数）
            private readonly int _targetCountValue = 2;     // 目标计数值（第1列等于此值时计数）
            private readonly int _groupCol5Index = 5;       // 分组列1（第5列）
            private readonly int _groupCol6Index = 6;       // 分组列2（第6列）
            private readonly int _groupCol7Index = 7;       // 分组列3（第7列）

            // 【关键新增】定义复合分隔符（避免和列值内的_冲突）
            private readonly string _separator = "|#|";     // 复合分隔符，几乎不会出现在列值中

            // 用于存储ComboBox选中的起始/结束筛选值
            private string _startFilterValue;
            private string _endFilterValue;

            // 关键标记：是否已经找到起始行（找到后才开始统计）
            private bool _isStartCounting = false;

            /// <summary>
            /// 构造函数 - 传入ComboBox选中的起始和结束筛选值
            /// </summary>
            /// <param name="startFilterValue">ComboBox1选中的第0列值</param>
            /// <param name="endFilterValue">ComboBox2选中的第0列值</param>
            public wireStrategy(string startFilterValue, string endFilterValue)
            {
                _startFilterValue = startFilterValue?.Trim() ?? string.Empty;
                _endFilterValue = endFilterValue?.Trim() ?? string.Empty;
            }

            /// <summary>
            /// 生成分组键 - 先控制区间，再按5、6、7列组合生成唯一键
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                // ========== 第一步：区间控制逻辑（和原始代码一致） ==========
                // 1. 验证当前行第0列的值
                object filterValue = row.Cells[_filterColumnIndex].Value;
                if (MathLibrary.IsNullOrEmpty(filterValue))
                {
                    return null; // 空值行跳过
                }
                string currentFilterValue = filterValue.ToString().Trim();

                // 2. 标记起始行和结束行
                bool isStartRow = currentFilterValue.Equals(_startFilterValue);
                bool isEndRow = currentFilterValue.Equals(_endFilterValue);

                // 3. 核心区间控制
                if (isStartRow)
                {
                    _isStartCounting = true; // 找到起始行，开始统计
                }
                else if (isEndRow)
                {
                    _isStartCounting = false; // 找到结束行，停止统计
                    return null; // 结束行不计入统计
                }

                // 非区间内的行直接跳过
                if (!_isStartCounting)
                {
                    return null;
                }

                // ========== 第二步：按5、6、7列组合生成分组键（修改拼接逻辑） ==========
                // 1. 获取5、6、7列的值并校验（任意一列空则跳过当前行）
                object col5Value = row.Cells[_groupCol5Index].Value;
                object col6Value = row.Cells[_groupCol6Index].Value;
                object col7Value = row.Cells[_groupCol7Index].Value;

                // 校验空值：任意一列空则当前行不参与分组统计
                if (MathLibrary.IsNullOrEmpty(col5Value) ||MathLibrary.IsNullOrEmpty(col6Value) ||MathLibrary.IsNullOrEmpty(col7Value))
                {
                    return null;
                }

                // 2. 【修改点1】用复合分隔符拼接，代替单下划线
                string col5 = col5Value.ToString().Trim();
                string col6 = col6Value.ToString().Trim();
                string col7 = col7Value.ToString().Trim();
                // 兼容C#7.3：用string.Format代替$
                string groupKey = string.Format("{0}{1}{2}{1}{3}", col5, _separator, col6, col7);
                return groupKey;
            }

            /// <summary>
            /// 计算行值 - 返回当前行第4列的数值（用于分组求和）【原始逻辑保留】
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row)
            {
                // 提取第4列的数值，为空则默认为0
                return GetCellDoubleValue(row, _sumColumnIndex);
            }

            /// <summary>
            /// 统计第1列值为2的行个数 - 符合条件返回1，否则返回0
            /// </summary>
            public int CountColumn1ValueIsTwo(DataGridViewRow row)
            {
                // 安全获取第1列的数值
                double cellValue = GetCellDoubleValue(row, _countColumnIndex);

                // 判断是否等于目标值2，是则计数1，否则0
                return cellValue == _targetCountValue ? 1 : 0;
            }

            /// <summary>
            /// 辅助方法：安全获取单元格的double值（复用原始代码逻辑）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int columnIndex)
            {
                object cellValue = row.Cells[columnIndex].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    return 0;
                }
                double result = 0;
                double.TryParse(cellValue.ToString().Trim(), out result);
                return result;
            }

            /// <summary>
            /// 重置筛选值和统计标记（用于ComboBox值变更时重新统计）
            /// </summary>
            public void ResetFilterValues(string startValue, string endValue)
            {
                _startFilterValue = startValue?.Trim() ?? string.Empty;
                _endFilterValue = endValue?.Trim() ?? string.Empty;
                _isStartCounting = false; // 重置统计标记，避免状态污染
            }

            /// <summary>
            /// 辅助方法：解析分组键，还原5、6、7列的原始值（修改拆分逻辑）
            /// </summary>
            /// <param name="groupKey">生成的分组键（5|#|6|#|7组合）</param>
            /// <returns>5列值、6列值、7列值</returns>
            public (string Col5Value, string Col6Value, string Col7Value) ParseGroupKey_wire(string groupKey)
            {
                if (string.IsNullOrWhiteSpace(groupKey))
                {
                    return (string.Empty, string.Empty, string.Empty);
                }

                // 【修改点2】用复合分隔符拆分，避免列值内的_干扰
                string[] parts = groupKey.Split(new[] { _separator }, StringSplitOptions.RemoveEmptyEntries);

                // 容错处理：防止拆分结果长度不足
                string col5 = parts.Length > 0 ? parts[0] : string.Empty;
                string col6 = parts.Length > 1 ? parts[1] : string.Empty;
                string col7 = parts.Length > 2 ? parts[2] : string.Empty;
                return (col5, col6, col7);
            }
        }

        /// <summary>
        /// 新策略3：地线统计，根据区间内8、9列组合分组，统计第4列数据之和
        /// 核心逻辑：仅统计【起始行(包含) → 结束行(不包含)】之间的行，按8/9列组合分组汇总第4列
        /// 修复：用复合分隔符代替单下划线，避免列值含_导致拆分错误
        /// </summary>
        public class BwireStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义
            private readonly int _filterColumnIndex = 0;    // 筛选列（第0列，用于确定区间）
            private readonly int _sumColumnIndex = 4;       // 求和列（第4列）
            private readonly int _groupCol8Index = 8;       // 分组列1（第8列）
            private readonly int _groupCol9Index = 9;       // 分组列2（第9列）

            // 【关键新增】定义复合分隔符（避免和列值内的_冲突，和导线统计保持一致）
            private readonly string _separator = "|#|";     // 复合分隔符，几乎无冲突风险

            // 用于存储ComboBox选中的起始/结束筛选值
            private string _startFilterValue;
            private string _endFilterValue;

            // 关键标记：是否已经找到起始行（找到后才开始统计）
            private bool _isStartCounting = false;

            /// <summary>
            /// 构造函数 - 传入ComboBox选中的起始和结束筛选值
            /// </summary>
            /// <param name="startFilterValue">ComboBox1选中的第0列值</param>
            /// <param name="endFilterValue">ComboBox2选中的第0列值</param>
            public BwireStrategy(string startFilterValue, string endFilterValue)
            {
                _startFilterValue = startFilterValue?.Trim() ?? string.Empty;
                _endFilterValue = endFilterValue?.Trim() ?? string.Empty;
            }

            /// <summary>
            /// 生成分组键 - 先控制区间，再按8、9列组合生成唯一键
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                // ========== 第一步：区间控制逻辑（和原代码一致，无修改） ==========
                // 1. 验证当前行第0列的值
                object filterValue = row.Cells[_filterColumnIndex].Value;

                if (MathLibrary.IsNullOrEmpty(filterValue))
                {
                    return null; // 空值行跳过
                }
                string currentFilterValue = filterValue.ToString().Trim();

                // 2. 标记起始行和结束行
                bool isStartRow = currentFilterValue.Equals(_startFilterValue);
                bool isEndRow = currentFilterValue.Equals(_endFilterValue);

                // 3. 核心区间控制
                if (isStartRow)
                {
                    _isStartCounting = true; // 找到起始行，开始统计
                }
                else if (isEndRow)
                {
                    _isStartCounting = false; // 找到结束行，停止统计
                    return null; // 结束行不计入统计
                }

                // 非区间内的行直接跳过
                if (!_isStartCounting)
                {
                    return null;
                }

                // ========== 第二步：按8、9列组合生成分组键（核心修改） ==========
                // 1. 获取8、9列的值并校验（任意一列空则跳过当前行）
                object col8Value = row.Cells[_groupCol8Index].Value;
                object col9Value = row.Cells[_groupCol9Index].Value;

                // 校验空值：任意一列空则当前行不参与分组统计
                if (MathLibrary.IsNullOrEmpty(col8Value) || MathLibrary.IsNullOrEmpty(col9Value))
                {
                    return null;
                }

                // 2. 【修改点1】用复合分隔符拼接，代替单下划线（兼容C#7.3）
                string col8 = col8Value.ToString().Trim();
                string col9 = col9Value.ToString().Trim();
                string groupKey = string.Format("{0}{1}{2}", col8, _separator, col9); // 替换$符，兼容低版本
                return groupKey;
            }

            /// <summary>
            /// 计算行值 - 返回当前行第4列的数值（用于分组求和）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row)
            {
                // 提取第4列的数值，为空则默认为0（无修改）
                return GetCellDoubleValue(row, _sumColumnIndex);
            }

            /// <summary>
            /// 辅助方法：安全获取单元格的double值（复用原代码逻辑，无修改）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int columnIndex)
            {
                object cellValue = row.Cells[columnIndex].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    return 0;
                }
                double result = 0;
                double.TryParse(cellValue.ToString().Trim(), out result);
                return result;
            }

            /// <summary>
            /// 重置筛选值和统计标记（用于ComboBox值变更时重新统计）
            /// </summary>
            public void ResetFilterValues(string startValue, string endValue)
            {
                _startFilterValue = startValue?.Trim() ?? string.Empty;
                _endFilterValue = endValue?.Trim() ?? string.Empty;
                _isStartCounting = false; // 重置统计标记，避免状态污染
            }

            /// <summary>
            /// 辅助方法：解析分组键，还原8、9列的原始值（修改拆分逻辑）
            /// </summary>
            /// <param name="groupKey">生成的分组键（8|#|9组合）</param>
            /// <returns>8列值、9列值</returns>
            public (string Col8Value, string Col9Value) ParseGroupKey_Bwire(string groupKey)
            {
                if (string.IsNullOrWhiteSpace(groupKey))
                {
                    return (string.Empty, string.Empty);
                }

                // 【修改点2】用复合分隔符拆分，避免列值内的_干扰
                string[] parts = groupKey.Split(new[] { _separator }, StringSplitOptions.RemoveEmptyEntries);

                // 容错处理：防止拆分结果长度不足
                string col8 = parts.Length > 0 ? parts[0] : string.Empty;
                string col9 = parts.Length > 1 ? parts[1] : string.Empty;
                return (col8, col9);
            }
        }

        /// <summary>
        /// 新策略4：导线金具串统计（13/14列、19/20列）- C#7.3兼容版
        /// 核心：按不同CheckBox控制13/14、19/20列的统计起止区间，分组累加数量
        /// </summary>
        public class WireStrRangeStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）
            private readonly int _contentCol13 = 13;        // 13列（内容）
            private readonly int _quantityCol14 = 14;       // 14列（13列数量）
            private readonly int _contentCol19 = 19;        // 19列（内容）
            private readonly int _quantityCol20 = 20;       // 20列（19列数量）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）
            private readonly bool _includeStartFor13_14;    // _RearStr01="√"：13/14列包含起始塔
            private readonly bool _includeStartFor19_20;    // _FrontStr01="√"：19/20列包含起始塔
            private readonly bool _includeEndFor13_14;      // _RearStr02="√"：13/14列包含终止塔
            private readonly bool _includeEndFor19_20;      // _FrontStr02="√"：19/20列包含终止塔

            // 区间标记（区分13/14、19/20列的统计状态）
            private bool _isInRangeFor13_14 = false;
            private bool _isInRangeFor19_20 = false;
            private bool _isStartTowerFound = false;        // 是否找到起始塔
            private bool _isEndTowerFound = false;          // 是否找到终止塔

            private readonly Dictionary<string, double> _col13_14Result = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, double> _col19_20Result = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入区间控制参数
            /// </summary>
            public WireStrRangeStrategy(string startTower, string endTower,
                                       bool includeStartFor13_14, bool includeStartFor19_20,
                                       bool includeEndFor13_14, bool includeEndFor19_20)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _includeStartFor13_14 = includeStartFor13_14;
                _includeStartFor19_20 = includeStartFor19_20;
                _includeEndFor13_14 = includeEndFor13_14;
                _includeEndFor19_20 = includeEndFor19_20;
            }

            /// <summary>
            /// 生成分组键：仅用于适配统计框架，实际统计逻辑在内部处理
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 1. 获取当前行塔号
                string currentTower = GetCellStringValue(row, _towerColIndex);
                if (string.IsNullOrWhiteSpace(currentTower)) return null;

                // 2. 区间控制核心逻辑
                UpdateRangeFlags(currentTower);

                // 3. 只要在任一统计区间内，返回有效键（避免被框架跳过）
                if (_isInRangeFor13_14 || _isInRangeFor19_20)
                {
                    ProcessRowStatistics(row); // 处理当前行统计
                    return "valid_range_row";
                }

                return null;
            }

            /// <summary>
            /// 更新区间标记（核心：控制13/14、19/20列的统计范围）
            /// </summary>
            private void UpdateRangeFlags(string currentTower)
            {
                // 找到起始塔
                if (currentTower.Equals(_startTower, StringComparison.OrdinalIgnoreCase))
                {
                    _isStartTowerFound = true;
                    // 13/14列：勾选则包含起始塔，否则下一行开始
                    _isInRangeFor13_14 = _includeStartFor13_14;
                    // 19/20列：勾选则包含起始塔，否则下一行开始
                    _isInRangeFor19_20 = _includeStartFor19_20;
                    return;
                }

                // 找到终止塔
                if (currentTower.Equals(_endTower, StringComparison.OrdinalIgnoreCase))
                {
                    _isEndTowerFound = true;
                    // 终止塔是否包含，由对应CheckBox控制
                    _isInRangeFor13_14 = _includeEndFor13_14;
                    _isInRangeFor19_20 = _includeEndFor19_20;
                    return;
                }

                // 起始塔已找到、终止塔未找到：处于区间内
                if (_isStartTowerFound && !_isEndTowerFound)
                {
                    _isInRangeFor13_14 = true;
                    _isInRangeFor19_20 = true;
                }
                // 终止塔已找到：退出所有区间
                else if (_isEndTowerFound)
                {
                    _isInRangeFor13_14 = false;
                    _isInRangeFor19_20 = false;
                }
            }

            /// <summary>
            /// 处理当前行统计：累加13/14、19/20列数据【C#7.3修正：替换GetValueOrDefault】
            /// </summary>
            private void ProcessRowStatistics(DataGridViewRow row)
            {
                // 1. 处理13/14列（仅在区间内）
                if (_isInRangeFor13_14)
                {
                    string col13Content = GetCellStringValue(row, _contentCol13);
                    double col14Qty = GetCellDoubleValue(row, _quantityCol14);
                    if (!string.IsNullOrWhiteSpace(col13Content))
                    {
                        // 【C#7.3修正】替换GetValueOrDefault，用ContainsKey判断
                        if (_col13_14Result.ContainsKey(col13Content))
                        {
                            _col13_14Result[col13Content] += col14Qty;
                        }
                        else
                        {
                            _col13_14Result[col13Content] = col14Qty;
                        }
                    }
                }

                // 2. 处理19/20列（仅在区间内）
                if (_isInRangeFor19_20)
                {
                    string col19Content = GetCellStringValue(row, _contentCol19);
                    double col20Qty = GetCellDoubleValue(row, _quantityCol20);
                    if (!string.IsNullOrWhiteSpace(col19Content))
                    {
                        // 【C#7.3修正】替换GetValueOrDefault，用ContainsKey判断
                        if (_col19_20Result.ContainsKey(col19Content))
                        {
                            _col19_20Result[col19Content] += col20Qty;
                        }
                        else
                        {
                            _col19_20Result[col19Content] = col20Qty;
                        }
                    }
                }
            }
            /// <summary>
            /// 框架适配：返回行值（无实际意义，仅满足接口）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果（合并13/14、19/20列）【C#7.3修正：替换GetValueOrDefault】
            /// </summary>
            public Dictionary<string, double> GetFinalResult()
            {
                var finalResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

                // 1. 复制13/14列结果
                foreach (var kvp in _col13_14Result)
                {
                    finalResult[kvp.Key] = kvp.Value;
                }

                // 2. 合并19/20列结果（适配C#7.3，不用GetValueOrDefault）
                foreach (var kvp in _col19_20Result)
                {
                    if (finalResult.ContainsKey(kvp.Key))
                    {
                        finalResult[kvp.Key] += kvp.Value;
                    }
                    else
                    {
                        finalResult[kvp.Key] = kvp.Value;
                    }
                }

                return finalResult;
            }

            #region 辅助方法
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }

        /// <summary>
        /// 新策略4.1：跳线金具串区间区间统计（按塔号区间+TxStr01/TxStr02控制，35列分组+36列数量累加）
        /// 简化版：仅处理单组列（35/36），去掉双列合并逻辑，聚焦区间统计核心需求
        /// </summary>
        public class TxStr3536Strategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（仅保留35/36列）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列，用于区间筛选）
            private readonly int _contentCol35 = 35;        // 35列（内容列）
            private readonly int _quantityCol36 = 36;       // 36列（35列对应数量）

            // 区间控制参数（仅保留TxStr01/TxStr02相关）
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）
            private readonly bool _includeStartTower;       // TxStr01="√"：包含起始塔行
            private readonly bool _includeEndTower;         // TxStr02="√"：包含终止塔行

            // 区间标记（控制统计范围）
            private bool _isStartTowerFound = false;        // 是否找到起始塔
            private bool _isEndTowerFound = false;          // 是否找到终止塔
            private bool _isInStatisticsRange = false;      // 是否在统计区间内

            // 统计结果缓存（仅保留35/36列）
            private readonly Dictionary<string, double> _col35_36Result = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入区间控制参数（仅保留核心参数）
            /// </summary>
            /// <param name="startTower">起始塔号（StartTower.Text）</param>
            /// <param name="endTower">终止塔号（EndTower.Text）</param>
            /// <param name="includeStartTower">TxStr01="√" → true</param>
            /// <param name="includeEndTower">TxStr02="√" → true</param>
            public TxStr3536Strategy(string startTower, string endTower, bool includeStartTower, bool includeEndTower)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _includeStartTower = includeStartTower;
                _includeEndTower = includeEndTower;
            }

            /// <summary>
            /// 生成分组键：先控制区间，再判断35列是否有效
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // ========== 第一步：区间控制核心逻辑 ==========
                string currentTower = GetValidContent(row, _towerColIndex);
                if (string.IsNullOrWhiteSpace(currentTower)) return null;

                // 1. 找到起始塔：控制是否包含起始行
                if (currentTower.Equals(_startTower, StringComparison.OrdinalIgnoreCase))
                {
                    _isStartTowerFound = true;
                    _isInStatisticsRange = _includeStartTower; // √包含，no不包含（下一行开始）
                }
                // 2. 找到终止塔：控制是否包含终止行，且终止后不再统计
                else if (currentTower.Equals(_endTower, StringComparison.OrdinalIgnoreCase))
                {
                    _isEndTowerFound = true;
                    _isInStatisticsRange = _includeEndTower;   // √包含，no不包含（上一行结束）
                }
                // 3. 起始塔已找到、终止塔未找到：处于区间内（开始统计）
                else if (_isStartTowerFound && !_isEndTowerFound)
                {
                    _isInStatisticsRange = true;
                }
                // 4. 终止塔已找到：退出统计区间
                else if (_isEndTowerFound)
                {
                    _isInStatisticsRange = false;
                }

                // ========== 第二步：仅区间内且35列有效，才返回分组键 ==========
                string col35Content = GetValidContent(row, _contentCol35);
                if (_isInStatisticsRange && !string.IsNullOrWhiteSpace(col35Content))
                {
                    // 直接返回35列内容作为分组键（无需占位符，更简洁）
                    return col35Content;
                }

                return null; // 区间外/35列空 → 跳过
            }

            /// <summary>
            /// 计算行值：返回36列的数量（空值默认0）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row)
            {
                return GetValidQuantity(row, _quantityCol36);
            }

            /// <summary>
            /// 辅助方法：获取有效内容（空值返回null）
            /// </summary>
            private string GetValidContent(DataGridViewRow row, int contentColIndex)
            {
                object cellValue = row.Cells[contentColIndex].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    return null;
                }
                return cellValue.ToString().Trim();
            }

            /// <summary>
            /// 辅助方法：获取有效数量（空值默认0）
            /// </summary>
            private double GetValidQuantity(DataGridViewRow row, int quantityColIndex)
            {
                object cellValue = row.Cells[quantityColIndex].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    return 0;
                }
                double quantity = 0;
                double.TryParse(cellValue.ToString().Trim(), out quantity);
                return quantity;
            }

            /// <summary>
            /// 获取最终统计结果（直接复用辅助类的统计结果，无需二次遍历）
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 直接通过辅助类获取35列分组、36列累加的结果（简洁高效）
                Dictionary<string, double> result = MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 重置标记，避免多次统计污染
                _isStartTowerFound = false;
                _isEndTowerFound = false;
                _isInStatisticsRange = false;

                return result;
            }
        }
        /// <summary>
        /// 新策略4.2：地线金具串区间统计（25/26列、30/31列）- C#7.3兼容版
        /// 核心：按不同CheckBox控制25/26、30/31列的统计起止区间，分组累加数量
        /// </summary>
        public class BWireStrRangeStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）
            private readonly int _contentCol25 = 25;        // 25列（内容）
            private readonly int _quantityCol26 = 26;       // 26列（25列数量）
            private readonly int _contentCol30 = 30;        // 30列（内容）
            private readonly int _quantityCol31 = 31;       // 31列（30列数量）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）
            private readonly bool _includeStartFor25_26;    // _RearStr01="√"：25/26列包含起始塔
            private readonly bool _includeStartFor30_31;    // _FrontStr01="√"：30/31列包含起始塔
            private readonly bool _includeEndFor25_26;      // _RearStr02="√"：25/26列包含终止塔
            private readonly bool _includeEndFor30_31;      // _FrontStr02="√"：30/31列包含终止塔

            // 区间标记（区分25/26、30/31列的统计状态）
            private bool _isInRangeFor25_26 = false;
            private bool _isInRangeFor30_31 = false;
            private bool _isStartTowerFound = false;        // 是否找到起始塔
            private bool _isEndTowerFound = false;          // 是否找到终止塔

            private readonly Dictionary<string, double> _col25_26Result = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, double> _col30_31Result = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入区间控制参数
            /// </summary>
            public BWireStrRangeStrategy(string startTower, string endTower,
                                       bool includeStartFor25_26, bool includeStartFor30_31,
                                       bool includeEndFor25_26, bool includeEndFor30_31)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _includeStartFor25_26 = includeStartFor25_26;
                _includeStartFor30_31 = includeStartFor30_31;
                _includeEndFor25_26 = includeEndFor25_26;
                _includeEndFor30_31 = includeEndFor30_31;
            }

            /// <summary>
            /// 生成分组键：仅用于适配统计框架，实际统计逻辑在内部处理
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 1. 获取当前行塔号
                string currentTower = GetCellStringValue(row, _towerColIndex);
                if (string.IsNullOrWhiteSpace(currentTower)) return null;

                // 2. 区间控制核心逻辑
                UpdateRangeFlags(currentTower);

                // 3. 只要在任一统计区间内，返回有效键（避免被框架跳过）
                if (_isInRangeFor25_26 || _isInRangeFor30_31)
                {
                    ProcessRowStatistics(row); // 处理当前行统计
                    return "valid_range_row";
                }
                return null;
            }

            /// <summary>
            /// 更新区间标记（核心：控制25/26、30/31列的统计范围）
            /// </summary>
            private void UpdateRangeFlags(string currentTower)
            {
                // 找到起始塔
                if (currentTower.Equals(_startTower, StringComparison.OrdinalIgnoreCase))
                {
                    _isStartTowerFound = true;
                    // 25/26列：勾选则包含起始塔，否则下一行开始
                    _isInRangeFor25_26 = _includeStartFor25_26;
                    // 30/31列：勾选则包含起始塔，否则下一行开始
                    _isInRangeFor30_31 = _includeStartFor30_31;
                    return;
                }

                // 找到终止塔
                if (currentTower.Equals(_endTower, StringComparison.OrdinalIgnoreCase))
                {
                    _isEndTowerFound = true;
                    // 终止塔是否包含，由对应CheckBox控制
                    _isInRangeFor25_26 = _includeEndFor25_26;
                    _isInRangeFor30_31 = _includeEndFor30_31;
                    return;
                }

                // 起始塔已找到、终止塔未找到：处于区间内
                if (_isStartTowerFound && !_isEndTowerFound)
                {
                    _isInRangeFor25_26 = true;
                    _isInRangeFor30_31 = true;
                }
                // 终止塔已找到：退出所有区间
                else if (_isEndTowerFound)
                {
                    _isInRangeFor25_26 = false;
                    _isInRangeFor30_31 = false;
                }
            }

            /// <summary>
            /// 处理当前行统计：累加25/26、30/31列数据【C#7.3修正：替换GetValueOrDefault】
            /// </summary>
            private void ProcessRowStatistics(DataGridViewRow row)
            {
                // 1. 处理25/26列（仅在区间内）
                if (_isInRangeFor25_26)
                {
                    string col25Content = GetCellStringValue(row, _contentCol25);
                    double col26Qty = GetCellDoubleValue(row, _quantityCol26);
                    if (!string.IsNullOrWhiteSpace(col25Content))
                    {
                        // 【C#7.3修正】替换GetValueOrDefault，用ContainsKey判断
                        if (_col25_26Result.ContainsKey(col25Content))
                        {
                            _col25_26Result[col25Content] += col26Qty;
                        }
                        else
                        {
                            _col25_26Result[col25Content] = col26Qty;
                        }
                    }
                }

                // 2. 处理30/31列（仅在区间内）
                if (_isInRangeFor30_31)
                {
                    string col30Content = GetCellStringValue(row, _contentCol30);
                    double col31Qty = GetCellDoubleValue(row, _quantityCol31);
                    if (!string.IsNullOrWhiteSpace(col30Content))
                    {
                        // 【C#7.3修正】替换GetValueOrDefault，用ContainsKey判断
                        if (_col30_31Result.ContainsKey(col30Content))
                        {
                            _col30_31Result[col30Content] += col31Qty;
                        }
                        else
                        {
                            _col30_31Result[col30Content] = col31Qty;
                        }
                    }
                }
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义，仅满足接口）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果（合并25/26、30/31列）【C#7.3修正：替换GetValueOrDefault】
            /// </summary>
            public Dictionary<string, double> GetFinalResult()
            {
                var finalResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

                // 1. 复制25/14列结果
                foreach (var kvp in _col25_26Result)
                {
                    finalResult[kvp.Key] = kvp.Value;
                }
                // 2. 合并30/20列结果（适配C#7.3，不用GetValueOrDefault）
                foreach (var kvp in _col30_31Result)
                {
                    if (finalResult.ContainsKey(kvp.Key))
                    {
                        finalResult[kvp.Key] += kvp.Value;
                    }
                    else
                    {
                        finalResult[kvp.Key] = kvp.Value;
                    }
                }
                return finalResult;
            }

            #region 辅助方法
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }

        /// <summary>
        /// 新策略5：导线防振锤第5列分组统计（按塔号区间+RearStr01/FrontStr02控制，48/49列复杂公式计算）
        /// 核心规则（新）：
        /// 1. 起点行：区分n=0/n>0，n>0时可选统计n-1行
        /// 2. 终点行：必统计n-1行，可选统计n行
        /// 3. 普通行：同时统计n-1行和n行
        /// </summary>
        public class WireVibrationHammerCalcStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（不变）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）
            private readonly int _contentCol5 = 5;          // 第5列（分组内容列）
            private readonly int _factorCol6 = 6;           // 第6列（乘数因子）
            private readonly int _factorCol7 = 7;           // 第7列（乘数因子）
            private readonly int _quantityCol48 = 48;       // 第48列（数量项1）
            private readonly int _quantityCol49 = 49;       // 第49列（数量项2）

            // 区间控制参数（命名适配新规则）
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）
            private readonly bool _statPrevRowForStart;     // _RearStr01="√"：起点行(n>0)统计n-1行
            private readonly bool _statCurrRowForEnd;       // _FrontStr02="√"：终点行统计n行

            // 区间标记（定位起止行号）
            private int _startRowIndex = -1;                // 起始塔所在行号
            private int _endRowIndex = -1;                  // 终止塔所在行号
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 统计结果缓存（第5列内容 → 累计数量）【C#7.3兼容】
            private readonly Dictionary<string, double> _col5Result = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：参数命名适配新规则
            /// </summary>
            /// <param name="startTower">起始塔号</param>
            /// <param name="endTower">终止塔号</param>
            /// <param name="statPrevRowForStart">_RearStr01="√" → true（起点行n>0时统计n-1行）</param>
            /// <param name="statCurrRowForEnd">_FrontStr02="√" → true（终点行统计n行）</param>
            public WireVibrationHammerCalcStrategy(string startTower, string endTower,
                                          bool statPrevRowForStart, bool statCurrRowForEnd)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _statPrevRowForStart = statPrevRowForStart;
                _statCurrRowForEnd = statCurrRowForEnd;
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 定位终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }
                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：核心重构，按新规则分场景处理每行的统计逻辑
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // 仅处理起止区间内的行（包含起止行）
                if (currentRowIndex < _startRowIndex || currentRowIndex > _endRowIndex)
                    return null;

                // ========== 核心：按新规则分场景处理 ==========
                // 场景1：当前行是起点行
                if (currentRowIndex == _startRowIndex)
                {
                    ProcessStartRow(row, currentRowIndex);
                }
                // 场景2：当前行是终点行
                else if (currentRowIndex == _endRowIndex)
                {
                    ProcessEndRow(row, currentRowIndex);
                }
                // 场景3：普通行（非起点/终点）
                else
                {
                    ProcessNormalRow(row, currentRowIndex);
                }

                // 返回非空键适配框架（无需实际分组，统计逻辑已在上述方法完成）
                return "valid_row";
            }

            /// <summary>
            /// 处理起点行统计（新规则1）
            /// </summary>
            private void ProcessStartRow(DataGridViewRow row, int n)
            {
                // 步骤1：统计当前行（n行）第5列数据 → 49列*6列*7列
                string currCol5Content = GetCellStringValue(row, _contentCol5);
                if (!string.IsNullOrWhiteSpace(currCol5Content))
                {
                    double currQty = CalculateTerm2(row); // 49*当前6*当前7
                    AddToResult(currCol5Content, currQty);
                }

                // 步骤2：n>0时，根据_RearStr01判断是否统计n-1行
                if (n > 0 && _statPrevRowForStart)
                {
                    DataGridViewRow prevRow = row.DataGridView.Rows[n - 1];
                    string prevCol5Content = GetCellStringValue(prevRow, _contentCol5);
                    if (!string.IsNullOrWhiteSpace(prevCol5Content))
                    {
                        double prevQty = CalculateTerm1(row, prevRow); // 48*上一行6*上一行7
                        AddToResult(prevCol5Content, prevQty);
                    }
                }
            }

            /// <summary>
            /// 处理终点行统计（新规则2）
            /// </summary>
            private void ProcessEndRow(DataGridViewRow row, int n)
            {
                // 步骤1：必统计n-1行第5列数据 → 48列*n-1行6列*n-1行7列
                if (n > 0) // n=0时无n-1行，跳过
                {
                    DataGridViewRow prevRow = row.DataGridView.Rows[n - 1];
                    string prevCol5Content = GetCellStringValue(prevRow, _contentCol5);
                    if (!string.IsNullOrWhiteSpace(prevCol5Content))
                    {
                        double prevQty = CalculateTerm1(row, prevRow); // 48*上一行6*上一行7
                        AddToResult(prevCol5Content, prevQty);
                    }
                }

                // 步骤2：根据_FrontStr02判断是否统计n行
                if (_statCurrRowForEnd)
                {
                    string currCol5Content = GetCellStringValue(row, _contentCol5);
                    if (!string.IsNullOrWhiteSpace(currCol5Content))
                    {
                        double currQty = CalculateTerm2(row); // 49*当前6*当前7
                        AddToResult(currCol5Content, currQty);
                    }
                }
            }

            /// <summary>
            /// 处理普通行统计（新规则3）
            /// </summary>
            private void ProcessNormalRow(DataGridViewRow row, int n)
            {
                // 步骤1：统计n-1行第5列数据 → 48列*n-1行6列*n-1行7列
                if (n > 0)
                {
                    DataGridViewRow prevRow = row.DataGridView.Rows[n - 1];
                    string prevCol5Content = GetCellStringValue(prevRow, _contentCol5);
                    if (!string.IsNullOrWhiteSpace(prevCol5Content))
                    {
                        double prevQty = CalculateTerm1(row, prevRow); // 48*上一行6*上一行7
                        AddToResult(prevCol5Content, prevQty);
                    }
                }

                // 步骤2：统计n行第5列数据 → 49列*6列*7列
                string currCol5Content = GetCellStringValue(row, _contentCol5);
                if (!string.IsNullOrWhiteSpace(currCol5Content))
                {
                    double currQty = CalculateTerm2(row); // 49*当前6*当前7
                    AddToResult(currCol5Content, currQty);
                }
            }

            /// <summary>
            /// 计算term1：第n行48列 * 第n-1行6列 * 第n-1行7列
            /// </summary>
            private double CalculateTerm1(DataGridViewRow currRow, DataGridViewRow prevRow)
            {
                double col48Value = GetCellDoubleValue(currRow, _quantityCol48);
                double prevCol6Value = GetCellDoubleValue(prevRow, _factorCol6);
                double prevCol7Value = GetCellDoubleValue(prevRow, _factorCol7);
                return col48Value * prevCol6Value * prevCol7Value;
            }

            /// <summary>
            /// 计算term2：第n行49列 * 第n行6列 * 第n行7列
            /// </summary>
            private double CalculateTerm2(DataGridViewRow currRow)
            {
                double col49Value = GetCellDoubleValue(currRow, _quantityCol49);
                double currCol6Value = GetCellDoubleValue(currRow, _factorCol6);
                double currCol7Value = GetCellDoubleValue(currRow, _factorCol7);
                return col49Value * currCol6Value * currCol7Value;
            }

            /// <summary>
            /// 累加统计结果（C#7.3兼容）
            /// </summary>
            private void AddToResult(string content, double quantity)
            {
                if (_col5Result.ContainsKey(content))
                {
                    _col5Result[content] += quantity;
                }
                else
                {
                    _col5Result[content] = quantity;
                }
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_col5Result, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（C#7.3兼容，不变）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }
        /// <summary>
        /// 新策略5.1：地线防振锤第8列分组统计（按塔号区间+RearStr01/FrontStr02控制，50/51列公式计算）
        /// 核心规则：
        /// 1. 起点行：区分n=0/n>0，n>0时可选统计n-1行
        /// 2. 终点行：必统计n-1行，可选统计n行
        /// 3. 普通行：同时统计n-1行和n行
        /// </summary>
        public class BWireVibrationHammerCalcStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义【核心修改】：替换为8/9/50/51列（地线防振锤专用）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列，不变）
            private readonly int _contentCol8 = 8;          // 第8列（地线防振锤内容列）
            private readonly int _factorCol9 = 9;           // 第9列（乘数因子）
            private readonly int _quantityCol50 = 50;       // 第50列（数量项1：n-1行统计用）
            private readonly int _quantityCol51 = 51;       // 第51列（数量项2：n行统计用）

            // 区间控制参数（命名不变，逻辑复用）
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）
            private readonly bool _statPrevRowForStart;     // _RearStr01="√"：起点行(n>0)统计n-1行
            private readonly bool _statCurrRowForEnd;       // _FrontStr02="√"：终点行统计n行

            // 区间标记（定位起止行号，不变）
            private int _startRowIndex = -1;                // 起始塔所在行号
            private int _endRowIndex = -1;                  // 终止塔所在行号
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 统计结果缓存【命名适配】：第8列内容 → 累计数量（C#7.3兼容）
            private readonly Dictionary<string, double> _col8Result = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：参数命名适配，逻辑不变
            /// </summary>
            /// <param name="startTower">起始塔号</param>
            /// <param name="endTower">终止塔号</param>
            /// <param name="statPrevRowForStart">_RearStr01="√" → true（起点行n>0时统计n-1行）</param>
            /// <param name="statCurrRowForEnd">_FrontStr02="√" → true（终点行统计n行）</param>
            public BWireVibrationHammerCalcStrategy(string startTower, string endTower,
                                                  bool statPrevRowForStart, bool statCurrRowForEnd)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _statPrevRowForStart = statPrevRowForStart;
                _statCurrRowForEnd = statCurrRowForEnd;
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次，逻辑不变）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 定位终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }

                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：核心逻辑不变，仅适配第8列统计
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // 仅处理起止区间内的行（包含起止行）
                if (currentRowIndex < _startRowIndex || currentRowIndex > _endRowIndex)
                    return null;

                // ========== 核心：按新规则分场景处理 ==========
                // 场景1：当前行是起点行
                if (currentRowIndex == _startRowIndex)
                {
                    ProcessStartRow(row, currentRowIndex);
                }
                // 场景2：当前行是终点行
                else if (currentRowIndex == _endRowIndex)
                {
                    ProcessEndRow(row, currentRowIndex);
                }
                // 场景3：普通行（非起点/终点）
                else
                {
                    ProcessNormalRow(row, currentRowIndex);
                }

                // 返回非空键适配框架（无需实际分组，统计逻辑已在上述方法完成）
                return "valid_row";
            }

            /// <summary>
            /// 处理起点行统计（地线防振锤规则1）
            /// </summary>
            private void ProcessStartRow(DataGridViewRow row, int n)
            {
                // 步骤1：统计当前行（n行）第8列数据 → 51列 * 9列
                string currCol8Content = GetCellStringValue(row, _contentCol8);
                if (!string.IsNullOrWhiteSpace(currCol8Content))
                {
                    double currQty = CalculateTerm2(row); // 51*当前9列
                    AddToResult(currCol8Content, currQty);
                }

                // 步骤2：n>0时，根据_RearStr01判断是否统计n-1行
                if (n > 0 && _statPrevRowForStart)
                {
                    DataGridViewRow prevRow = row.DataGridView.Rows[n - 1];
                    string prevCol8Content = GetCellStringValue(prevRow, _contentCol8);
                    if (!string.IsNullOrWhiteSpace(prevCol8Content))
                    {
                        double prevQty = CalculateTerm1(row, prevRow); // 50*上一行9列
                        AddToResult(prevCol8Content, prevQty);
                    }
                }
            }

            /// <summary>
            /// 处理终点行统计（地线防振锤规则2）
            /// </summary>
            private void ProcessEndRow(DataGridViewRow row, int n)
            {
                // 步骤1：必统计n-1行第8列数据 → 50列 * n-1行9列
                if (n > 0) // n=0时无n-1行，跳过
                {
                    DataGridViewRow prevRow = row.DataGridView.Rows[n - 1];
                    string prevCol8Content = GetCellStringValue(prevRow, _contentCol8);
                    if (!string.IsNullOrWhiteSpace(prevCol8Content))
                    {
                        double prevQty = CalculateTerm1(row, prevRow); // 50*上一行9列
                        AddToResult(prevCol8Content, prevQty);
                    }
                }

                // 步骤2：根据_FrontStr02判断是否统计n行
                if (_statCurrRowForEnd)
                {
                    string currCol8Content = GetCellStringValue(row, _contentCol8);
                    if (!string.IsNullOrWhiteSpace(currCol8Content))
                    {
                        double currQty = CalculateTerm2(row); // 51*当前9列
                        AddToResult(currCol8Content, currQty);
                    }
                }
            }

            /// <summary>
            /// 处理普通行统计（地线防振锤规则3）
            /// </summary>
            private void ProcessNormalRow(DataGridViewRow row, int n)
            {
                // 步骤1：统计n-1行第8列数据 → 50列 * n-1行9列
                if (n > 0)
                {
                    DataGridViewRow prevRow = row.DataGridView.Rows[n - 1];
                    string prevCol8Content = GetCellStringValue(prevRow, _contentCol8);
                    if (!string.IsNullOrWhiteSpace(prevCol8Content))
                    {
                        double prevQty = CalculateTerm1(row, prevRow); // 50*上一行9列
                        AddToResult(prevCol8Content, prevQty);
                    }
                }

                // 步骤2：统计n行第8列数据 → 51列 * 9列
                string currCol8Content = GetCellStringValue(row, _contentCol8);
                if (!string.IsNullOrWhiteSpace(currCol8Content))
                {
                    double currQty = CalculateTerm2(row); // 51*当前9列
                    AddToResult(currCol8Content, currQty);
                }
            }

            /// <summary>
            /// 计算term1【核心修改】：第n行50列 * 第n-1行9列（地线防振锤专用）
            /// </summary>
            private double CalculateTerm1(DataGridViewRow currRow, DataGridViewRow prevRow)
            {
                double col50Value = GetCellDoubleValue(currRow, _quantityCol50);
                double prevCol9Value = GetCellDoubleValue(prevRow, _factorCol9);
                return col50Value * prevCol9Value; // 两数相乘（替换原三数相乘）
            }

            /// <summary>
            /// 计算term2【核心修改】：第n行51列 * 第n行9列（地线防振锤专用）
            /// </summary>
            private double CalculateTerm2(DataGridViewRow currRow)
            {
                double col51Value = GetCellDoubleValue(currRow, _quantityCol51);
                double currCol9Value = GetCellDoubleValue(currRow, _factorCol9);
                return col51Value * currCol9Value; // 两数相乘（替换原三数相乘）
            }

            /// <summary>
            /// 累加统计结果【命名适配】：第8列结果缓存（C#7.3兼容）
            /// </summary>
            private void AddToResult(string content, double quantity)
            {
                if (_col8Result.ContainsKey(content))
                {
                    _col8Result[content] += quantity;
                }
                else
                {
                    _col8Result[content] = quantity;
                }
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果【命名适配】：返回第8列统计结果
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_col8Result, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（C#7.3兼容，不变）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }
        /// <summary>
        /// 新策略5.2：导线间隔棒统计（第6+5列拼接分组，47*9列计算数量，终止塔行不含）
        /// 核心规则：
        /// 1. 统计范围：StartTower行 → EndTower行的上一行（EndTower行不统计）
        /// 2. 分组键：第6列*第5列（如"2*A"）
        /// 3. 数量公式：第n行47列 * 第n行9列
        /// </summary>
        public class WireSpacerStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（导线间隔棒专用）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）
            private readonly int _contentCol5 = 5;          // 第5列（内容项）
            private readonly int _contentCol6 = 6;          // 第6列（数量项）
            private readonly int _factorCol9 = 9;           // 第9列（乘数因子）
            private readonly int _quantityCol47 = 47;       // 第47列（数量项）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）

            // 区间标记（定位起止行号）
            private int _startRowIndex = -1;                // 起始塔所在行号
            private int _endRowIndex = -1;                  // 终止塔所在行号
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 统计结果缓存："6列*5列" → 累计数量（C#7.3兼容）
            private readonly Dictionary<string, double> _spacerResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入起始/终止塔号
            /// </summary>
            public WireSpacerStrategy(string startTower, string endTower)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 定位终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }

                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：控制统计范围+拼接6/5列+计算数量
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // ========== 核心：统计范围控制 ==========
                // 1. 起始塔行未找到 → 跳过
                // 2. 当前行 < 起始塔行 → 跳过
                // 3. 当前行 >= 终止塔行 → 跳过（终止塔行不含）
                if (_startRowIndex == -1 || currentRowIndex < _startRowIndex || currentRowIndex >= _endRowIndex)
                    return null;

                // ========== 拼接分组键：6列*5列 ==========
                string col6Content = GetCellStringValue(row, _contentCol6);
                string col5Content = GetCellStringValue(row, _contentCol5);
                // 6列或5列为空 → 跳过
                if (string.IsNullOrWhiteSpace(col6Content) || string.IsNullOrWhiteSpace(col5Content))
                    return null;
                // 拼接成"2*A"格式
                string groupKey = $"{col6Content}|#|{col5Content}";

                // ========== 计算当前行数量并累加 ==========
                double currentQty = CalculateSpacerQuantity(row);
                if (_spacerResult.ContainsKey(groupKey))
                {
                    _spacerResult[groupKey] += currentQty;
                }
                else
                {
                    _spacerResult[groupKey] = currentQty;
                }

                // 返回分组键适配框架
                return groupKey;
            }

            /// <summary>
            /// 计算导线间隔棒单行数量：第n行47列 * 第n行9列
            /// </summary>
            private double CalculateSpacerQuantity(DataGridViewRow row)
            {
                double col47Value = GetCellDoubleValue(row, _quantityCol47);
                double col9Value = GetCellDoubleValue(row, _factorCol9);
                // 两数相乘，空值默认0 → 结果也为0
                return col47Value * col9Value;
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_spacerResult, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（C#7.3兼容）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }

        /// <summary>
        /// 新策略5.3：导线重锤片数统计（第6+5列拼接分组，14*18+20*24列计算数量，终止塔行包含）
        /// 核心规则：
        /// 1. 统计范围：StartTower行 → EndTower行（EndTower行包含在内）
        /// 2. 分组键：第6列*第5列（如"2*A"）
        /// 3. 数量公式：第n行14列 * 第n行18列 + 第n行20列 * 第n行24列
        /// </summary>
        public class WireCounterweightStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（导线重锤专用）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）
            private readonly int _contentCol5 = 5;          // 第5列（内容项）
            private readonly int _contentCol6 = 6;          // 第6列（数量项）
            private readonly int _factorCol14 = 14;         // 第14列（乘数因子1）
            private readonly int _factorCol18 = 18;         // 第18列（乘数因子2）
            private readonly int _factorCol20 = 20;         // 第20列（乘数因子3）
            private readonly int _factorCol24 = 24;         // 第24列（乘数因子4）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）

            // 区间标记（定位起止行号）
            private int _startRowIndex = -1;                // 起始塔所在行号
            private int _endRowIndex = -1;                  // 终止塔所在行号
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 统计结果缓存："6列*5列" → 累计数量（C#7.3兼容）
            private readonly Dictionary<string, double> _counterweightResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入起始/终止塔号
            /// </summary>
            public WireCounterweightStrategy(string startTower, string endTower)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 定位终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }

                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：控制统计范围+拼接6/5列+计算数量
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // ========== 核心：统计范围控制 ==========
                // 1. 起始塔行未找到 → 跳过
                // 2. 当前行 < 起始塔行 → 跳过
                // 3. 当前行 > 终止塔行 → 跳过（终止塔行包含）
                if (_startRowIndex == -1 || currentRowIndex < _startRowIndex || currentRowIndex > _endRowIndex)
                    return null;

                // ========== 拼接分组键：6列*5列 ==========
                string col6Content = GetCellStringValue(row, _contentCol6);
                string col5Content = GetCellStringValue(row, _contentCol5);
                // 6列或5列为空 → 跳过
                if (string.IsNullOrWhiteSpace(col6Content) || string.IsNullOrWhiteSpace(col5Content))
                    return null;
                // 拼接成"2*A"格式
                string groupKey = $"{col6Content}|#|{col5Content}";

                // ========== 计算当前行数量并累加 ==========
                double currentQty = CalculateCounterweightQuantity(row);
                if (_counterweightResult.ContainsKey(groupKey))
                {
                    _counterweightResult[groupKey] += currentQty;
                }
                else
                {
                    _counterweightResult[groupKey] = currentQty;
                }

                // 返回分组键适配框架
                return groupKey;
            }

            /// <summary>
            /// 计算导线重锤单行数量：第14列*第18列 + 第20列*第24列
            /// </summary>
            private double CalculateCounterweightQuantity(DataGridViewRow row)
            {
                double col14Value = GetCellDoubleValue(row, _factorCol14);
                double col18Value = GetCellDoubleValue(row, _factorCol18);
                double col20Value = GetCellDoubleValue(row, _factorCol20);
                double col24Value = GetCellDoubleValue(row, _factorCol24);

                // 按公式计算：14*18 + 20*24，空值默认0不影响结果
                return (col14Value * col18Value) + (col20Value * col24Value);
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_counterweightResult, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（C#7.3兼容）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }
        /// <summary>
        /// 新策略5.4：跳线重锤片数统计（第6+5列拼接分组，36*40+42*46列计算数量，动态控制起止行）
        /// 核心规则：
        /// 1. 统计范围：
        ///    - 起始行：_TxStr01√ → StartTower行；否则 → StartTower行下一行
        ///    - 终止行：_TxStr02√ → EndTower行；否则 → EndTower行上一行
        /// 2. 分组键：第6列*第5列（如"2*A"）
        /// 3. 数量公式：第n行36列 * 第n行40列 + 第n行42列 * 第n行46列
        /// </summary>
        public class TxCounterweightStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（跳线重锤专用）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）
            private readonly int _contentCol5 = 5;          // 第5列（内容项）
            private readonly int _contentCol6 = 6;          // 第6列（数量项）
            private readonly int _factorCol36 = 36;         // 第36列（乘数因子1）
            private readonly int _factorCol40 = 40;         // 第40列（乘数因子2）
            private readonly int _factorCol42 = 42;         // 第42列（乘数因子3）
            private readonly int _factorCol46 = 46;         // 第46列（乘数因子4）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）
            private readonly bool _isIncludeStartRow;       // _TxStr01是否勾选（包含起始行）
            private readonly bool _isIncludeEndRow;         // _TxStr02是否勾选（包含终止行）

            // 区间标记（定位起止行号）
            private int _rawStartRowIndex = -1;             // 原始起始塔行号（未偏移）
            private int _rawEndRowIndex = -1;               // 原始终止塔行号（未偏移）
            private int _actualStartRowIndex = -1;          // 实际统计起始行号（已偏移）
            private int _actualEndRowIndex = -1;            // 实际统计终止行号（已偏移）
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 统计结果缓存："6列*5列" → 累计数量（C#7.3兼容）
            private readonly Dictionary<string, double> _jumperCounterweightResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入起始/终止塔号 + 两个CheckBox状态
            /// </summary>
            /// <param name="startTower">起始塔号</param>
            /// <param name="endTower">终止塔号</param>
            /// <param name="isIncludeStartRow">_TxStr01是否勾选</param>
            /// <param name="isIncludeEndRow">_TxStr02是否勾选</param>
            public TxCounterweightStrategy(string startTower, string endTower, bool isIncludeStartRow, bool isIncludeEndRow)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _isIncludeStartRow = isIncludeStartRow;
                _isIncludeEndRow = isIncludeEndRow;
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次）：先找原始行号，再计算实际偏移后的行号
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 第一步：遍历找到原始的起始/终止塔行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位原始起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _rawStartRowIndex == -1)
                    {
                        _rawStartRowIndex = i;
                    }
                    // 定位原始终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _rawEndRowIndex == -1)
                    {
                        _rawEndRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_rawStartRowIndex != -1 && _rawEndRowIndex != -1)
                        break;
                }

                // 第二步：根据CheckBox状态计算实际统计行号（偏移处理）
                // 处理起始行：_TxStr01√ → 原始行；否则 → 原始行+1
                _actualStartRowIndex = _rawStartRowIndex == -1 ? -1 : (_isIncludeStartRow ? _rawStartRowIndex : _rawStartRowIndex + 1);
                // 处理终止行：_TxStr02√ → 原始行；否则 → 原始行-1
                _actualEndRowIndex = _rawEndRowIndex == -1 ? -1 : (_isIncludeEndRow ? _rawEndRowIndex : _rawEndRowIndex - 1);

                // 边界校验：确保实际起始行 ≤ 实际终止行，且不越界
                if (_actualStartRowIndex > _actualEndRowIndex)
                {
                    _actualStartRowIndex = -1;
                    _actualEndRowIndex = -1;
                }
                if (_actualStartRowIndex < 0) _actualStartRowIndex = -1;
                if (_actualEndRowIndex >= dgv.Rows.Count) _actualEndRowIndex = dgv.Rows.Count - 1;

                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：控制统计范围+拼接6/5列+计算数量
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // ========== 核心：统计范围控制（使用实际偏移后的行号） ==========
                // 1. 实际起始行未找到 → 跳过
                // 2. 当前行 < 实际起始行 → 跳过
                // 3. 当前行 > 实际终止行 → 跳过
                if (_actualStartRowIndex == -1 || _actualEndRowIndex == -1 ||
                    currentRowIndex < _actualStartRowIndex || currentRowIndex > _actualEndRowIndex)
                    return null;

                // ========== 拼接分组键：6列*5列 ==========
                string col6Content = GetCellStringValue(row, _contentCol6);
                string col5Content = GetCellStringValue(row, _contentCol5);
                // 6列或5列为空 → 跳过
                if (string.IsNullOrWhiteSpace(col6Content) || string.IsNullOrWhiteSpace(col5Content))
                    return null;
                // 拼接成"2*A"格式
                string groupKey = $"{col6Content}|#|{col5Content}";

                // ========== 计算当前行数量并累加 ==========
                double currentQty = CalculateJumperCounterweightQuantity(row);
                if (_jumperCounterweightResult.ContainsKey(groupKey))
                {
                    _jumperCounterweightResult[groupKey] += currentQty;
                }
                else
                {
                    _jumperCounterweightResult[groupKey] = currentQty;
                }

                // 返回分组键适配框架
                return groupKey;
            }

            /// <summary>
            /// 计算跳线重锤单行数量：第36列*第40列 + 第42列*第46列
            /// </summary>
            private double CalculateJumperCounterweightQuantity(DataGridViewRow row)
            {
                double col36Value = GetCellDoubleValue(row, _factorCol36);
                double col40Value = GetCellDoubleValue(row, _factorCol40);
                double col42Value = GetCellDoubleValue(row, _factorCol42);
                double col46Value = GetCellDoubleValue(row, _factorCol46);

                // 按公式计算：36*40 + 42*46，空值默认0不影响结果
                return (col36Value * col40Value) + (col42Value * col46Value);
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_jumperCounterweightResult, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（C#7.3兼容）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }
        /// <summary>
        /// 新策略5.5：导线接续管统计（起始塔含、终止塔不含，公式：6*7*4/2）
        /// 核心规则：
        /// 1. 统计范围：StartTower行 → EndTower行的上一行（EndTower行不统计）
        /// 2. 分组维度：第5列不同数据
        /// 3. 数量公式：第n行6列 * 第n行7列 * 第n行4列 / 1000 / 2
        /// </summary>
        public class WireSpliceCalcStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（核心统计列）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列，定位起止行）
            private readonly int _contentCol5 = 5;          // 第5列（分组内容列）
            private readonly int _factorCol4 = 4;           // 第4列（乘数因子）
            private readonly int _factorCol6 = 6;           // 第6列（乘数因子）
            private readonly int _factorCol7 = 7;           // 第7列（乘数因子）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）

            // 区间标记（定位起止行号）
            private int _startRowIndex = -1;                // 起始塔所在行号
            private int _endRowIndex = -1;                  // 终止塔所在行号
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 统计结果缓存：第5列内容 → 累计数量（C#7.3兼容）
            private readonly Dictionary<string, double> _col5Result = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入起始/终止塔号
            /// </summary>
            public WireSpliceCalcStrategy(string startTower, string endTower)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 定位终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }

                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：控制统计范围+按第5列分组+计算数量
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // ========== 核心：统计范围控制 ==========
                // 1. 起始塔行未找到 → 跳过
                // 2. 当前行 < 起始塔行 → 跳过
                // 3. 当前行 >= 终止塔行 → 跳过（终止塔行不含）
                if (_startRowIndex == -1 || currentRowIndex < _startRowIndex || currentRowIndex >= _endRowIndex)
                    return null;

                // ========== 获取第5列内容（分组键） ==========
                string col5Content = GetCellStringValue(row, _contentCol5);
                if (string.IsNullOrWhiteSpace(col5Content))
                    return null; // 第5列为空则跳过

                // ========== 计算当前行数量：6*7*4/2 ==========
                double currentQty = CalculateRowQuantity(row);
                if (currentQty <= 0) return col5Content; // 数量为0仍返回键（框架适配）

                // ========== 累加统计结果 ==========
                if (_col5Result.ContainsKey(col5Content))
                {
                    _col5Result[col5Content] += currentQty;
                }
                else
                {
                    _col5Result[col5Content] = currentQty;
                }

                // 返回第5列内容作为分组键
                return col5Content;
            }

            /// <summary>
            /// 计算单行数量：第6列 * 第7列 * 第4列 /1000/ 2，转化成每2km一个接续管
            /// </summary>
            private double CalculateRowQuantity(DataGridViewRow row)
            {
                // 安全获取各列数值（空值默认0）
                double col4Value = GetCellDoubleValue(row, _factorCol4);
                double col6Value = GetCellDoubleValue(row, _factorCol6);
                double col7Value = GetCellDoubleValue(row, _factorCol7);

                // 核心公式：6*7*4/1000/2
                return (col6Value * col7Value * col4Value) /1000/ 2;
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_col5Result, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（C#7.3兼容）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }

        /// <summary>
        /// 新策略5.6：地线补修管统计（第8列分组，9*4/1000/2列计算数量，终止塔行不含）
        /// 核心规则：
        /// 1. 统计范围：StartTower行 → EndTower行的上一行（EndTower行不统计）
        /// 2. 分组键：第8列（地线补修管类型）
        /// 3. 数量公式：第n行9列 * 第n行4列 / 1000 / 2
        /// </summary>
        public class BWireSpliceCalcStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（地线补修管专用）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）
            private readonly int _factorCol4 = 4;           // 第4列（乘数因子1）
            private readonly int _factorCol9 = 9;           // 第9列（乘数因子2）
            private readonly int _groupCol8 = 8;            // 第8列（分组键列）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）

            // 区间标记（定位起止行号）
            private int _startRowIndex = -1;                // 起始塔所在行号
            private int _endRowIndex = -1;                  // 终止塔所在行号
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 统计结果缓存："第8列内容" → 累计数量（C#7.3兼容）
            private readonly Dictionary<string, double> _repairSleeveResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入起始/终止塔号
            /// </summary>
            public BWireSpliceCalcStrategy(string startTower, string endTower)
            {
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 定位终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }

                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：控制统计范围+按第8列分组+计算数量
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // ========== 核心：统计范围控制 ==========
                // 1. 起始塔行未找到 → 跳过
                // 2. 当前行 < 起始塔行 → 跳过
                // 3. 当前行 >= 终止塔行 → 跳过（终止塔行不含）
                if (_startRowIndex == -1 || currentRowIndex < _startRowIndex || currentRowIndex >= _endRowIndex)
                    return null;

                // ========== 生成分组键：第8列内容 ==========
                string groupKey = GetCellStringValue(row, _groupCol8);
                // 第8列为空 → 跳过
                if (string.IsNullOrWhiteSpace(groupKey))
                    return null;

                // ========== 计算当前行数量并累加 ==========
                double currentQty = CalculateRepairSleeveQuantity(row);
                if (_repairSleeveResult.ContainsKey(groupKey))
                {
                    _repairSleeveResult[groupKey] += currentQty;
                }
                else
                {
                    _repairSleeveResult[groupKey] = currentQty;
                }

                // 返回分组键适配框架
                return groupKey;
            }

            /// <summary>
            /// 计算地线补修管单行数量：第9列 * 第4列 / 1000 / 2
            /// </summary>
            private double CalculateRepairSleeveQuantity(DataGridViewRow row)
            {
                double col9Value = GetCellDoubleValue(row, _factorCol9);
                double col4Value = GetCellDoubleValue(row, _factorCol4);

                // 按公式计算：9*4/1000/2，空值默认0不影响结果
                return (col9Value * col4Value) / 1000 / 2;
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row) => 0;

            /// <summary>
            /// 获取最终统计结果
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_repairSleeveResult, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（C#7.3兼容）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }
        /// <summary>
        /// 新策略6：导线绝缘子统计（4组合并统计，15/16/21/22/37/38/43/44列分组，联数*金具串数量*绝缘子数量计算）
        /// 核心规则：
        /// 1. 统计范围：按4组独立规则控制（关联CheckBox）
        ///    - 15/16列：RearStr01√=起始行，否则+1；终止行包含EndTower
        ///    - 21/22列：起始行固定；FrontStr02√=终止行，否则-1
        ///    - 37/38/43/44列：Txstr01√=起始行，否则+1；Txstr02√=终止行，否则-1
        /// 2. 分组键：材质_型号（4组列合并汇总）
        /// 3. 数量公式：联数 × 金具串数量 × 绝缘子数量
        /// </summary>
        public class InsulatorStatisticsStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（绝缘子专用）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）
            private readonly bool _rearStr01;               // 15/16列起始控制
            private readonly bool _frontStr02;              // 21/22列终止控制
            private readonly bool _txstr01;                 // 37/38/43/44列起始控制
            private readonly bool _txstr02;                 // 37/38/43/44列终止控制

            // 区间标记（定位起止行号）
            private int _startRowIndex = -1;                // 起始塔所在行号
            private int _endRowIndex = -1;                  // 终止塔所在行号
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 【四组绝缘子 列定义】- C#7.3兼容
            private class InsulatorGroup
            {
                public int StringModelCol;   // 金具串型号列
                public int StringCountCol;   // 金具串数量列
                public int MaterialCol;      // 绝缘子材质列
                public int ModelCol;         // 绝缘子型号列
                public int InsulatorCountCol;// 绝缘子数量列

                public InsulatorGroup(int stringModelCol, int stringCountCol,
                                     int materialCol, int modelCol, int insulatorCountCol)
                {
                    this.StringModelCol = stringModelCol;
                    this.StringCountCol = stringCountCol;
                    this.MaterialCol = materialCol;
                    this.ModelCol = modelCol;
                    this.InsulatorCountCol = insulatorCountCol;
                }
            }

            // 四组绝缘子配置
            private readonly List<InsulatorGroup> _insulatorGroups;

            // 统计结果缓存："材质_型号" → 累计数量（C#7.3兼容）
            private readonly Dictionary<string, double> _insulatorResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入所有控制参数（对齐参考代码风格）
            /// </summary>
            public InsulatorStatisticsStrategy(string startTower, string endTower,
                                              bool rearStr01, bool frontStr02,
                                              bool txstr01, bool txstr02)
            {
                // 初始化区间参数
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _rearStr01 = rearStr01;
                _frontStr02 = frontStr02;
                _txstr01 = txstr01;
                _txstr02 = txstr02;

                // 初始化四组绝缘子配置
                _insulatorGroups = new List<InsulatorGroup>();
                _insulatorGroups.Add(new InsulatorGroup(13, 14, 15, 16, 17));  // 第1组
                _insulatorGroups.Add(new InsulatorGroup(19, 20, 21, 22, 23));  // 第2组
                _insulatorGroups.Add(new InsulatorGroup(35, 36, 37, 38, 39));  // 第3组
                _insulatorGroups.Add(new InsulatorGroup(41, 42, 43, 44, 45));  // 第4组
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次，对齐参考代码）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 定位终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }

                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：控制统计范围+4组合并分组+计算数量（核心逻辑）
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // ========== 逐组处理：判断范围+计算数量 ==========
                for (int g = 0; g < _insulatorGroups.Count; g++)
                {
                    InsulatorGroup group = _insulatorGroups[g];
                    bool isInRange = false;

                    // 根据组索引判断是否在统计范围
                    switch (g)
                    {
                        case 0: // 第1组：15/16列
                            isInRange = IsInGroup1Range(currentRowIndex);
                            break;
                        case 1: // 第2组：21/22列
                            isInRange = IsInGroup2Range(currentRowIndex);
                            break;
                        case 2: // 第3组：37/38列
                        case 3: // 第4组：43/44列
                            isInRange = IsInGroup3Range(currentRowIndex);
                            break;
                        default:
                            isInRange = false;
                            break;
                    }

                    // 不在当前组范围则跳过
                    if (!isInRange) continue;

                    // 计算当前组单行数量并累加
                    CalculateAndAccumulate(row, group);
                }

                // 返回null（4组合并统计，无需单独返回分组键）
                return null;
            }

            /// <summary>
            /// 第1组范围判断：15/16列
            /// </summary>
            private bool IsInGroup1Range(int currentRowIndex)
            {
                if (_startRowIndex == -1 || _endRowIndex == -1) return false;
                int fromRow = _rearStr01 ? _startRowIndex : _startRowIndex + 1;
                return currentRowIndex >= fromRow && currentRowIndex <= _endRowIndex;
            }

            /// <summary>
            /// 第2组范围判断：21/22列
            /// </summary>
            private bool IsInGroup2Range(int currentRowIndex)
            {
                if (_startRowIndex == -1 || _endRowIndex == -1) return false;
                int toRow = _frontStr02 ? _endRowIndex : _endRowIndex - 1;
                return currentRowIndex >= _startRowIndex && currentRowIndex <= toRow;
            }

            /// <summary>
            /// 第3/4组范围判断：37/38/43/44列
            /// </summary>
            private bool IsInGroup3Range(int currentRowIndex)
            {
                if (_startRowIndex == -1 || _endRowIndex == -1) return false;
                int fromRow = _txstr01 ? _startRowIndex : _startRowIndex + 1;
                int toRow = _txstr02 ? _endRowIndex : _endRowIndex - 1;
                return currentRowIndex >= fromRow && currentRowIndex <= toRow;
            }

            /// <summary>
            /// 计算单行绝缘子数量并累加（对齐参考代码的CalculateRepairSleeveQuantity逻辑）
            /// </summary>
            private void CalculateAndAccumulate(DataGridViewRow row, InsulatorGroup group)
            {
                // 1. 获取分组键：材质_型号
                string material = GetCellStringValue(row, group.MaterialCol);
                string model = GetCellStringValue(row, group.ModelCol);
                if (string.IsNullOrWhiteSpace(material) || string.IsNullOrWhiteSpace(model))
                    return;
                string groupKey = string.Format("{0}|#|{1}", material, model);//用这个|#|作为分隔符，避免与型号中的特殊字符冲突

                // 2. 获取金具串型号（数据库查询必备）
                string stringModel = GetCellStringValue(row, group.StringModelCol);
                if (string.IsNullOrWhiteSpace(stringModel))
                    return;

                // 3. 获取数值列（金具串数量、绝缘子数量）
                double stringCount = GetCellDoubleValue(row, group.StringCountCol);
                double insulatorCount = GetCellDoubleValue(row, group.InsulatorCountCol);
                if (stringCount <= 0 || insulatorCount <= 0)
                    return;

                // 4. 数据库查询联数
                double unitNum = GetInsulatorStringUnitNum(stringModel);
                if (unitNum <= 0)
                    return;

                // 5. 核心公式计算：联数 × 金具串数量 × 绝缘子数量
                double currentQty = unitNum * stringCount * insulatorCount;

                // 6. 累加结果（对齐参考代码的累加逻辑）
                if (_insulatorResult.ContainsKey(groupKey))
                {
                    _insulatorResult[groupKey] += currentQty;
                }
                else
                {
                    _insulatorResult[groupKey] = currentQty;
                }
            }

            /// <summary>
            /// 从数据库查询金具串的联数
            /// </summary>
            private double GetInsulatorStringUnitNum(string stringModel)
            {
                try
                {
                    string query = @"SELECT Unitnum FROM insulator_string WHERE Model = @Model";
                    List<MySqlParameter> parameters = new List<MySqlParameter>();
                    MySqlParameter param = new MySqlParameter("@Model", MySqlDbType.VarChar);
                    param.Value = stringModel;
                    parameters.Add(param);

                    DataTable dt = Global.dbSystem.GetDataTable(query, parameters.ToArray());
                    InsulatorStringStatistic insulatorString = dt.ToSingleModel<InsulatorStringStatistic>();

                    return (insulatorString != null && insulatorString.Unitnum > 0) ? insulatorString.Unitnum : 0;
                }
                catch
                {
                    return 0;
                }
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义，对齐参考代码）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row)
            {
                return 0;
            }

            /// <summary>
            /// 获取最终统计结果（对齐参考代码的GetFinalResult方法）
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_insulatorResult, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（完全对齐参考代码的命名和结构）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }

        // 数据库模型（保留）
        public class InsulatorStringStatistic
        {
            public double Unitnum { get; set; }
            public string Model { get; set; }
        }

        /// <summary>
        /// 新策略6.2：地线绝缘子统计（27/28 + 32/33列合并统计）
        /// 核心规则：
        /// 1. 统计范围：
        ///    - 27/28列：RearStr01√=起始行，否则+1；终止行包含EndTower
        ///    - 32/33列：起始行固定为StartTower；FrontStr02√=终止行，否则-1
        /// 2. 分组键：型号1|#|型号2（27/28 + 32/33列合并汇总）
        /// 3. 数量公式：
        ///    - 27/28列：25×26×29列数值
        ///    - 32/33列：30×31×34列数值
        /// </summary>
        public class BwireInsulatorStatisticsStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义（绝缘子专用）
            private readonly int _towerColIndex = 0;        // 塔号列（第0列）

            // 区间控制参数
            private readonly string _startTower;            // 起始塔号（StartTower.Text）
            private readonly string _endTower;              // 终止塔号（EndTower.Text）
            private readonly bool _rearStr01;               // 15/16列起始控制
            private readonly bool _frontStr02;              // 21/22列终止控制


            // 区间标记（定位起止行号）
            private int _startRowIndex = -1;                // 起始塔所在行号
            private int _endRowIndex = -1;                  // 终止塔所在行号
            private bool _isRangeInited = false;            // 是否已初始化起止行号

            // 【四组绝缘子 列定义】- C#7.3兼容
            private class InsulatorGroup
            {
                public int StringModelCol;   // 金具串型号列
                public int StringCountCol;   // 金具串数量列
                public int MaterialCol;      // 绝缘子材质列
                public int ModelCol;         // 绝缘子型号列
                public int InsulatorCountCol;// 绝缘子数量列

                public InsulatorGroup(int stringModelCol, int stringCountCol,
                                     int materialCol, int modelCol, int insulatorCountCol)
                {
                    this.StringModelCol = stringModelCol;
                    this.StringCountCol = stringCountCol;
                    this.MaterialCol = materialCol;
                    this.ModelCol = modelCol;
                    this.InsulatorCountCol = insulatorCountCol;
                }
            }

            // 四组绝缘子配置
            private readonly List<InsulatorGroup> _insulatorGroups;
            // 统计结果缓存："材质_型号" → 累计数量（C#7.3兼容）
            private readonly Dictionary<string, double> _insulatorResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入所有控制参数（对齐参考代码风格）
            /// </summary>
            public BwireInsulatorStatisticsStrategy(string startTower, string endTower,
                                              bool rearStr01, bool frontStr02)
            {
                // 初始化区间参数
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _rearStr01 = rearStr01;
                _frontStr02 = frontStr02;


                // 初始化四组绝缘子配置
                _insulatorGroups = new List<InsulatorGroup>();
                _insulatorGroups.Add(new InsulatorGroup(25, 26, 27, 28, 29));  // 第1组
                _insulatorGroups.Add(new InsulatorGroup(30, 31, 32, 33, 34));  // 第2组
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次，对齐参考代码）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 定位起始塔行号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 定位终止塔行号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }

                _isRangeInited = true;
            }

            /// <summary>
            /// 生成分组键：控制统计范围+4组合并分组+计算数量（核心逻辑）
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 获取当前行号
                int currentRowIndex = row.Index;

                // ========== 逐组处理：判断范围+计算数量 ==========
                for (int g = 0; g < _insulatorGroups.Count; g++)
                {
                    InsulatorGroup group = _insulatorGroups[g];
                    bool isInRange = false;

                    // 根据组索引判断是否在统计范围
                    switch (g)
                    {
                        case 0: // 第1组：27/28列
                            isInRange = IsInGroup1Range(currentRowIndex);
                            break;
                        case 1: // 第2组：32/33列
                            isInRange = IsInGroup2Range(currentRowIndex);
                            break;
                        default:
                            isInRange = false;
                            break;
                    }

                    // 不在当前组范围则跳过
                    if (!isInRange) continue;

                    // 计算当前组单行数量并累加
                    CalculateAndAccumulate(row, group);
                }
                // 返回null（2组合并统计，无需单独返回分组键）
                return null;
            }

            /// <summary>
            /// 第1组范围判断：27/28列
            /// </summary>
            private bool IsInGroup1Range(int currentRowIndex)
            {
                if (_startRowIndex == -1 || _endRowIndex == -1) return false;
                int fromRow = _rearStr01 ? _startRowIndex : _startRowIndex + 1;
                return currentRowIndex >= fromRow && currentRowIndex <= _endRowIndex;
            }

            /// <summary>
            /// 第2组范围判断：32/33列
            /// </summary>
            private bool IsInGroup2Range(int currentRowIndex)
            {
                if (_startRowIndex == -1 || _endRowIndex == -1) return false;
                int toRow = _frontStr02 ? _endRowIndex : _endRowIndex - 1;
                return currentRowIndex >= _startRowIndex && currentRowIndex <= toRow;
            }

            /// <summary>
            /// 计算单行绝缘子数量并累加（对齐参考代码的CalculateRepairSleeveQuantity逻辑）
            /// </summary>
            private void CalculateAndAccumulate(DataGridViewRow row, InsulatorGroup group)
            {
                // 1. 获取分组键：材质_型号
                string material = GetCellStringValue(row, group.MaterialCol);
                string model = GetCellStringValue(row, group.ModelCol);
                if (string.IsNullOrWhiteSpace(material) || string.IsNullOrWhiteSpace(model))
                    return;
                string groupKey = string.Format("{0}|#|{1}", material, model);//用这个|#|作为分隔符，避免与型号中的特殊字符冲突

                // 2. 获取金具串型号（数据库查询必备）
                string stringModel = GetCellStringValue(row, group.StringModelCol);
                if (string.IsNullOrWhiteSpace(stringModel))
                    return;

                // 3. 获取数值列（金具串数量、绝缘子数量）
                double stringCount = GetCellDoubleValue(row, group.StringCountCol);
                double insulatorCount = GetCellDoubleValue(row, group.InsulatorCountCol);
                if (stringCount <= 0 || insulatorCount <= 0)
                    return;

                // 4. 数据库查询联数
                double unitNum = GetInsulatorStringUnitNum(stringModel);
                if (unitNum <= 0)
                    return;

                // 5. 核心公式计算：联数 × 金具串数量 × 绝缘子数量
                double currentQty = unitNum * stringCount * insulatorCount;

                // 6. 累加结果（对齐参考代码的累加逻辑）
                if (_insulatorResult.ContainsKey(groupKey))
                {
                    _insulatorResult[groupKey] += currentQty;
                }
                else
                {
                    _insulatorResult[groupKey] = currentQty;
                }
            }

            /// <summary>
            /// 从数据库查询金具串的联数
            /// </summary>
            private double GetInsulatorStringUnitNum(string stringModel)
            {
                try
                {
                    string query = @"SELECT Unitnum FROM insulator_string WHERE Model = @Model";
                    List<MySqlParameter> parameters = new List<MySqlParameter>();
                    MySqlParameter param = new MySqlParameter("@Model", MySqlDbType.VarChar);
                    param.Value = stringModel;
                    parameters.Add(param);

                    DataTable dt = Global.dbSystem.GetDataTable(query, parameters.ToArray());
                    InsulatorStringStatistic insulatorString = dt.ToSingleModel<InsulatorStringStatistic>();

                    return (insulatorString != null && insulatorString.Unitnum > 0) ? insulatorString.Unitnum : 0;
                }
                catch
                {
                    return 0;
                }
            }

            /// <summary>
            /// 框架适配：返回行值（无实际意义，对齐参考代码）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row)
            {
                return 0;
            }

            /// <summary>
            /// 获取最终统计结果（对齐参考代码的GetFinalResult方法）
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果
                return new Dictionary<string, double>(_insulatorResult, StringComparer.OrdinalIgnoreCase);
            }

            #region 辅助方法（完全对齐参考代码的命名和结构）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }

            /// <summary>
            /// 安全获取单元格数值（空值默认0）
            /// </summary>
            private double GetCellDoubleValue(DataGridViewRow row, int colIndex)
            {
                string strValue = GetCellStringValue(row, colIndex);
                double result = 0;
                double.TryParse(strValue, out result);
                return result;
            }
            #endregion
        }

        /// <summary>
        /// 新策略7：接地材料统计（第12列型号分组，按塔号范围+CheckBox控制统计个数）
        /// 核心规则：
        /// 1. 分组键：第12列接地材料型号（为空则跳过）
        /// 2. 统计范围：
        ///    - 起点：TowerCheck01√=StartTower行，否则StartTower行+1
        ///    - 终点：TowerCheck02√=EndTower行，否则EndTower行-1
        /// 3. 统计逻辑：有效行计数（每行算1个，最终累加总数）
        /// </summary>
        public class GroundMaterialStatisticsStrategy : IMaterialStatisticsStrategy
        {
            // 列索引定义
            private readonly int _towerColIndex = 0;          // 塔号列（第0列）
            private readonly int _materialModelColIndex = 12; // 接地材料型号列（第12列）

            // 区间控制参数
            private readonly string _startTower;              // 起始塔号（StartTower.Text）
            private readonly string _endTower;                // 终止塔号（EndTower.Text）
            private readonly bool _towerCheck01;              // 起始行控制（TowerCheck01）
            private readonly bool _towerCheck02;              // 终止行控制（TowerCheck02）

            // 区间标记（定位起止行号）
            private int _startRowIndex = -1;                  // 起始塔所在行号
            private int _endRowIndex = -1;                    // 终止塔所在行号
            private bool _isRangeInited = false;              // 是否已初始化起止行号

            // 统计结果缓存（避免和其他策略冲突）
            private readonly Dictionary<string, double> _groundResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// 构造函数：传入统计控制参数
            /// </summary>
            /// <param name="startTower">起始塔号（StartTower.Text）</param>
            /// <param name="endTower">终止塔号（EndTower.Text）</param>
            /// <param name="towerCheck01">起始行控制CheckBox（TowerCheck01）</param>
            /// <param name="towerCheck02">终止行控制CheckBox（TowerCheck02）</param>
            public GroundMaterialStatisticsStrategy(string startTower, string endTower,
                                                   bool towerCheck01, bool towerCheck02)
            {
                // 初始化参数（空值处理+去空格）
                _startTower = startTower?.Trim() ?? string.Empty;
                _endTower = endTower?.Trim() ?? string.Empty;
                _towerCheck01 = towerCheck01;
                _towerCheck02 = towerCheck02;
            }

            /// <summary>
            /// 初始化起止行号（仅执行一次）
            /// </summary>
            private void InitRangeRowIndexes(DataGridView dgv)
            {
                if (_isRangeInited || string.IsNullOrWhiteSpace(_startTower) || string.IsNullOrWhiteSpace(_endTower))
                    return;

                // 遍历所有行，定位起始/终止塔的行号
                for (int i = 0; i < dgv.Rows.Count; i++)
                {
                    if (dgv.Rows[i].IsNewRow) continue;

                    string towerValue = GetCellStringValue(dgv.Rows[i], _towerColIndex);
                    if (string.IsNullOrWhiteSpace(towerValue)) continue;

                    // 匹配起始塔号
                    if (towerValue.Equals(_startTower, StringComparison.OrdinalIgnoreCase) && _startRowIndex == -1)
                    {
                        _startRowIndex = i;
                    }
                    // 匹配终止塔号
                    if (towerValue.Equals(_endTower, StringComparison.OrdinalIgnoreCase) && _endRowIndex == -1)
                    {
                        _endRowIndex = i;
                    }

                    // 起止行都找到，提前退出遍历
                    if (_startRowIndex != -1 && _endRowIndex != -1)
                        break;
                }

                _isRangeInited = true;
            }

            /// <summary>
            /// 判断当前行是否在统计范围内
            /// </summary>
            private bool IsInStatisticRange(int currentRowIndex)
            {
                // 未找到起止塔行号，直接返回false
                if (_startRowIndex == -1 || _endRowIndex == -1) return false;

                // 计算实际起始行：TowerCheck01√=起始行，否则+1
                int actualStartRow = _towerCheck01 ? _startRowIndex : _startRowIndex + 1;
                // 计算实际终止行：TowerCheck02√=终止行，否则-1（容错：确保终止行≥起始行）
                int actualEndRow = _towerCheck02 ? _endRowIndex : _endRowIndex - 1;
                actualEndRow = Math.Max(actualEndRow, actualStartRow);

                // 判断当前行是否在[实际起始行, 实际终止行]范围内
                return currentRowIndex >= actualStartRow && currentRowIndex <= actualEndRow;
            }

            /// <summary>
            /// 生成分组键：第12列接地材料型号（核心逻辑）
            /// </summary>
            public string GenerateGroupKey(DataGridViewRow row)
            {
                if (row.IsNewRow) return null;

                // 初始化起止行号
                InitRangeRowIndexes(row.DataGridView);

                // 判断当前行是否在统计范围内，不在则跳过
                if (!IsInStatisticRange(row.Index)) return null;

                // 获取第12列型号值（为空则跳过）
                string materialModel = GetCellStringValue(row, _materialModelColIndex);
                if (string.IsNullOrWhiteSpace(materialModel)) return null;

                // 累加统计结果（每行算1个）
                if (_groundResult.ContainsKey(materialModel))
                {
                    _groundResult[materialModel] += 1;
                }
                else
                {
                    _groundResult[materialModel] = 1;
                }

                return materialModel;
            }

            /// <summary>
            /// 框架适配：返回行值（每行计数1）
            /// </summary>
            public double CalculateRowValue(DataGridViewRow row)
            {
                return 1;
            }

            /// <summary>
            /// 获取最终统计结果
            /// </summary>
            public Dictionary<string, double> GetFinalResult(DataGridView dgv)
            {
                // 确保起止行号已初始化
                InitRangeRowIndexes(dgv);

                // 执行统计（触发GenerateGroupKey遍历所有行）
                MaterialStatisticsHelper.CalculateMaterialStatistics(dgv, this);

                // 返回累计结果（转为整数更符合"个数"统计逻辑）
                var finalResult = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
                foreach (var item in _groundResult)
                {
                    finalResult.Add(item.Key, Math.Round(item.Value));
                }
                return finalResult;
            }

            #region 辅助方法（安全获取单元格值）
            /// <summary>
            /// 安全获取单元格字符串值
            /// </summary>
            private string GetCellStringValue(DataGridViewRow row, int colIndex)
            {
                if (colIndex < 0 || colIndex >= row.Cells.Count) return string.Empty;

                object value = row.Cells[colIndex].Value;
                return value == null || value == DBNull.Value ? string.Empty : value.ToString().Trim();
            }
            #endregion
        }

        /// <summary>
        /// 通用材料统计工具类：封装不变的遍历和分组累加逻辑（独立顶级类，无嵌套）
        /// </summary>
        public static class MaterialStatisticsHelper
        {
            /// <summary>
            /// 通用统计方法：根据传入的策略执行统计
            /// </summary>
            /// <param name="dgv">目标DataGridView</param>
            /// <param name="strategy">材料统计策略</param>
            /// <returns>分组统计结果</returns>
            public static Dictionary<string, double> CalculateMaterialStatistics(DataGridView dgv, IMaterialStatisticsStrategy strategy)
            {
                // 参数校验
                if (dgv == null)
                {
                    throw new ArgumentNullException(nameof(dgv), "传入的DataGridView控件不能为空");
                }
                if (strategy == null)
                {
                    throw new ArgumentNullException(nameof(strategy), "传入的统计策略不能为空");
                }

                // 初始化统计结果
                Dictionary<string, double> statisticsResult = new Dictionary<string, double>();

                // 遍历DataGridView数据行（跳过新增行和无效行）
                foreach (DataGridViewRow row in dgv.Rows)
                {
                    // 跳过空白新增行
                    if (row.IsNewRow) continue;

                    // 1. 调用策略生成分组键
                    string groupKey = strategy.GenerateGroupKey(row);
                    if (string.IsNullOrWhiteSpace(groupKey))
                    {
                        // 分组键为空，跳过当前行
                        continue;
                    }

                    // 2. 调用策略计算单行值
                    double rowValue = strategy.CalculateRowValue(row);

                    // 3. 分组累加（不变的核心逻辑）
                    if (statisticsResult.ContainsKey(groupKey))
                    {
                        statisticsResult[groupKey] += rowValue;
                    }
                    else
                    {
                        statisticsResult.Add(groupKey, rowValue);
                    }
                }
                return statisticsResult;
            }
            // 新增重载方法：同时返回第4列求和 + 第1列值为2的个数【修改点1】
            public static (Dictionary<string, double> SumCol4, Dictionary<string, int> CountCol1IsTwo)
                CalculateWireStatistics(DataGridView dgv, wireStrategy strategy)
            {
                var sumCol4Dict = new Dictionary<string, double>();
                var countCol1Dict = new Dictionary<string, int>();

                foreach (DataGridViewRow row in dgv.Rows)
                {
                    if (row.IsNewRow) continue;

                    // 1. 生成分组键（区间+5/6/7列校验）
                    string groupKey = strategy.GenerateGroupKey(row);
                    if (string.IsNullOrEmpty(groupKey)) continue;

                    // 2. 统计第4列求和（原有逻辑）
                    double col4Value = strategy.CalculateRowValue(row);
                    if (sumCol4Dict.ContainsKey(groupKey))
                        sumCol4Dict[groupKey] += col4Value;
                    else
                        sumCol4Dict[groupKey] = col4Value;

                    // 3. 统计第1列值为2的个数（新增逻辑）
                    int count = strategy.CountColumn1ValueIsTwo(row);
                    if (countCol1Dict.ContainsKey(groupKey))
                        countCol1Dict[groupKey] += count;
                    else
                        countCol1Dict[groupKey] = count;
                }
                return (sumCol4Dict, countCol1Dict);
            }
        }
        /// <summary>
        /// 材料统计：已进行释放COM修改。
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void Start_Click_1(object sender, EventArgs e)
        {
            bool isDataValid = CheckProjData();//开始生成之前先检查
            if (isDataValid)
                return;
            // 声明所有COM对象变量
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Worksheet coverSheet = null;
            Excel.Sheets xlWorkSheets = null;
            Excel.Worksheet lastSheet = null;
            Excel.Range tempRange = null;
            bool keepExcelOpen = false; // ✅ 声明在try外面，默认false（异常时默认关闭Excel）
            try
            {
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    return;
                }
                int lastrowMXB = DG_Statistics.Rows.Count;//确定行数 
                if (lastrowMXB == 0)
                {
                    MessageBox.Show("请先导入材料统计用工程数据！");
                    return;
                }
                int StarttowerNum = 0;
                for (int i = 0; i < DG_Statistics.Rows.Count; i++)//2判断起始塔号和终止他号谁先谁后，如果终止塔号在起始塔号前面，就要提示并退出
                {
                    if (StartTower.Text == DG_Statistics.Rows[i].Cells[0].Value.ToString())
                    {
                        StarttowerNum = i;
                        break;
                    }
                }
                int EndtowerNum = 0;
                for (int i = 0; i <= DG_Statistics.Rows.Count; i++)
                {
                    if (EndTower.Text == DG_Statistics.Rows[i].Cells[0].Value.ToString())
                    {
                        EndtowerNum = i;
                        break;
                    }
                }
                if (StarttowerNum > EndtowerNum)
                {
                    MessageBox.Show($"终算塔号必须在起算塔号前面，请重新选择起算塔号或终算塔号。");
                    return;
                }
                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();
                progressForm.Text = $"请稍等……";

                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);//创建工作簿                               
                xlApp.Visible = false;//不显示Excel界面
                xlApp.DisplayAlerts = false; // 禁用警告提示
                xlWorkSheets = xlWorkBook.Sheets;//获取工作表集合

                // 删除多余工作表（保留第一个）
                while (xlWorkSheets.Count > 1)
                {
                    lastSheet = (Excel.Worksheet)xlWorkSheets[xlWorkSheets.Count];
                    lastSheet.Delete();
                    ExcelHelper.ReleaseObject(lastSheet);
                    lastSheet = null; // 置空避免重复释放
                }
                coverSheet = (Excel.Worksheet)xlWorkSheets[1];
                coverSheet.Name = "主要技术指标表";
                // 导出数据
                string[,] TecContent = new string[3, 15]
                {
                    {"项目名称","导线","普通地线","光缆（不含ADSS）","金具","复合绝缘子","盘式绝缘子","塔材","基础钢材","混凝土量","土石方量","接地钢材","房屋拆迁","跨越林区长度","树木砍伐"},
                    { "单位","t/km","t/km","km","t/km","支/km","片/km","t/km","t/km","m³/km","m³/km","t/km","m2/km","km","棵/km"},
                    { "参数指标","","","","","","","","","","","","","",""},
                };
                ExcelHelper.SetRangeValue(coverSheet, 1, 1, TecContent.GetLength(0), TecContent.GetLength(1), TecContent);
                ExcelHelper.SetBordersLine(coverSheet, $"A1:O3", Excel.XlLineStyle.xlContinuous);// 设置边框
                ExcelHelper.AddWorksheet(xlWorkSheets, 2, "工程数据_材料统计用");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["工程数据_材料统计用"];
                // 导出数据
                object[,] data = DataGridViewHelper.PutOutArr(DG_Statistics, DG_Statistics.Columns.Count);
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, data.GetLength(0), data.GetLength(1)-1, data);//有一列隐藏的列仅用来排序，不需要看到，所以减1

                string _TowerCheck01 = TowerCheck01.Checked ? "√" : "no";
                string _RearStr01 = RearStr01.Checked ? "√" : "no";
                string _FrontStr01 = FrontStr01.Checked ? "√" : "no";
                string _Txstr01 = Txstr01.Checked ? "√" : "no";
                string _TowerCheck02 = TowerCheck02.Checked ? "√" : "no";
                string _RearStr02 = RearStr02.Checked ? "√" : "no";
                string _FrontStr02 = FrontStr02.Checked ? "√" : "no";
                string _Txstr02 = Txstr02.Checked ? "√" : "no";

                ExcelHelper.AddWorksheet(xlWorkSheets, 3, "材料统计表");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["材料统计表"];
                ExcelHelper.SetColumnWidth(xlWorkSheet, "A:M", 15);//设置列宽
                ExcelHelper.SetColumnWidth(xlWorkSheet, "C:C", 22);//设置列宽
                ExcelHelper.SetColumnWidth(xlWorkSheet, "G:J", 22);//设置列宽
                ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "A:M", Excel.XlHAlign.xlHAlignCenter);// 水平居中
                ExcelHelper.SetRowHeight(xlWorkSheet, "4:4", 80);//行高
                ExcelHelper.SetWrapText(xlWorkSheet, "B4", true);//自动换行
                ExcelHelper.SetRangeBackColor(xlWorkSheet, $"B{16}:I{17}", Color.Yellow);
                ExcelHelper.SetRangeBackColor(xlWorkSheet, $"B{21}:D{26}", Color.Yellow);

                string startValue = StartTower.SelectedItem?.ToString() ?? string.Empty;
                string endValue = EndTower.SelectedItem?.ToString() ?? string.Empty;                
                var rangeStrategy = new SpanStrategy(startValue, endValue);// 2. 实例化新策略
                Dictionary<string, double> SpanResult = MaterialStatisticsHelper.CalculateMaterialStatistics(DG_Statistics,rangeStrategy);//     // 目标DataGridView当前策略
                double spanLength = 0;
                if (SpanResult.ContainsKey("区间汇总"))
                {
                    spanLength = SpanResult["区间汇总"];
                }                
                //1.工程概况
                string[,] T1Content = new string[7, 2] {
                    {"表1 工程概况",""},
                    {"工程号",Global.Config.ProInf.ProjNum},
                    {"工程名称",Global.Config.ProInf.ProjName},
                    {"工程规模", Global.Config.ProInf.ProjAbstract},
                    {"路径长度(km)", $"{spanLength / 1000}"},
                    {"设计人",Global.Username},
                    {"统计时间",DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")} };
                
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 7, 2, T1Content);
                ExcelHelper.SetCellNumberFormat(xlWorkSheet, 5, 2, "0.000");//设置小数位数
                ExcelHelper.SetBordersLine(xlWorkSheet, "A2:E7", Excel.XlLineStyle.xlContinuous);// 设置边框
                ExcelHelper.MergeCells(xlWorkSheet, 2, 2, 1, 4);//合并单元格
                ExcelHelper.MergeCells(xlWorkSheet, 3, 2, 1, 4);
                ExcelHelper.MergeCells(xlWorkSheet, 4, 2, 1, 4);
                ExcelHelper.MergeCells(xlWorkSheet, 5, 2, 1, 4);
                ExcelHelper.MergeCells(xlWorkSheet, 6, 2, 1, 4);
                ExcelHelper.MergeCells(xlWorkSheet, 7, 2, 1, 4);

                //2.起算杆塔
                string[,] T2Content = new string[4, 6] {
                    {"表2 统计情况","","","","",""},
                    {"","杆塔编号","含该塔","含该塔后侧金具串","含该塔前侧金具串","含该塔跳线串"},
                    {"起算塔号",StartTower.Text,_TowerCheck01,_RearStr01,_FrontStr01,_Txstr01},
                    {"终止塔号",EndTower.Text,_TowerCheck02,_RearStr02,_FrontStr02,_Txstr02} };
                ExcelHelper.SetRangeValue(xlWorkSheet, 9, 1, T2Content.GetLength(0), T2Content.GetLength(1), T2Content);
                ExcelHelper.SetBordersLine(xlWorkSheet, "A10:F12", Excel.XlLineStyle.xlContinuous);
                //3.地形情况
                string[,] T3Content = new string[4, 10] {
                    {"表3 地形","","","","","","","","",""},
                    {"地形","平地", "丘陵", "河网", "泥沼", "山地", "高山大岭", "峻岭", "沙漠","合计"},
                    {"占比(%)","","","","","","","","",$"=SUM(B16:I16)"},
                    {"长度(km)","","","","","","","","",$"=SUM(B17:I17)"} };
                ExcelHelper.AddCellComment(xlWorkSheet, 15, 4, "程序:\n水塘不属于河网");
                ExcelHelper.AddCellComment(xlWorkSheet, 15, 5, "程序:\n水稻田属于泥沼");
                ExcelHelper.SetRangeValue(xlWorkSheet, 14, 1, T3Content.GetLength(0), T3Content.GetLength(1), T3Content);
                ExcelHelper.SetBordersLine(xlWorkSheet, "A15:J17", Excel.XlLineStyle.xlContinuous);// 设置边框

                //4.污秽区
                string[,] T4Content = new string[8, 4] 
                {
                    {"表4 污秽区","","",""},
                    {"等级","长度(km)", "起终点", "备注"},
                    {"C1","","",""},
                    {"C2","","",""},
                    {"D1","","",""},
                    {"D2","","",""},
                    {"E1","","",""},
                    {"E2","","",""}
                };
                ExcelHelper.SetRangeValue(xlWorkSheet, 19, 1, T4Content.GetLength(0), T4Content.GetLength(1), T4Content);
                ExcelHelper.SetBordersLine(xlWorkSheet, "A20:D26", Excel.XlLineStyle.xlContinuous);// 设置边框

                //5 杆塔数量统计
                string[,] T5Content = new string[2, 4] {
                    {"表5 杆塔","","",""},
                    {"塔类型","塔型", "数量(基)", "备注"} };

                ExcelHelper.SetRangeValue(xlWorkSheet, 28, 1, T5Content.GetLength(0), T5Content.GetLength(1), T5Content);
                ExcelHelper.SetBordersLine(xlWorkSheet, "A29:D29", Excel.XlLineStyle.xlContinuous);

                bool includeStartTower = _TowerCheck01 == "√";
                bool includeEndTower = _TowerCheck02 == "√";
                string startTower = StartTower.SelectedItem?.ToString() ?? string.Empty;
                string endTower = EndTower.SelectedItem?.ToString() ?? string.Empty;

                var numberContentStrategy = new NumberContentStatisticsStrategy(
                    startTower,
                    endTower,
                    includeStartTower,
                    includeEndTower
                );// 实例化策略（传入区间和勾选参数）
                
                Dictionary<string, double> rawResult = MaterialStatisticsHelper.CalculateMaterialStatistics(
                    DG_Statistics,
                    numberContentStrategy
                );//执行统计                
                var formattedResult = numberContentStrategy.GetFormattedResult(rawResult);// 6. 整理结果（可选）
                int currentRow = 30; // 当前填充行
                foreach (var numberKey in new[] { "1", "2" })// 遍历1和2两个分组（保证先填1，再填2）
                {
                    if (formattedResult.ContainsKey(numberKey) && formattedResult[numberKey].Count > 0)
                    {
                        foreach (var item in formattedResult[numberKey])
                        {
                            string towerType = item.Key;       // 塔型（第2列内容）
                            double count = item.Value;        // 统计数量

                            // 填充单元格：A列填数字(1/2)，B列填塔型，C列填数量
                            if (numberKey== "1")
                                ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, "直线塔"); // A列（第1列）
                            else
                                ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, "耐张塔");
                            ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, towerType); // B列（第2列）
                            ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, count);     // C列（第3列）
                            ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 3, "0");// 设置C列数值格式（可选，确保是数字格式）
                            currentRow++; // 下一行
                        }
                    }
                    else
                    {
                        // 如果当前数字分组无数据，填充"无数据"（可选，根据需求调整）
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, numberKey);
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "无数据");
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, 0);
                        currentRow++;
                    }
                }
                ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, "合计");
                ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, $"=SUM(C21:C{currentRow - 1})");
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A30:D{currentRow}", Excel.XlLineStyle.xlContinuous);// 设置边框
                currentRow +=2;

                //6.导线材料统计
                string[,] T6Content = new string[2, 13] {
                    {"表6 导线","","","","","","","","","","","",""},
                    {"序号","材料名称", "型号", "单位质量(kg/m)","回路数","导线分裂数","相数合计","路径长(m)","弧垂裕度","单根跳线长度(m)","耐张塔数","单根导线总长(km)","合计质量(t)"} };
                ExcelHelper.SetRangeValue(xlWorkSheet, currentRow, 1, T6Content.GetLength(0), T6Content.GetLength(1), T6Content);
                currentRow ++;
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:M{currentRow}", Excel.XlLineStyle.xlContinuous);// 设置边框
                currentRow ++;
                int startMark = currentRow;
                var groupStrategy = new wireStrategy(startValue, endValue);
                // 调用新增的统计方法，同时获取第4列求和和第1列计数结果
                var (groupResultSumCol4, groupResultCountCol1) = MaterialStatisticsHelper.CalculateWireStatistics(DG_Statistics, groupStrategy);

                int tableRow = 1;
                foreach (var item in groupResultSumCol4)// 从当前currentRow开始填充新统计结果
                {
                    var (col5, col6, col7) = groupStrategy.ParseGroupKey_wire(item.Key);
                    double sumCol4 = item.Value;
                    int countCol1IsTwo = groupResultCountCol1.ContainsKey(item.Key) ? groupResultCountCol1[item.Key] : 0;

                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, tableRow);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, col5);//导线型号
                    string query = "SELECT * FROM wire WHERE name = @name";//查询导线参数
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@name", col5.Trim()) };
                    Conductor conductor = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<Conductor>();
                    // 输出查询结果
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, conductor.weight.ToString());//单位质量kg/m
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, col6);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, col7);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 8, sumCol4);  
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 9, Global.Config.ProInf.ProjWiremargin);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 10, Global.Config.ProInf.ProjTx);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 11, countCol1IsTwo);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 12, $"=(H{currentRow}*I{currentRow}+K{currentRow}*J{currentRow})*F{currentRow}*G{currentRow}/1000");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 13, $"=L{currentRow}*D{currentRow}");
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 8, "0.00");//设置小数位数
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 12, "0.00");//设置小数位数
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 13, "0.00");//设置小数位数
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:M{currentRow}", Excel.XlLineStyle.xlContinuous);// 设置边框
                    tableRow++;
                    currentRow++;
                }
                int endMark = currentRow;
                ExcelHelper.SetCellValue(coverSheet, 3, 2, $"=SUM(材料统计表!M{startMark}:M{endMark - 1})/ 材料统计表!B5");
                //7.地线材料统计
                currentRow++;
                string[,] T7Content = new string[2, 9] {
                    {"表7 普通地线(非opgw)","","","","","","","",""},
                    {"序号","材料名称", "型号", "单位质量(kg/m)","根数","路径长(m)","弧垂裕度","单根地线总长(km)","合计质量(t)"} };
                ExcelHelper.SetRangeValue(xlWorkSheet, currentRow, 1, T7Content.GetLength(0), T7Content.GetLength(1), T7Content);
                currentRow++;
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:I{currentRow}", Excel.XlLineStyle.xlContinuous);// 设置边框
                currentRow++;
                startMark = currentRow;
                var groupStrategy_Bwire = new BwireStrategy(startValue, endValue);
                Dictionary<string, double> groupResult = MaterialStatisticsHelper.CalculateMaterialStatistics(DG_Statistics, groupStrategy_Bwire);
                // 解析分组键（适配新的返回值）
                tableRow = 1;
                foreach (var item in groupResult)
                {
                    var (col8, col9) = groupStrategy_Bwire.ParseGroupKey_Bwire(item.Key);
                    double sumCol4 = item.Value;
                    // 后续Excel赋值等逻辑可使用 col8/col9 替代原有的 col5/col6/col7
                    int countCol1IsTwo = groupResultCountCol1.ContainsKey(item.Key) ? groupResultCountCol1[item.Key] : 0;
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, tableRow);//序号
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, col8);//地线型号
                    string query = "SELECT * FROM wire WHERE name = @name";//查询地线参数
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@name", col8.Trim()) };
                    Conductor conductor = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<Conductor>();
                    // 输出查询结果
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, conductor.weight.ToString());//单位质量kg/m
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, col9);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, sumCol4);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, Global.Config.ProInf.ProjWiremargin);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 8, $"=E{currentRow} * F{currentRow} * G{currentRow}/1000");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 9, $"=H{currentRow} * D{currentRow}");
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 6, "0.00");//设置小数位数
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 8, "0.00");//设置小数位数
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 9, "0.00");//设置小数位数

                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:I{currentRow}", Excel.XlLineStyle.xlContinuous);// 设置边框
                    tableRow++;
                    currentRow++;
                }
                endMark = currentRow;
                ExcelHelper.SetCellValue(coverSheet, 3, 3, $"=SUM(材料统计表!I{startMark}:I{endMark - 1})/ 材料统计表!B5");

                //8.导线悬垂和耐张金具串统计
                currentRow++;
                string[,] T8Content = new string[2, 8] {
                    {"表8 金具串","","","","","","",""},
                    {"分类", "类型", "型号", "数量(串)","单位质量(kg/串)","合计质量(kg)","串名","备注"} };
                ExcelHelper.SetRangeValue(xlWorkSheet, currentRow, 1, T8Content.GetLength(0), T8Content.GetLength(1), T8Content);
                currentRow++;
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);// 设置边框
                currentRow++;
                // 13/14列起点控制：_RearStr01="√" → 包含起始塔
                bool includeStart_Rear = _RearStr01 == "√";
                // 19/20列起点控制：_FrontStr01="√" → 包含起始塔
                bool includeStart_Front = _FrontStr01 == "√";
                // 13/14列终点控制：_RearStr02="√" → 包含终止塔
                bool includeEnd_Rear = _RearStr02 == "√";
                // 19/20列终点控制：_FrontStr02="√" → 包含终止塔
                bool includeEnd_Front = _FrontStr02 == "√";

                var wireStrRangeStrategy = new WireStrRangeStrategy(
                    StartTower.Text.Trim(),    // 起始塔号
                    EndTower.Text.Trim(),      // 终止塔号
                    includeStart_Rear,      // 13/14列是否包含起始塔
                    includeStart_Front,      // 19/20列是否包含起始塔
                    includeEnd_Rear,        // 13/14列是否包含终止塔
                    includeEnd_Front         // 19/20列是否包含终止塔
                );
                startMark = currentRow;
                // ========== 3. 执行统计（触发区间遍历） ==========
                MaterialStatisticsHelper.CalculateMaterialStatistics(DG_Statistics, wireStrRangeStrategy);
                Dictionary<string, double> finalWireStrResult = wireStrRangeStrategy.GetFinalResult();
                foreach (var item in finalWireStrResult)
                {
                    string content = item.Key;       // 13/19列内容
                    int totalQty = Convert.ToInt32(Math.Round(item.Value));//整数 14/20列累加数量                                                                           
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, "导线串");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, content);//金具串型号
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0.00");//设置小数位数
                    string query = "SELECT Type,Weight,Structuralstrength,Unitnum,Instype FROM insulator_string WHERE Model = @Model";//查询导线参数
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Model", content) };
                    InsulatorString insulatorString = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<InsulatorString>();
                    // 输出查询结果
                    if (insulatorString != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, insulatorString.Type);//类型
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, insulatorString.Weight);//单位质量kg
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, $"{insulatorString.Structuralstrength}kN{insulatorString.Unitnum}联{insulatorString.Instype}绝缘子{insulatorString.Type}");//串名
                    }
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);//设置边框                    
                    currentRow++;
                }
                //8.1.导线跳线金具串统计
                bool TXincludeStartTower = _Txstr01 == "√";
                bool TXincludeEndTower = _Txstr02 == "√"; 
                var txStr3536Strategy = new TxStr3536Strategy(
                    StartTower.Text.Trim(),    // 起始塔号（第0列）
                    EndTower.Text.Trim(),      // 终止塔号（第0列）
                    TXincludeStartTower,         // TxStr01控制是否包含起始塔
                    TXincludeEndTower            // TxStr02控制是否包含终止塔
                );

                Dictionary<string, double> txStrResult = txStr3536Strategy.GetFinalResult(DG_Statistics);
                foreach (var item in txStrResult)
                {
                    string col35Content = item.Key;    // 35列不同内容
                    int totalQty = Convert.ToInt32(Math.Round(item.Value));//整数// 36列累加数量
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, "跳线串");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, col35Content);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Type,Weight,Structuralstrength,Unitnum,Instype FROM insulator_string WHERE Model = @Model";//查询导线参数
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Model", col35Content) };
                    InsulatorString insulatorString = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<InsulatorString>();
                    if (insulatorString != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, insulatorString.Type);//类型
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, insulatorString.Weight);//单位质量kg
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, $"{insulatorString.Structuralstrength}kN{insulatorString.Unitnum}联{insulatorString.Instype}绝缘子{insulatorString.Type}");//串名
                    }
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);
                    currentRow++;
                }

                //8.2.地线金具串统计
                var BwireStrRangeStrategy = new BWireStrRangeStrategy(
                    StartTower.Text.Trim(),    // 起始塔号（不变）
                    EndTower.Text.Trim(),      // 终止塔号（不变）
                    includeStart_Rear,      // 与导线串公用includeStartFor13_14
                    includeStart_Front,      // 与导线串公用includeStartFor19_20
                    includeEnd_Rear,        // 与导线串公用includeEndFor13_14
                    includeEnd_Front         // 与导线串公用includeEndFor19_20
                );

                // ========== 3. 执行统计 + 获取结果（完全不变） ==========
                MaterialStatisticsHelper.CalculateMaterialStatistics(DG_Statistics, BwireStrRangeStrategy);
                Dictionary<string, double> finalBWireStrResult = BwireStrRangeStrategy.GetFinalResult();

                foreach (var item in finalBWireStrResult)
                {
                    string content = item.Key;       // 25/30列内容
                    int totalQty = Convert.ToInt32(Math.Round(item.Value));//整数// 26/31列累加数量
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, "地线串");  // A列填内容
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, content);  // A列填内容
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty); // B列填累加数量
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数

                    string query = "SELECT Type,Weight,Structuralstrength,Unitnum,Instype FROM insulator_string WHERE Model = @Model";//查询导线参数
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Model", content) };
                    InsulatorString insulatorString = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<InsulatorString>();
                    if (insulatorString != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, insulatorString.Type);//类型
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, insulatorString.Weight);//单位质量kg
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, $"{insulatorString.Structuralstrength}kN {insulatorString.Unitnum}联{insulatorString.Instype}绝缘子{insulatorString.Type}");//串名
                    }
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);
                    currentRow++;
                }
                endMark = currentRow;                

                //9.防护金具统计
                currentRow++;
                string[,] T9Content = new string[2, 8] 
                {
                    {"表9 防护金具","","","","","","",""},
                    {"序号", "类型", "型号", "数量(只)","单位质量(kg/只)","合计质量(kg)","适用导线","备注"} 
                };
                ExcelHelper.SetRangeValue(xlWorkSheet, currentRow, 1, T9Content.GetLength(0), T9Content.GetLength(1), T9Content);
                currentRow++;
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);// 设置边框
                currentRow++;
                int markRow = currentRow;//统计全部防护金具质量时需要知道从哪一行开始

                string[] itemNames = { "相间间隔棒", "导线防振鞭", "地线防振鞭","跳线间隔棒(硬跳)", "跳线间隔棒(软跳)" };
                for (int i = 0; i < itemNames.Length; i++)
                {
                    int row = currentRow + i;// 先定义当前行号，避免重复计算，代码更清晰
                    ExcelHelper.SetCellValue(xlWorkSheet, row, 1, i + 1);  // A列填序号（正确）
                    ExcelHelper.SetCellValue(xlWorkSheet, row, 2, itemNames[i]);  // B列填文本（修正行号）
                    ExcelHelper.SetCellBackColor(xlWorkSheet, row, 3, Color.Yellow);// 3-5列标黄色
                    ExcelHelper.SetCellBackColor(xlWorkSheet, row, 4, Color.Yellow);
                    ExcelHelper.SetCellBackColor(xlWorkSheet, row, 5, Color.Yellow);
                    ExcelHelper.SetCellValue(xlWorkSheet, row, 6, $"=D{row} * E{row}");  // 公式行号修正为当前行
                    ExcelHelper.SetCellValue(xlWorkSheet, row, 8, "如有请手动添加");
                    ExcelHelper.SetCellFontColor(xlWorkSheet, row, 8, Color.Red);// 8列标红色
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{row}:H{row}", Excel.XlLineStyle.xlContinuous);
                }
                currentRow += itemNames.Length;
                //9.1 防护金具统计-导线间隔棒
                var conductorSpacerStrategy = new WireSpacerStrategy(
                    StartTower.Text.Trim(),    // 起始塔号（第0列）
                    EndTower.Text.Trim()       // 终止塔号（第0列，所在行不含）
                );
                Dictionary<string, double> spacerResult = conductorSpacerStrategy.GetFinalResult(DG_Statistics);
                int j = 0;
                foreach (var item in spacerResult)
                {
                    string spacerKey = item.Key;       // 拼接键：如"2|#|JL/G1A-40035"|#|号主要是用来避免万一导线型号里有比较常规的*等号，在Split中产生分割错误
                    string[] keyParts = spacerKey.Split(new[] { "|#|" }, StringSplitOptions.RemoveEmptyEntries);
                    string bundle = keyParts.Length >= 1 ? keyParts[0] : "";    // 分裂数
                    string wire = keyParts.Length >= 2 ? keyParts[1] : "";       // 导线型号

                    int totalQty = Convert.ToInt32(Math.Round(item.Value));//整数// 累计数量：47列*9列累加
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "导线间隔棒");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");  // 公式行号修正为当前行
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, $"{bundle}*{wire}");  // 适用导线
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Model,Weight FROM hardware_protective WHERE Type = '导线间隔棒' AND ApplicableWire = @ApplicableWire AND WireBundle = @WireBundle LIMIT 1";//查询导线间隔棒参数
                    var parameters = new List<MySqlParameter> 
                    { 
                        new MySqlParameter("@ApplicableWire", wire),
                        new MySqlParameter("@WireBundle", bundle){ MySqlDbType = MySqlDbType.Int32 } 
                    };

                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();
                    // 输出查询结果
                    if (hardwareP01 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//单位质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);
                    j++;
                    currentRow++;
                }
                //9.2 防护金具统计-导线防振锤
                var col5CalcStrategy = new WireVibrationHammerCalcStrategy(
                    StartTower.Text.Trim(),    // 起始塔号（第0列）
                    EndTower.Text.Trim(),      // 终止塔号（第0列）
                    includeStart_Rear,      // 13/14列是否包含起始塔
                    includeEnd_Front         // 19/20列是否包含终止塔
                );
                Dictionary<string, double> col5Result = col5CalcStrategy.GetFinalResult(DG_Statistics);
                
                foreach (var item in col5Result)
                {
                    string col5Content = item.Key;    // 第5列不同内容（如A）
                    int totalQty = Convert.ToInt32(Math.Round(item.Value));//整数
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "导线防振锤");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");  // 公式行号修正为当前行
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, col5Content);  // 公式行号修正为当前行
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Model,Weight FROM hardware_protective WHERE ApplicableWire = @Name AND Type = '防振锤' LIMIT 1";//查询导地线对应的防振锤型号和质量
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Name", col5Content) };
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();
                    if (hardwareP01 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);                    
                    j++;
                    currentRow++;
                }

                //9.3 防护金具统计-地线防振锤
                var col8HammerStrategy = new BWireVibrationHammerCalcStrategy(
                    StartTower.Text.Trim(),    // 起始塔号（第0列）
                    EndTower.Text.Trim(),      // 终止塔号（第0列）
                    includeStart_Rear,        // _RearStr01控制起点行n-1行统计
                    includeEnd_Front           // _FrontStr02控制终点行n行统计
                );
                Dictionary<string, double> col8Result = col8HammerStrategy.GetFinalResult(DG_Statistics);
                foreach (var item in col8Result)
                {
                    string col8Content = item.Key;    // 第8列不同防振锤类型
                    int totalQty = Convert.ToInt32(Math.Round(item.Value));//整数
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "地线防振锤");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");  // 公式行号修正为当前行
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, $"{col8Content}");  // 公式行号修正为当前行
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数

                    string query = "SELECT Model,Weight FROM hardware_protective WHERE ApplicableWire = @Name AND Type = '防振锤' LIMIT 1";//查询导地线对应的防振锤型号和质量
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Name", col8Content) };
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();
                    if (hardwareP01 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);
                    j++;
                    currentRow++;
                }

                //9.4 防护金具统计-导线重锤片
                var wireCounterweightStrategy = new WireCounterweightStrategy(
                        StartTower.Text.Trim(),    // 起始塔号（第0列）
                        EndTower.Text.Trim()       // 终止塔号（第0列，所在行不含）
                    );
                Dictionary<string, double> counterweightResult = wireCounterweightStrategy.GetFinalResult(DG_Statistics);
                foreach (var item in counterweightResult)
                {
                    string counterweightKey = item.Key;       // 拼接键：如"2|#|A"
                    string[] keyParts = counterweightKey.Split(new[] { "|#|" }, StringSplitOptions.RemoveEmptyEntries);
                    string bundle = keyParts.Length >= 1 ? keyParts[0] : "";    // 分裂数
                    string wire = keyParts.Length >= 2 ? keyParts[1] : "";       // 导线型号

                    int totalQty = Convert.ToInt32(Math.Round(item.Value));

                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "悬垂串用重锤片");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");  // 公式行号修正为当前行
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, $"{bundle}*{wire}");  // 适用导线
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Model,Weight FROM hardware_protective WHERE Type = '悬垂串用重锤片' AND ApplicableWire = @ApplicableWire AND WireBundle = @WireBundle LIMIT 1";//查询参数
                    var parameters = new List<MySqlParameter>
                    {
                        new MySqlParameter("@ApplicableWire", wire),
                        new MySqlParameter("@WireBundle", bundle){ MySqlDbType = MySqlDbType.Int32 }
                    };
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();
                    
                    if (hardwareP01 != null)// 输出查询结果
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//单位质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);                    
                    j++;
                    currentRow++;
                }
                //9.5 防护金具统计-跳线重锤片
                // ========== 1. 获取CheckBox状态 ==========
                bool isIncludeStartRow = Txstr01.Checked;  // _TxStr01勾选状态
                bool isIncludeEndRow = Txstr02.Checked;    // _TxStr02勾选状态

                // ========== 2. 实例化跳线重锤统计策略类 ==========
                var jumperCounterweightStrategy = new TxCounterweightStrategy(
                        StartTower.Text.Trim(),    // 起始塔号
                        EndTower.Text.Trim(),      // 终止塔号
                        isIncludeStartRow,         // _TxStr01是否勾选（控制起始行偏移）
                        isIncludeEndRow            // _TxStr02是否勾选（控制终止行偏移）
                    );

                Dictionary<string, double> jumperResult = jumperCounterweightStrategy.GetFinalResult(DG_Statistics);
                foreach (var item in jumperResult)
                {
                    string jumperKey = item.Key;
                    string[] keyParts = jumperKey.Split(new[] { "|#|" }, StringSplitOptions.RemoveEmptyEntries);
                    string bundle = keyParts.Length >= 1 ? keyParts[0] : "";    // 分裂数
                    string wire = keyParts.Length >= 2 ? keyParts[1] : "";       // 导线型号
                    int totalQty = Convert.ToInt32(Math.Round(item.Value)); // 转为整数（重锤片数无小数）
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "跳线串用重锤片");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, $"{bundle}*{wire}");  // 适用导线
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Model,Weight FROM hardware_protective WHERE Type = '悬垂串用重锤片' AND ApplicableWire = @ApplicableWire AND WireBundle = @WireBundle LIMIT 1";//查询参数
                    var parameters = new List<MySqlParameter>
                    {
                        new MySqlParameter("@ApplicableWire", wire),
                        new MySqlParameter("@WireBundle", bundle){ MySqlDbType = MySqlDbType.Int32 }
                    };
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();

                    if (hardwareP01 != null)// 输出查询结果
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//单位质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);
                    j++;
                    currentRow++;
                }

                //9.6 防护金具统计-导线接续管
                var wireSpliceCalcStrategy = new WireSpliceCalcStrategy(
                    StartTower.Text.Trim(),    // 起始塔号（第0列）
                    EndTower.Text.Trim()       // 终止塔号（第0列，所在行不含）
                );
                Dictionary<string, double> wireSpliceResult = wireSpliceCalcStrategy.GetFinalResult(DG_Statistics);
                List<(string Key, int Qty)> wireSpliceList = new List<(string, int)>();
                foreach (var item in wireSpliceResult)
                {
                    string SpliceKey = item.Key;       // 第5列不同数据
                    int totalQty = Convert.ToInt32(Math.Round(item.Value)); // 转为整数
                                                                            // 存储导线接续管数据
                    wireSpliceList.Add((SpliceKey, totalQty));

                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "接续管");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, SpliceKey);                    
                    string query = "SELECT Model,Weight FROM hardware_protective WHERE ApplicableWire = @Name AND Type = '接续管' LIMIT 1";//查询导地线对应的接续管型号和质量
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Name", SpliceKey) };
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();
                    if (hardwareP01 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);                    
                    j++;
                    currentRow++;
                }

                // 9.6.1 防护金具统计-导线补修管（数量=导线接续管的1/2）
                foreach (var spliceItem in wireSpliceList)
                {
                    string repairKey = spliceItem.Key;       // 复用接续管的Key
                    int repairQty = Convert.ToInt32(Math.Round(spliceItem.Qty / 2.0)); // 1/2并取整
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "补修管"); // 改为补修管
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, repairQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, repairKey);
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Model,Weight FROM hardware_protective WHERE ApplicableWire = @Name AND Type = '补修管' LIMIT 1";//查询导地线对应的补修管型号和质量
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Name", repairKey) };
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();
                    if (hardwareP01 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);
                    j++;
                    currentRow++;
                }

                //9.7 防护金具统计-地线接续管
                var BwireSpliceCalcStrategy = new BWireSpliceCalcStrategy(
                        StartTower.Text.Trim(),    // 起始塔号（第0列）
                        EndTower.Text.Trim()       // 终止塔号（第0列，所在行不含）
                    );

                Dictionary<string, double> BwireSpliceResult = BwireSpliceCalcStrategy.GetFinalResult(DG_Statistics);
                // 临时存储地线接续管数据（用于后续计算补修管）
                List<(string Key, int Qty)> BwireSpliceList = new List<(string, int)>();

                foreach (var item in BwireSpliceResult)
                {
                    string SpliceKey = item.Key;       // 第5列不同数据
                    int totalQty = Convert.ToInt32(Math.Round(item.Value)); // 转为整数
                    BwireSpliceList.Add((SpliceKey, totalQty));
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "接续管");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, SpliceKey);
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Model,Weight FROM hardware_protective WHERE ApplicableWire = @Name AND Type = '接续管' LIMIT 1";//查询导地线对应的接续管型号和质量
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Name", SpliceKey) };
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();
                    if (hardwareP01 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);
                    j++;
                    currentRow++;
                }

                // 9.7.1 防护金具统计-地线补修管（数量=地线接续管的1/2）
                foreach (var spliceItem in BwireSpliceList)
                {
                    string repairKey = spliceItem.Key;       // 复用接续管的Key
                    int repairQty = Convert.ToInt32(Math.Round(spliceItem.Qty / 2.0)); // 1/2并取整
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, itemNames.Length + 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "补修管"); // 改为补修管
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, repairQty);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=D{currentRow} * E{currentRow}");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, repairKey);
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Model,Weight FROM hardware_protective WHERE ApplicableWire = @Name AND Type = '补修管' LIMIT 1";//查询导地线对应的补修管型号和质量
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Name", repairKey) };
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<HardwProtect>();
                    if (hardwareP01 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, hardwareP01.Model ?? string.Empty); // 型号
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, hardwareP01.Weight);//质量kg
                    }
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);                    
                    j++;
                    currentRow++;
                }
                ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, "合计(kg)");
                ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, $"=SUM(F{markRow}:F{currentRow - 1})");
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:H{currentRow}", Excel.XlLineStyle.xlContinuous);//边框

                int otherMark = currentRow;
                ExcelHelper.SetCellValue(coverSheet, 3, 5, $"=(SUM(材料统计表!F{startMark}:F{endMark - 1})+材料统计表!F{otherMark})/ 材料统计表!B5/1000");//材料总质量
                currentRow++;
                string[,] TContent = new string[2, 1] 
                {
                    {"注：1.界面上第一行数据的后侧间隔棒和防振锤、最后一行数据的前侧间隔棒和防振锤，因无法取得其相数和分裂数信息，无法被统计。"},
                    {"      2.上表防护金具型号为数据库查询结果，仅供参考，请根据工程实际情况修改。"} 
                };
                ExcelHelper.SetRangeValue(xlWorkSheet, currentRow, 1, TContent.GetLength(0), TContent.GetLength(1), TContent);

                try
                {
                    tempRange = xlWorkSheet.Cells[currentRow, 1];
                    tempRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
                    tempRange = xlWorkSheet.Cells[currentRow + 1, 1];
                    tempRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignLeft;
                }
                finally
                {
                    ExcelHelper.ReleaseObject(tempRange);
                }
                //10 绝缘子统计
                currentRow += 3;
                string[,] T10Content = new string[2, 5] {
                    {"表10 绝缘子","","","",""},
                    {"分类", "材质", "型号", "数量(支or片)","备注"} };
                ExcelHelper.SetRangeValue(xlWorkSheet, currentRow, 1, T10Content.GetLength(0), T10Content.GetLength(1), T10Content);
                currentRow++;
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:E{currentRow}", Excel.XlLineStyle.xlContinuous);
                currentRow++;
                startMark = currentRow;
                //10.1导线绝缘子和跳线绝缘子统计
                var insulatorStrategy = new InsulatorStatisticsStrategy(
                    StartTower.Text.Trim(),    // 起始塔号
                    EndTower.Text.Trim(),      // 终止塔号
                    includeStart_Rear,        // 15/16列起始控制
                    includeEnd_Front,       // 21/22列终止控制
                    isIncludeStartRow,          // 37/38/43/44列起始控制
                    isIncludeEndRow           // 37/38/43/44列终止控制
                );
                // 获取合并后的绝缘子统计结果
                Dictionary<string, double> insulatorResult = insulatorStrategy.GetFinalResult(DG_Statistics);
    
                // Excel填充（和地线补修管的填充逻辑一致）
                foreach (var item in insulatorResult)
                {
                    string insulatorKey = item.Key;       // 材质_型号
                    int totalQty = Convert.ToInt32(Math.Round(item.Value)); // 转为整数

                    string[] keyParts = insulatorKey.Split(new[] { "|#|" }, StringSplitOptions.RemoveEmptyEntries);
                    string material = keyParts.Length >= 1 ? keyParts[0] : "";    // 绝缘子材质（第2列）
                    string model = keyParts.Length >= 2 ? keyParts[1] : "";       // 绝缘子型号（第3列）
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, "导线绝缘子");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, material);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, model);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:E{currentRow}", Excel.XlLineStyle.xlContinuous);
                    currentRow++;
                }

                //10.2 地线绝缘子统计
                var BwireinsulatorStrategy = new BwireInsulatorStatisticsStrategy(
                    startTower,                // 起始塔号
                    endTower,                  // 终止塔号
                    includeStart_Rear,         // 27/28列起始控制（RearStr01：√=起始行，否则+1）
                    includeEnd_Front           // 32/33列终止控制（FrontStr02：√=终止行，否则-1）
                );
                Dictionary<string, double> BwireinsulatorResult = BwireinsulatorStrategy.GetFinalResult(DG_Statistics);
                foreach (var item in BwireinsulatorResult)
                {
                    string insulatorKey = item.Key;       // 材质_型号
                    int totalQty = Convert.ToInt32(Math.Round(item.Value)); // 转为整数

                    string[] keyParts = insulatorKey.Split(new[] { "|#|" }, StringSplitOptions.RemoveEmptyEntries);
                    string material = keyParts.Length >= 1 ? keyParts[0] : "";    // 绝缘子材质（第2列）
                    string model = keyParts.Length >= 2 ? keyParts[1] : "";       // 绝缘子型号（第3列）

                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, "地线绝缘子");
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, material);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, model);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalQty);
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    // 加边框
                    ExcelHelper.SetBordersLine(xlWorkSheet, $"A{currentRow}:E{currentRow}", Excel.XlLineStyle.xlContinuous);
                    currentRow++;
                }

                endMark = currentRow;
                ExcelHelper.SetCellValue(coverSheet, 3, 6, $"=SUMIF(材料统计表!B{startMark}:B{endMark - 1},\"复合\",材料统计表!D{startMark}:D{endMark - 1})/材料统计表!B5");
                ExcelHelper.SetCellValue(coverSheet, 3, 7, $"=(SUMIF(材料统计表!B{startMark}:B{endMark - 1},\"瓷\",材料统计表!D{startMark}:D{endMark - 1})+SUMIF(材料统计表!B{startMark}:B{endMark - 1},\"玻璃\",材料统计表!D{startMark}:D{endMark - 1}) )/材料统计表!B5");
                currentRow++;

                // 11.  接地装置
                string[,] T11Content = new string[2, 11] {
                    {"表11 接地装置","","","","","","","","","",""},
                    {"序号", "类型", "型号", "数量(套)","每套水平接地体质量(kg)","每套垂直接地体质量(kg)","每套接地模块数量(块)","每套石墨接地体总长度(m)","每套接地总质量(kg)","每套土石方量(m3)","备注"} };
                ExcelHelper.SetRangeValue(xlWorkSheet, currentRow, 1, T11Content.GetLength(0), T11Content.GetLength(1), T11Content);
                currentRow++;
                string borderRange1 = $"A{currentRow}:K{currentRow}";
                ExcelHelper.SetBordersLine(xlWorkSheet, borderRange1, Excel.XlLineStyle.xlContinuous);
                currentRow++;

                startMark = currentRow;
                var groundMaterialStrategy = new GroundMaterialStatisticsStrategy(
                    StartTower.Text.Trim(),    // 起始塔号
                    EndTower.Text.Trim(),      // 终止塔号
                    TowerCheck01.Checked,      // 起始行控制（√=起始行，否则+1）
                    TowerCheck02.Checked       // 终止行控制（√=终止行，否则-1）
                );

                Dictionary<string, double> groundMaterialResult = groundMaterialStrategy.GetFinalResult(DG_Statistics);
                j = 0;
                // 3. Excel填充示例（和其他统计逻辑对齐）
                foreach (var item in groundMaterialResult)
                {
                    string materialModel = item.Key;          // 接地材料型号（第12列）
                    int totalCount = Convert.ToInt32(item.Value); // 累计个数
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 1, 1 + j);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 3, materialModel);
                    ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 4, totalCount);
                    ExcelHelper.SetCellNumberFormat(xlWorkSheet, currentRow, 4, "0");//设置小数位数
                    string query = "SELECT Type,RoundSteelGroundingWeight,AngleSteelGroundingWeight,GroundingModule‌Num,GraphiteGroundingLength,TotalWeight,Earthwork FROM ground_device WHERE Model = @materialModel LIMIT 1";//查询导地线对应的接续管型号和质量
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@materialModel", materialModel) };
                    GroundDevice groundDevice = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<GroundDevice>();
                    if (groundDevice != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 2, groundDevice.Type ?? string.Empty); // 类型
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 5, groundDevice.RoundSteelGroundingWeight); // 水平接地总质量kg
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 6, groundDevice.AngleSteelGroundingWeight); // 垂直接地总质量kg
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 7, groundDevice.GroundingModuleNum); // 接地模块数
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 8, groundDevice.GraphiteGroundingLength); // 石墨接地总长度
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 9, groundDevice.TotalWeight); // 总质量kg
                        ExcelHelper.SetCellValue(xlWorkSheet, currentRow, 10, groundDevice.Earthwork); // 土石方
                    }
                    string currentRowRange = string.Format("A{0}:K{0}", currentRow);
                    ExcelHelper.SetBordersLine(xlWorkSheet, currentRowRange, Excel.XlLineStyle.xlContinuous);
                    j++;
                    currentRow++;
                }
                endMark = currentRow;
                ExcelHelper.SetCellValue(coverSheet, 3, 12, $"=SUMPRODUCT(材料统计表!D{ startMark}:D{ endMark - 1}, 材料统计表!I{ startMark}:I{ endMark - 1})/ 材料统计表!B5/1000");
                currentRow++;

                // 12.  其他
                startMark = currentRow + 46;
                ExcelHelper.SetCellValue(coverSheet, 3, 13, $"=SUM(材料统计表!C{ startMark}:C{ startMark + 1})/ 材料统计表!B5");
                ExcelHelper.SetCellValue(coverSheet, 3, 14, $"=材料统计表!C{ startMark + 2}");
                ExcelHelper.SetCellValue(coverSheet, 3, 15, $"=SUM(材料统计表!C{ startMark + 3}:C{ startMark + 7})/ 材料统计表!B5");
                string[,] T12Content = new string[86, 5] {
                    {"表12 交叉跨越","","","",""},
                    {"跨越物分类", "跨越物", "次数", "回路数","备注"},
                    {"电力线","1000kV","","",""},
                    {"","±1100kV","","",""},
                    {"","±800kV","","",""},
                    {"","±660kV","","",""},
                    {"","±500kV","","",""},
                    {"","750kV","","",""},
                    {"","500kV","","",""},
                    {"","330kV","","",""},
                    {"","220kV","","",""},
                    {"","110kV","","",""},
                    {"","66kV","","",""},
                    {"","35kV","","",""},
                    {"","10kV","","",""},
                    {"","400V","","",""},
                    {"","220V","","",""},
                    {"通信线","通信线","","/",""},
                    {"铁路","高速铁路","","/",""},
                    {"","电气化铁路","","/",""},
                    {"","普通铁路","","/",""},
                    {"路","高速公路","","/",""},
                    {"","国道/城市主干道","","/",""},
                    {"","省道","","/",""},
                    {"","县道","","/",""},
                    {"","乡村水泥路","","/",""},
                    {"","碎石路","","/",""},
                    {"","土路","","/",""},
                    {"河流","一级通航","","/",""},
                    {"","一级通航","","/",""},
                    {"","二级通航","","/",""},
                    {"","三级通航","","/",""},
                    {"","四级通航","","/",""},
                    {"","五级通航","","/",""},
                    {"","六级通航","","/",""},
                    {"","七级通航","","/",""},
                    {"","八级通航","","/",""},
                    {"","不通航","","/","河宽>150m"},
                    {"","不通航","","/","河宽50~150m"},
                    {"管道","索道","","/",""},
                    {"","燃气管道","","/",""},
                    {"","石油管道","","/",""},
                    {"","其他","","/",""},
                    {"","","","",""},
                    {"表13 拆迁砍伐","","","",""},
                    {"类型","拆迁砍伐或补偿","数量","单位","备注"},
                    {"拆除房屋","主房","","m2",""},
                    {"","辅房","","m2",""},
                    {"树木","成片林","","km","按跨越处理"},
                    {"","成片林","","棵","砍伐"},
                    {"","苗圃","","棵",""},
                    {"","果园","","棵",""},
                    {"","零星树木","","棵",""},
                    {"","其他特殊树木","","棵",""},
                    {"青苗","","","亩",""},
                    {"厂矿企业","炸药库","","",""},
                    {"","养猪场","","",""},
                    {"","养鸭场","","",""},
                    {"","……","","",""},
                    {"三线迁改","110kV及以上线路","","km",""},
                    {"","10kV线","","km",""},
                    {"","低压线","","km",""},
                    {"","通信线","","km",""},
                    {"","道路","","km",""},
                    {"","水渠","","km",""},
                    {"其他","……","","",""},
                    {"","……","","",""},
                    {"","","","",""},
                    {"表14 监测警示设备","","","",""},
                    {"类型","","数量","单位","备注"},
                    {"监测设备","视频监测","","套",""},
                    {"","图像监测","","套",""},
                    {"","微气象监测","","套",""},
                    {"","覆冰监测","","套",""},
                    {"","分布式监测","","套",""},
                    {"","……","","套",""},
                    {"警示设备","航空警示球","","套",""},
                    {"","航空障碍灯","","套",""},
                    {"","","","",""},
                    {"表15 其他","","","",""},
                    {"分类","项目","数量","单位","备注"},
                    {"耐张线夹探伤","","","套",""},
                    {"防撞墩","","","基",""},
                    {"铁塔刷低可视漆","","","基",""},
                    {"……","","","",""},
                    {"注：以上表格请补充完善。","","","",""} 
                };
                ExcelHelper.SetRangeValue(xlWorkSheet, currentRow, 1, T12Content.GetLength(0), T12Content.GetLength(1), T12Content);

                string range1 = $"A{currentRow + 1}:E{currentRow + 42}";
                ExcelHelper.SetBordersLine(xlWorkSheet, range1, Excel.XlLineStyle.xlContinuous);

                // 所有背景色设置使用封装的SetRangeBackColor方法
                string colorRange1 = $"C{currentRow + 2}:C{currentRow + 42}";
                ExcelHelper.SetRangeBackColor(xlWorkSheet, colorRange1, Color.Yellow);

                string range2 = $"A{currentRow + 45}:E{currentRow + 66}";
                ExcelHelper.SetBordersLine(xlWorkSheet, range2, Excel.XlLineStyle.xlContinuous);

                string colorRange2 = $"C{currentRow + 46}:C{currentRow + 66}";
                ExcelHelper.SetRangeBackColor(xlWorkSheet, colorRange2, Color.Yellow);

                string range3 = $"A{currentRow + 69}:E{currentRow + 77}";
                ExcelHelper.SetBordersLine(xlWorkSheet, range3, Excel.XlLineStyle.xlContinuous);

                string colorRange3 = $"C{currentRow + 70}:C{currentRow + 77}";
                ExcelHelper.SetRangeBackColor(xlWorkSheet, colorRange3, Color.Yellow);

                string range4 = $"A{currentRow + 80}:E{currentRow + 84}";
                ExcelHelper.SetBordersLine(xlWorkSheet, range4, Excel.XlLineStyle.xlContinuous);

                string colorRange4 = $"C{currentRow + 81}:C{currentRow + 84}";
                ExcelHelper.SetRangeBackColor(xlWorkSheet, colorRange4, Color.Yellow);

                Program.UpdateLoginCount("生成材料统计表");//多少次生成材料统计表
                progressForm.Close();               
                MessageBox.Show("已生成“材料统计表”。\r\n1、请检查防护金具的型号参数和数量。\r\n2、请补充完善交叉跨越等内容。");
                keepExcelOpen = true; // 标记保留Excel
                xlApp.Visible = true;
                xlApp.DisplayAlerts = true; // 恢复Excel默认配置
            }
            catch (Exception ex)
            {                
                MessageBox.Show($"操作失败：{ex.Message}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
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

                // 4. 释放所有COM对象（按“子→父”顺序）
                ExcelHelper.ReleaseObject(tempRange);
                ExcelHelper.ReleaseObject(lastSheet);
                ExcelHelper.ReleaseObject(xlWorkSheet);
                ExcelHelper.ReleaseObject(coverSheet);
                ExcelHelper.ReleaseObject(xlWorkSheets);
                ExcelHelper.ReleaseObject(xlWorkBook);
                ExcelHelper.ReleaseObject(xlApp);

                // 5. 置空所有变量（切断托管引用）
                tempRange = null;
                lastSheet = null;
                xlWorkSheet = null;
                coverSheet = null;
                xlWorkSheets = null;
                xlWorkBook = null;
                xlApp = null;

                // 5. 强制垃圾回收（双层回收确保COM对象彻底释放）
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void 操作流程ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "操作流程与注意事项";
            string lblProcess =
                $"1.第1步需向界面中【材料统计用工程数据】表导入“工程数据_材料统计用”，格式为“.xls”“.xlsx”或“.xlsm”，其中需有名为“工程数据_材料统计用”的工作表，且表头行必须与界面中【材料统计用工程数据】表头行完全一致。" +
                $"\r\n" +
                $"\r\n2.“材料统计用工程数据”文件可在菜单上【第1步 生成工程数据表】用含有“本工程杆塔明细表”的excel生成，生成后请注意部分列需手动补充数据。" +
                $"\r\n" +
                $"\r\n3.如无“本工程杆塔明细表”，可在【第2步 导入工程数据_材料统计用】下拉菜单导出(或右键导出)界面中的“工程数据_材料统计用”，手动填写后再导入。" +
                $"\r\n" +
                $"\r\n4.“工程数据_材料统计用”导入成功后程序会自动检查数据格式，表头行变绿则该列无格式错误(但不代表内容没有错误)；表头行变红则该列有错误；表头行不变色则说明未检查该列。" +
                $"\r\n" +
                $"\r\n5.程序默认起点杆塔的前侧至终止杆塔的后侧所有内容都要统计，但允许对起点杆塔的后侧和终点杆塔的前侧进行选择。" +
                $"\r\n" +
                $"\r\n6.OPGW的统计需在OPGW材料统计功能模块中进行，本功能模块不支持。" +
                $"\r\n" +
                $"\r\n7.由于原始数据不全，所统计材料表难以统计跳线间隔棒等材料量、无法取得地形比例、交叉跨越等内容，需手动填写。";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }

        private void 第一步生成材料统计用工程数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }
    }
}

using System;
using System.Collections.Generic;
using MySql.Data.MySqlClient;
using OHLD.Common;
using OHLD.Model;
using OHLD.Model.Structure;
using Structure = OHLD.Model.Structure;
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
    public partial class XcstrSelection : Form
    {
        public static List<string> ProjDataHead = new List<string> { "杆塔编号", "塔型(直1耐2)", "杆塔型式", "呼高m", "档距m", "水平档距m", "垂直档距m", "代表档距m", "气象区", "地形",
                "是否为稀有覆冰区", "稀有覆冰气温℃", "稀有覆冰风速m/s", "稀有覆冰导线冰厚mm",  "导线计算平均对地高度m", "导线型号","导线挂点高差m", "导线分裂数", "导线安全系数", "导线平均运行张力系数", "防舞增重系数%" };
        public static List<string> TowerDataHead = new List<string> { "杆塔模块", "杆塔模块类别", "杆塔型号", "塔型(直1耐2)", "呼高m", "规划水平档距m", "规划垂直档距m", "中下导线距m", "上下导线距m", "地线支架高m" };
        public static List<string> insStrXcHead = new List<string> { "金具串型号", "绝缘子材质", "绝缘子型号", "绝缘子数量(片/肢)", "V串夹角(°)", "V串单联/I串整联强度(kN)" };
        public static List<string> insStrNzHead = new List<string> { "金具串型号", "绝缘子材质", "绝缘子型号", "绝缘子数量(片/肢)"};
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
                                                    "本塔前侧档是否为稀有覆冰，只能是‘是’或‘否’",
                                                    "本塔前侧档气温，如是否为稀有覆冰列为‘是’，则只能是数字，且不能为空",
                                                    "本塔前侧档风速，如是否为稀有覆冰列为‘是’，则只能是数字，且不能为空",
                                                    "本塔前侧档冰厚，如是否为稀有覆冰列为‘是’，则只能是数字，且不能为空",
                                                    "本塔前侧档高度，只能是数字，且不能为空",
                                                    "本塔前侧档导线型号，只能是数据库中有的导线型号",
                                                    "前侧塔挂点高度减本塔挂点高度",
                                                    "本塔前侧档导线分裂数，只能为正整数",
                                                    "本塔前侧档导线安全系数，只能是大于1的数字",
                                                    "本塔前侧档平均运行张力，只能是小于1的数字，例如0.25",
                                                    "本塔前侧档无防舞装置则为空或写0，有防舞装置，例：整体增重6%，则填6"
                                                };
        public static List<string> TowerDataPrompt = new List<string> { "可为空，例：5C1", "不能为空，例：SJ3-3", "", "只能是1或2", "填写数字,也可为空", "", "填写数字,也可为空", "比下相高度高一层的定为中相，如无填0，也可为空", "比下相高度高两层的定为上相，如无填0，也可为空", "指地线挂点至最上一层导线挂点的垂距" };
        public static List<string> DG_StrXcPrompt = new List<string> { "数据库数据，供选择使用", "数据库数据，供选择使用", "数据库数据，供选择使用", "数据库数据，供选择使用", "数据库数据，供选择使用", "数据库数据，供选择使用" };
        public static List<string> insStrXcPrompt = new List<string> { "本列只能全是V串或全是I串，不允许混用", "绝缘子材质：“复合”、“玻璃”、“瓷”", "绝缘子型号，只能是数据库中已有的型号", "每肢的绝缘子片数，只能是≥0的整数", "V串夹角，只能是≥0的数", "该列可不填写，程序会按绝缘子计算，例：采用300kN绝缘子的双联V串，强度为2*300=600kN" };
        public static List<string> insStrNzPrompt = new List<string> { "耐张串型号", "绝缘子材质：“复合”、“玻璃”、“瓷”", "绝缘子型号，只能是数据库中已有的型号", "每联的绝缘子片数，只能是≥0的整数",};
        public static List<string> XcstrSelectionResult1 = new List<string>
                                                {
                                                    "杆塔编号","塔型(直1耐2)","杆塔型式","呼高m","档距m","水平档距m", "垂直档距m", "代表档距m", "气象区","导线型号","导线分裂数",
                                                    "水平档距对应线长(m)","","","","","",
                                                    "垂直档距对应线长(m)","","","","","",
                                                    "导线水平荷载(kN)","","","","","",
                                                    "导线垂直荷载(kN)","","","","","",
                                                    "绝缘子串水平荷载(kN)","","","","","",
                                                    "绝缘子串垂直荷载(kN)","","","","","",
                                                    "绝缘子串安全系数","","","","","",
                                                    "绝缘子串单联最小强度计算值(kN)","","","","","",
                                                    "绝缘子串强度裕度","推荐最经济串型","","最大风偏","","备注"
                                                };
        public static List<string> XcstrSelectionResult2 = new List<string>
                                                {
                                                    "","","","","","", "", "", "","","",
                                                    "覆冰","最大风","平均温","断线","断联","稀有",
                                                    "覆冰","最大风","平均温","断线","断联","稀有",
                                                    "覆冰","最大风","平均温","断线","断联","稀有",
                                                    "覆冰","最大风","平均温","断线","断联","稀有",
                                                    "覆冰","最大风","平均温","断线","断联","稀有",
                                                    "覆冰","最大风","平均温","断线","断联","稀有",
                                                    "覆冰","最大风","平均温","断线","断联","稀有",
                                                    "覆冰","最大风","平均温","断线","断联","稀有",
                                                    "","串型","单联强度(kN)","度数(°)","是否超条件",""
                                                };
        public static List<string> GTMXBHeader = new List<string> {"杆塔编号", "塔位里程m", "塔位高程m", "杆塔型式", "杆塔呼高m", "桩号", "档距m", "参考线长m", "不含耐张串线长m", "水平档距m",
                "垂直档距m", "施工基面m", "耐张段长度/代表档距m", "转角度数", "接地型式", "导线金具串型", "导线金具串数", "导线绝缘子材质", "导线绝缘子型号", "导线绝缘子每肢片数",
                "跳线金具串型", "跳线金具串数量", "跳线绝缘子材质", "跳线绝缘子型号", "跳线绝缘子每肢片数", "地线金具串型", "地线金具串数量", "地线绝缘子材质", "地线绝缘子型号", "地线绝缘子每肢片数",
                "悬垂串重锤片数", "跳线串重锤片数", "导地线接头", "导线间隔棒数", "导线防振锤数", "地线防振锤数", "交叉跨越物", "气象区", "导线型号", "地线型号",
                "总相数", "转角/度", "转角/分", "转角/秒", "导线安全系数", "地线安全系数","单侧垂直档距m"};
        public int col_GTMXBHeader = GTMXBHeader.Count;



        /// <summary>
        /// 用于计算悬垂金具串数据表DG_insstrXc中所有的悬垂串参数
        /// </summary>
        public class XcstrRowData
        {
            public string StrType { get; set; }      // 金具串型号（Cells[0]）
            public double StrAngle { get; set; }    // V串夹角（Cells[4]）
            public string InsType { get; set; }     // 绝缘子型号（Cells[1]）
            public string InsMaterial { get; set; } // 绝缘子材质（Cells[2]）
            public int InsNum { get; set; }         // 绝缘子数量（Cells[3]）
            public Insulator InsObj { get; set; }   // 存储当前行的Insulator对象（用于取len/weight）
        }
        public XcstrSelection()
        {
            InitializeComponent();
            this.FormClosing += XcstrSelection_FormClosing;
            tabControl1.SelectedIndexChanged += TabControl1_SelectedIndexChanged;

            // 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.EnableDoubleBuffering(this.DG_ProjData);
            DataGridViewHelper.EnableDoubleBuffering(this.DG_TowerData);
            DataGridViewHelper.EnableDoubleBuffering(this.filterableDG_StrXc);
            DataGridViewHelper.EnableDoubleBuffering(this.filterableDG_InsXc);
            DataGridViewHelper.EnableDoubleBuffering(this.DG_insstrXc);
            DataGridViewHelper.EnableDoubleBuffering(this.filterableDG_StrNz);
            DataGridViewHelper.EnableDoubleBuffering(this.filterableDG_InsNz);
            DataGridViewHelper.EnableDoubleBuffering(this.DG_insstrNz);

            //datagridview添加行号
            DataGridViewHelper.AddRowNumbers(this.DG_ProjData);
            DataGridViewHelper.AddRowNumbers(this.DG_TowerData);
            DataGridViewHelper.AddRowNumbers(this.filterableDG_StrXc);
            DataGridViewHelper.AddRowNumbers(this.filterableDG_InsXc);
            DataGridViewHelper.AddRowNumbers(this.DG_insstrXc);
            DataGridViewHelper.AddRowNumbers(this.filterableDG_StrNz);
            DataGridViewHelper.AddRowNumbers(this.filterableDG_InsNz);
            DataGridViewHelper.AddRowNumbers(this.DG_insstrNz);
            RightClick();// 创建右键菜单
        }
        private bool isInitializing = true; // 标志变量
        private void XcstrSelection_Load(object sender, EventArgs e)
        {
            DataGridViewHelper.BindColumnTooltips(DG_ProjData, ProjDataPrompt);//给DataGridView每一列设置注释提醒
            DataGridViewHelper.BindColumnTooltips(DG_TowerData, TowerDataPrompt);//给DataGridView每一列设置注释提醒
            
            DataGridViewHelper.BindColumnTooltips(filterableDG_StrXc, DG_StrXcPrompt);//给DataGridView每一列设置注释提醒：数据库数据供选择
            DataGridViewHelper.BindColumnTooltips(filterableDG_InsXc, DG_StrXcPrompt);//给DataGridView每一列设置注释提醒：数据库数据供选择
            DataGridViewHelper.BindColumnTooltips(filterableDG_StrNz, DG_StrXcPrompt);//给DataGridView每一列设置注释提醒：数据库数据供选择
            DataGridViewHelper.BindColumnTooltips(filterableDG_InsNz, DG_StrXcPrompt);//给DataGridView每一列设置注释提醒：数据库数据供选择

            DataGridViewHelper.BindColumnTooltips(DG_insstrXc, insStrXcPrompt);//给DataGridView每一列设置注释提醒
            DataGridViewHelper.BindColumnTooltips(DG_insstrNz, insStrNzPrompt);//给DataGridView每一列设置注释提醒
            ProjVoltage.Text = Global.Config.ProInf.ProjVoltage;
            ProjVoltage.ReadOnly = true;//让这个ComboBox控件只读
            Grh.Items.Add("A");
            Grh.Items.Add("B");
            Grh.Items.Add("C");
            Grh.Items.Add("D");
            Grh.Text = Global.CalPara.Grh;//地面粗糙度

            this.Text = "导线悬垂串选型";
            List<string> myStringArray;
            string StrType;
            int Col;
            if (ProjVoltage.Text == "±800")
                V_str.Checked = true;
            else
                I_str.Checked = true;

            if (V_str.Checked == true)
            {
                StrType = "V型悬垂串";
                label7.Visible = true;
                VAngle.Visible = true;
                label10.Visible = true;
                VAngleAdd.Visible = true;

                VAngle.Minimum = 40;//设置V串夹角最大最小值
                VAngle.Maximum = 150;
                VAngle.Increment = 0.1M;//每次增减0.001
                VAngle.DecimalPlaces = 1;//3位小数
                VAngle.Value = 90;

                VAngleAdd.Minimum = 5;//设置V串夹角允许增加值的最大最小值
                VAngleAdd.Maximum = 10;
                VAngleAdd.Increment = 0.5M;//每次增减0.5
                VAngleAdd.DecimalPlaces = 1;//1位小数
                VAngleAdd.Value = 7.5M;
            }
            else
            {
                StrType = "I型悬垂串";
                label7.Visible = false;
                VAngle.Visible = false;
                label10.Visible = false;
                VAngleAdd.Visible = false;
            }
            safetyMargin.Minimum = 1;//设置安全裕度最大最小值
            safetyMargin.Maximum = 2;
            safetyMargin.Increment = 0.01M;//每次增减0.001
            safetyMargin.DecimalPlaces = 2;//3位小数
            safetyMargin.Value = 1.2M;

            InsNum.Minimum = 0;//设置每肢绝缘子片数最大最小值
            InsNum.Maximum = 300;
            InsNum.Value = 1;
            tabPage1.Text = "工程数据";
            tabPage4.Text = "杆塔数据";
            tabPage2.Text = "悬垂绝缘子串数据";
            tabPage3.Text = "耐张绝缘子串数据";            
            tabPage5.Text = "金具串机械强度安全系数";

            if (Global.CalPara.CodeVersion == "DLT 5582-2020") // 如果采用新国标DLT 5582-2020计算
                NewVersion.Checked = true;
            else
                OldVersion.Checked = true;

            NewVersion.Enabled = false;//无法点击修改，因为调用的函数都是直接从Global.CalPara.CodeVersion取得的，这里改了也没有用，影响不到调用的函数
            OldVersion.Enabled = false;//无法点击修改，因为调用的函数都是直接从Global.CalPara.CodeVersion取得的，这里改了也没有用，影响不到调用的函数

            // 1 连接本地数据库，填写工程数据相关参数
            string query = "SELECT * FROM xcstrselection_projdata";
            Col = 21;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, ProjDataHead, Col, DG_ProjData);
            foreach (DataGridViewColumn column in DG_ProjData.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }

            // 2 连接本地数据库，填写杆塔数据相关参数
            query = "SELECT * FROM xcstrselection_towerdata";
            Col = 10;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, TowerDataHead, Col, DG_TowerData);

            //3 连接云数据库，填写金具串和金具相关参数
            //悬垂串防注入
            query = "SELECT Model,Structuralstrength,Instype,Unitnum,Weight,Wireorbwire FROM insulator_string WHERE voltage = @Voltage AND Type = @StrType AND wire = '导线' ORDER BY Structuralstrength ASC";
            var para_strxc = new List<MySqlParameter>
            {
                new MySqlParameter("@Voltage", MySqlDbType.VarChar){Value = ProjVoltage.Text?.Trim() ?? string.Empty}, // 前端输入值做去空格+空值兜底
                new MySqlParameter("@StrType", MySqlDbType.VarChar){Value = StrType?.Trim() ?? string.Empty}
            };
            DataGridViewHelper.CloudToFDGV(query, "insulator_string", filterableDG_StrXc, para_strxc.ToArray());
            //绝缘子防注入
            query = "SELECT Model,Material,DestroyLoad,Weight FROM insulator WHERE voltage = @Voltage OR voltage IS NULL ORDER BY Model ASC";
            var para_ins = new List<MySqlParameter>
            {
                new MySqlParameter("@Voltage", MySqlDbType.VarChar){Value = ProjVoltage.Text?.Trim() ?? string.Empty} // 前端输入值做去空格+空值兜底
            };
            DataGridViewHelper.CloudToFDGV(query, "insulator", filterableDG_InsXc, para_ins.ToArray());
            // 4 连接本地数据库，填写金具串和金具相关参数
            query = "SELECT * FROM xcstrselection_insstr_xc";
            Col = 6;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, insStrXcHead, Col, DG_insstrXc);
            foreach (DataGridViewColumn column in DG_insstrXc.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }

            //耐张串防注入
            query = "SELECT Model,Structuralstrength,Instype,Unitnum,Weight,Wireorbwire FROM insulator_string WHERE voltage = @Voltage AND Type = '耐张串' AND wire = '导线' ORDER BY Structuralstrength ASC";
            DataGridViewHelper.CloudToFDGV(query, "insulator_string", filterableDG_StrNz, para_ins.ToArray());
            //耐张串绝缘子防注入
            query = "SELECT Model,Material,DestroyLoad,Weight FROM insulator WHERE voltage = @Voltage OR voltage IS NULL ORDER BY Model ASC";
            DataGridViewHelper.CloudToFDGV(query, "insulator", filterableDG_InsNz, para_ins.ToArray());
            // 8 连接本地数据库，填写金具串和金具相关参数
            query = "SELECT * FROM xcstrselection_insstr_nz";
            Col = 4;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, insStrNzHead, Col, DG_insstrNz);
            foreach (DataGridViewColumn column in DG_insstrNz.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }

            //调整个表宽度，美化界面
            DG_TowerData.Columns[0].Width = 100;   // 第1列宽度80
            DG_TowerData.Columns[1].Width = 120;   // 第1列宽度80
            DG_TowerData.Columns[2].Width = 170;   // 第1列宽度80
            DG_TowerData.Columns[3].Width = 120;   // 第1列宽度80
            DG_TowerData.Columns[4].Width = 120;   // 第1列宽度80
            DG_TowerData.Columns[5].Width = 120;   // 第1列宽度80
            DG_TowerData.Columns[6].Width = 120;   // 第1列宽度80
            DG_TowerData.Columns[7].Width = 120;   // 第1列宽度80
            DG_TowerData.Columns[8].Width = 120;   // 第1列宽度80
            DG_TowerData.Columns[9].Width = 120;   // 第1列宽度80

            filterableDG_StrXc.Columns[1].Width = 90;   // 第1列宽度80
            filterableDG_StrXc.Columns[2].Width = 80;   // 第1列宽度80
            filterableDG_StrXc.Columns[3].Width = 80;   // 第1列宽度80
            filterableDG_StrXc.Columns[4].Width = 80;   // 第1列宽度80

            filterableDG_StrNz.Columns[1].Width = 90;   // 第1列宽度80
            filterableDG_StrNz.Columns[2].Width = 80;   // 第1列宽度80
            filterableDG_StrNz.Columns[3].Width = 80;   // 第1列宽度80
            filterableDG_StrNz.Columns[4].Width = 80;   // 第1列宽度80

            DG_insstrNz.Columns[0].Width = 190;
            DG_insstrNz.Columns[2].Width = 80;
            DG_insstrNz.Columns[2].Width = 120;
            DG_insstrNz.Columns[3].Width = 120;
            StartTower.Items.Clear();
            // 确保DataGridView至少有数据
            if (DG_ProjData.Rows.Count > 1)
            {
                // 遍历从第2行到第10行
                for (int i = 1; i < DG_ProjData.Rows.Count - 1; i++)//因为第一个和最后一个塔缺少相邻塔的数据，所以无法做计算，所以i不是从零开始的，也不是到最后一个塔结束的
                {
                    // 假设第二列的数据是你想要添加到ComboBox的
                    string cellValue = DG_ProjData.Rows[i].Cells[0].Value.ToString();
                    // 添加到ComboBox
                    StartTower.Items.Add(cellValue);
                    EndTower.Items.Add(cellValue);
                }
                StartTower.Text = StartTower.Items[0].ToString();
                EndTower.Text = EndTower.Items[0].ToString();
            }

            StartTower.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            EndTower.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读

            //线路类型
            if ("一般线路".Equals(Global.CalPara.LineType))
                commonLine.Checked = true;
            else
                longspanLine.Checked = true;
            commonLine.Enabled = false;
            longspanLine.Enabled = false;
            //REM 绝缘子机械强度安全系数**************************
            coffMaxload_PIns.Text = Global.CalPara.coffMaxload_PIns.ToString();
            coffMaxload_RIns.Text = Global.CalPara.coffMaxload_RIns.ToString();
            coffEverydayload_Ins.Text = Global.CalPara.coffEverydayload_Ins.ToString();
            coffLinebreakage_Ins.Text = Global.CalPara.coffLinebreakage_Ins.ToString();
            coffStrbreakage_Ins.Text = Global.CalPara.coffStrbreakage_Ins.ToString();
            coffRare_Ins.Text = Global.CalPara.coffRare_Ins.ToString();

            coffMaxload_PIns.Enabled = false;
            coffMaxload_RIns.Enabled = false;
            coffEverydayload_Ins.Enabled = false;
            coffLinebreakage_Ins.Enabled = false;
            coffStrbreakage_Ins.Enabled = false;
            coffRare_Ins.Enabled = false;

            //REM 金具机械强度安全系数**************************
            coffMaxload_Hardw.Text = Global.CalPara.coffMaxload_Hardw.ToString();
            coffEverydayload_Hardw.Text = Global.CalPara.coffEverydayload_Hardw.ToString();
            coffLinebreakage_Hardw.Text = Global.CalPara.coffLinebreakage_Hardw.ToString();
            coffStrbreakage_Hardw.Text = Global.CalPara.coffStrbreakage_Hardw.ToString();
            coffRare_Hardw.Text = Global.CalPara.coffRare_Hardw.ToString();

            coffMaxload_Hardw.Enabled = false;
            coffEverydayload_Hardw.Enabled = false;
            coffLinebreakage_Hardw.Enabled = false;
            coffStrbreakage_Hardw.Enabled = false;
            coffRare_Hardw.Enabled = false;

            // 2. 设置的对齐方式（水平+垂直居中）
            filterableDG_StrNz.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            filterableDG_InsNz.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            isInitializing = false; // 初始化完成后设为false
        }
        private void StartTower_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isInitializing) return; // 初始化期间直接返回
            if (StartTower.Text != "")
            { EndTower.Text = StartTower.Text; }
        }
        private void V_str_CheckedChanged(object sender, EventArgs e)
        {
            if (isInitializing) return; // 初始化期间直接返回
            string StrType;
            if (V_str.Checked == true)
            {
                StrType = "V型悬垂串";
                label7.Visible = true;
                VAngle.Visible = true;
                label10.Visible = true;
                VAngleAdd.Visible = true;

                VAngle.Minimum = 60;//设置V串夹角最大最小值
                VAngle.Maximum = 150;
                VAngle.Increment = 0.1M;//每次增减0.001
                VAngle.DecimalPlaces = 1;//1位小数
                VAngle.Value = 90;

                VAngleAdd.Minimum = 5;//设置V串夹角允许增加值的最大最小值
                VAngleAdd.Maximum = 10;
                VAngleAdd.Increment = 0.5M;//每次增减0.5
                VAngleAdd.DecimalPlaces = 1;//1位小数
                VAngleAdd.Value = 7.5M;
            }
            else
            {
                StrType = "I型悬垂串";
                label7.Visible = false;
                VAngle.Visible = false;
                label10.Visible = false;
                VAngleAdd.Visible = false;
            }

            //悬垂串防注入
            string query = "SELECT Model,Structuralstrength,Instype,Unitnum,Weight,Wireorbwire FROM insulator_string WHERE voltage = @Voltage AND Type = @StrType AND wire = '导线' ORDER BY Structuralstrength ASC";
            var para_strxc = new List<MySqlParameter>
            {
                new MySqlParameter("@Voltage", MySqlDbType.VarChar){Value = ProjVoltage.Text?.Trim() ?? string.Empty}, // 前端输入值做去空格+空值兜底
                new MySqlParameter("@StrType", MySqlDbType.VarChar){Value = StrType?.Trim() ?? string.Empty}
            };
            DataGridViewHelper.CloudToFDGV(query, "insulator_string", filterableDG_StrXc, para_strxc.ToArray());
        }
        private void XcstrSelection_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中
        {
            if (isInitializing) return; // 初始化期间直接返回
            // 弹出确认对话框
            DialogResult result = MessageBox.Show("退出前是否保存“工程数据”表、“悬垂金具绝缘子串”、“耐张金具绝缘子串”表的数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            switch (result)
            {
                case DialogResult.Yes:
                    // 执行保存操作
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_ProjData, "xcstrselection_projdata", Global.LocalConnectionString);
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_insstrXc, "xcstrselection_insstr_xc", Global.LocalConnectionString);
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_insstrNz, "xcstrselection_insstr_nz", Global.LocalConnectionString);
                    MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
                case DialogResult.Cancel:
                    // 取消关闭操作
                    e.Cancel = true;
                    return;
            }
        }
        private void 导入工程数据ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            string sheetName = "工程数据_悬垂串选型用";//导入的表名称

            bool importSuccess = ExcelHelper.ImportExcel(sheetName, ProjDataHead, DG_ProjData);
            if (!importSuccess)
            {
                return;
            }

            foreach (DataGridViewColumn column in DG_ProjData.Columns)//不允许按列排序
            {
                column.SortMode = DataGridViewColumnSortMode.NotSortable;
            }
            StartTower.Items.Clear();
            EndTower.Items.Clear();
            Application.DoEvents();

            //3将ProjDt导入到界面上的DataGridView
            tabControl1.SelectedTab = tabPage1;//切换到第1个选项卡                

            if (DG_ProjData.Rows.Count > 1)
            {
                // 遍历从第2行到最后一行将杆塔编号导入StartTower.Text和EndTower.Text
                for (int i = 1; i < DG_ProjData.Rows.Count - 1; i++)//因为第一个和最后一个塔缺少相邻塔的数据，所以无法计算，所以i不是从零开始的，也不是到最后一个塔结束的
                {
                    // 假设第二列的数据是你想要添加到ComboBox的
                    string cellValue = DG_ProjData.Rows[i].Cells[0].Value.ToString();
                    // 添加到ComboBox
                    StartTower.Items.Add(cellValue);
                    EndTower.Items.Add(cellValue);
                }
                StartTower.Text = StartTower.Items[0].ToString();
                EndTower.Text = EndTower.Items[0].ToString();
            }
            
            bool isDataValid = CheckProjData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }

        }

        private void 检查工程数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckProjData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }
        private void 导出工程数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("工程数据_悬垂串选型用", DG_ProjData);
        }

        private void 导入绝缘子串参数ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string sheetName = "绝缘子串参数_悬垂串选型用";//导入的表名称
            ImportExcel(sheetName, insStrXcHead, DG_insstrXc);//这里专门写了一个ImportExcel方法,和ExcelHelper其中的ImportExcel方法区别在于，这个方法保证第一列不能有重复项，这样能保障金具串列没有重复项。
            CheckXcStrData();

        }

        private void 检查绝缘子串参数ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            CheckXcStrData();// 添加检查逻辑
            MessageBox.Show("检查完毕，如有标红色单元格请手动修改，或修改Excel表后重新导入");
        }

        private void 导出绝缘子串参数ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("绝缘子串参数_悬垂串选型用", DG_insstrXc);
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
                Remark00.Text = "注：上表“代表档距”及其之后的列，如无特殊说明，均指该塔前侧的参数。";
            }
            // 可根据需要添加其他选项卡切换时的文本设置逻辑
            else if (tabControl1.SelectedTab == tabPage2)
            {
                Remark00.Text = "注：1.悬垂串拟用串型：请分别选中金具串整行数据、绝缘子整行数据后点“-->”载入；\n    2.也可在右侧表格鼠标右键，导出表格填写再导入表格，但必须保证填写正确";
            }
            else if (tabControl1.SelectedTab == tabPage3)
            {
                Remark00.Text = "注：1.耐张串拟用串型：请分别选中金具串整行数据、绝缘子整行数据后点“-->”载入；\n    2.耐张串用来计算垂直档距，只允许选一个，如工程实际有多种串，建议选最重最长的串";
                Remark00.Visible = true;
            }
            else if (tabControl1.SelectedTab == tabPage5)
            {
                Remark00.Text = "注：如需修改上表数据，请到主界面、计算公式设置、金具串机械强度安全系数界面修改后重新打开本界面";
                Remark00.Visible = true;
            }
            else
            { Remark00.Visible = false; }
        }
        /// <summary>
        /// DataGridView分配右键菜单
        /// </summary>
        private void RightClick()
        {
            ContextMenuStrip contextMenu1 = new ContextMenuStrip();
            ToolStripMenuItem importProjItem = new ToolStripMenuItem("导入工程数据");
            ToolStripMenuItem checkProjItem = new ToolStripMenuItem("检查工程数据");
            ToolStripMenuItem exportProjItem = new ToolStripMenuItem("导出工程数据");
            ToolStripMenuItem SaveProjItem = new ToolStripMenuItem("保存");

            contextMenu1.Items.AddRange(new ToolStripItem[] { importProjItem, checkProjItem, exportProjItem, SaveProjItem });
            DG_ProjData.ContextMenuStrip = contextMenu1;// 为DataGridView分配右键菜单

            importProjItem.Click += (sender, e) =>
            {
                string sheetName = "工程数据_悬垂串选型用";//导入的表名称
                bool importSuccess = ExcelHelper.ImportExcel(sheetName, ProjDataHead, DG_ProjData);
                if (!importSuccess)
                {
                    return;
                }
                tabControl1.SelectedTab = tabPage1;//切换到第1个选项卡              
                foreach (DataGridViewColumn column in DG_ProjData.Columns)//不允许按列排序
                {
                    column.SortMode = DataGridViewColumnSortMode.NotSortable;
                }
                bool isDataValid = CheckProjData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };// 这里添加导入逻辑
            checkProjItem.Click += (sender, e) =>
            {
                bool isDataValid = CheckProjData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };

            exportProjItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("工程数据_悬垂串选型用", DG_ProjData); };// 这里添加导出逻辑
            SaveProjItem.Click += (sender, e) => {
                DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_ProjData, "xcstrselection_projdata", Global.LocalConnectionString);
            };//添加保存逻辑

            ContextMenuStrip contextMenu2 = new ContextMenuStrip();
            ToolStripMenuItem importTowerItem = new ToolStripMenuItem("导入杆塔数据");
            ToolStripMenuItem checkTowerItem = new ToolStripMenuItem("检查杆塔数据");
            ToolStripMenuItem exportTowerItem = new ToolStripMenuItem("导出杆塔数据");
            ToolStripMenuItem SaveTowerItem = new ToolStripMenuItem("保存");
            contextMenu2.Items.AddRange(new ToolStripItem[] { importTowerItem, checkTowerItem, exportTowerItem, SaveTowerItem });// 将菜单项添加到菜单中
            DG_TowerData.ContextMenuStrip = contextMenu2;// 为DataGridView分配右键菜单

            importTowerItem.Click += (sender, e) =>
            {
                string sheetName = "杆塔参数_悬垂串选型用";
                bool importSuccess = ExcelHelper.ImportExcel(sheetName, TowerDataHead, DG_TowerData);
                if (!importSuccess)
                {
                    return;
                }
                
                bool isDataValid = CheckTowerData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };// 添加导入逻辑
            checkTowerItem.Click += (sender, e) =>
            {
                bool isDataValid = CheckTowerData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };
            exportTowerItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("杆塔参数_悬垂串选型用", DG_TowerData); };//添加导出逻辑
            SaveTowerItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerData, "xcstrselection_towerdata", Global.LocalConnectionString); };//添加保存逻辑                                                                                                  //

            ContextMenuStrip contextMenu3 = new ContextMenuStrip();
            ToolStripMenuItem importStrItem = new ToolStripMenuItem("导入悬垂绝缘子串数据");
            ToolStripMenuItem checkStrItem = new ToolStripMenuItem("检查悬垂绝缘子串数据");
            ToolStripMenuItem exportStrItem = new ToolStripMenuItem("导出悬垂绝缘子串数据");
            ToolStripMenuItem SaveStrItem = new ToolStripMenuItem("保存");
            ToolStripMenuItem DeleteRowStrItem = new ToolStripMenuItem("删除该行");
            contextMenu3.Items.AddRange(new ToolStripItem[] { importStrItem, checkStrItem, exportStrItem, SaveStrItem, DeleteRowStrItem });// 将菜单项添加到菜单中
            DG_insstrXc.ContextMenuStrip = contextMenu3;// 为DataGridView分配右键菜单

            importStrItem.Click += (sender, e) =>
            {
                string sheetName = "绝缘子串参数_悬垂串选型用";//导入的表名称
                ImportExcel(sheetName, insStrXcHead, DG_insstrXc);
                CheckXcStrData();
            };// 添加导入逻辑
            checkStrItem.Click += (sender, e) =>
            {
                CheckXcStrData();// 添加检查逻辑
                MessageBox.Show("检查完毕，如有标红色单元格请手动修改，或修改Excel表后重新导入");
            };
            exportStrItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("绝缘子串参数_悬垂串选型用", DG_insstrXc); };//添加导出逻辑
            SaveStrItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_insstrXc, "xcstrselection_insstr_xc", Global.LocalConnectionString); };//添加保存逻辑                                                                                                  //
            DeleteRowStrItem.Click += (sender, e) => { DG_StrDeleteRow(DG_insstrXc, "xcstrselection_insstr_xc"); };

            ContextMenuStrip contextMenu4 = new ContextMenuStrip();
            ToolStripMenuItem SaveNzStrItem = new ToolStripMenuItem("保存");
            ToolStripMenuItem DeleteRowNzStrItem = new ToolStripMenuItem("删除该行");
            contextMenu4.Items.AddRange(new ToolStripItem[] { SaveNzStrItem, DeleteRowNzStrItem });// 将菜单项添加到菜单中
            DG_insstrNz.ContextMenuStrip = contextMenu4;// 为DataGridView分配右键菜单
            SaveNzStrItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_insstrNz, "xcstrselection_insstr_nz", Global.LocalConnectionString); };//添加保存逻辑                                                                                                  //
            DeleteRowNzStrItem.Click += (sender, e) => { DG_StrDeleteRow(DG_insstrNz, "xcstrselection_insstr_nz"); };
        }
        /// <summary>
        /// 检查悬垂金具串参数
        /// </summary>
        private void CheckXcStrData()
        {
            bool jud_strModel;//金具串型号
            bool jud_insMaterial = false;//绝缘子材质
            bool jud_insModel;//绝缘子型号
            bool jud_insNum = false;//绝缘子数量(片/肢)
            bool jud_strAngle = false;//V串夹角(°)

            // 禁用视觉样式以确保自定义颜色生效
            DG_insstrXc.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage2;//切换到第1个选项卡

            //金具串型号和绝缘子型号校验
            jud_strModel = DataGridViewHelper.CheckColumnDataExists(cols: 0, dataGridView: DG_insstrXc, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_insModel = DataGridViewHelper.CheckColumnPairExists(col1: 1, col2: 2, dataGridView: DG_insstrXc, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");
            
            string SModel = DG_insstrXc.Rows[0].Cells[0].Value.ToString();
            string query = "SELECT Type FROM insulator_string WHERE Model = @Model";
            var parameters = new List<MySqlParameter> { new MySqlParameter("@Model", SModel) }; // 构造 MySQL 参数对象                
            InsulatorString insulatorString = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<InsulatorString>();

            for (int i = 1; i < DG_insstrXc.Rows.Count; i++)//绝缘子片数和V串夹角的判断
            {
                string otherModel = DG_insstrXc.Rows[i].Cells[0].Value.ToString();
                string query01 = "SELECT Type FROM insulator_string WHERE Model = @Model";
                // 2. 左侧查询：同样转成 MySqlParameter 数组
                var parameters01 = new List<MySqlParameter> { new MySqlParameter("@Model", otherModel) };
                InsulatorString insulatorStringother = Global.dbSystem.GetDataTable(query01, parameters01.ToArray()).ToSingleModel<InsulatorString>();

                if (insulatorString.Type != insulatorStringother.Type)
                {
                    DG_insstrXc.Columns[5].HeaderCell.Style.BackColor = Color.Red;
                    DG_insstrXc.Rows[i].Cells[0].Style.BackColor = Color.Red;// 设置背景色为红色
                    MessageBox.Show($"右侧表中不允许既有'{insulatorString.Type}'，又有'{insulatorStringother.Type}'，请修改后重新开始", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            jud_insNum = DataGridViewHelper.ValidatePositiveIntegerCellWithoutBlank(dataGridView: DG_insstrXc, 3);// 调用通用方法校验 绝缘子片数，必须是整数（单元格3）
            if (insulatorString.Type == "V型悬垂串")//如果是V串，则必须有V串夹角
            {
                jud_strAngle = DataGridViewHelper.ValidateNonNegativeDoubleCellWithoutBlank(dataGridView: DG_insstrXc, 4);// 调用通用方法校验 V串夹角（单元格4）
            }
            
            if (jud_strModel)
            {
                MessageBox.Show("数据库中没有对应金具串，请修改");
            }

            if (jud_insMaterial|| jud_insModel)
            {
                MessageBox.Show("数据库中没有对应这种材质的绝缘子，请修改");
                DG_insstrXc.Columns[1].HeaderCell.Style.BackColor = Color.Red;
                DG_insstrXc.Columns[2].HeaderCell.Style.BackColor = Color.Red;
            }

            if (jud_insNum)
            {
                MessageBox.Show("绝缘子片数只能为数字或为空(为空默认为0)，请修改");
            }

            if (jud_strAngle)
            {
                MessageBox.Show("如为V串，V串夹角度数为必填项且必须是数字，请修改");
            }


        }

        private void CheckNzStrData()
        {
            bool jud_strModel;//金具串型号
            bool jud_insMaterial = false;//绝缘子材质
            bool jud_insModel;//绝缘子型号
            bool jud_insNum = false;//绝缘子数量(片/肢)

            // 禁用视觉样式以确保自定义颜色生效
            DG_insstrNz.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage3;//切换到第1个选项卡

            //金具串型号和绝缘子型号校验
            jud_strModel = DataGridViewHelper.CheckColumnDataExists(cols: 0, dataGridView: DG_insstrNz, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_insModel = DataGridViewHelper.CheckColumnPairExists(col1: 1, col2: 2, dataGridView: DG_insstrNz, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");

            if (jud_strModel == true)
            {
                DG_insstrNz.Columns[0].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                MessageBox.Show("数据库中没有对应金具串，请修改");
            }
            else
            { DG_insstrNz.Columns[0].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            if (jud_insMaterial == true || jud_insModel == true)
            {
                DG_insstrNz.Columns[1].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                DG_insstrNz.Columns[2].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                MessageBox.Show("数据库中没有对应绝缘子，请修改");
            }
            else
            {
                DG_insstrNz.Columns[1].HeaderCell.Style.BackColor = Color.LightGreen;// 设置背景颜色为绿色
                DG_insstrNz.Columns[2].HeaderCell.Style.BackColor = Color.LightGreen;// 设置背景颜色为绿色
            }  
            object cellValue = DG_insstrNz.Rows[0].Cells[3].Value;
            if (!TowerLoad.IsNumeric(cellValue.ToString()))// 绝缘子片数，如果不是数字(为空也不行)
            {
                jud_insNum = true;
                DG_insstrNz.Rows[0].Cells[3].Style.BackColor = Color.Red;// 设置背景色为红色                    
                DG_insstrNz.Columns[3].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                MessageBox.Show("绝缘子片数为必填项且必须是数字，请修改");
            }
            else
            {
                DG_insstrNz.Columns[3].HeaderCell.Style.BackColor = Color.LightGreen; // 设置背景颜色为绿色
                DG_insstrNz.Rows[0].Cells[3].Style.BackColor = Color.White; // 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的
            }

            if (jud_insNum == true)
            {
                DG_insstrNz.Columns[3].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                MessageBox.Show("绝缘子片数只能为数字或为空(为空默认为0)，请修改");
            }
            else
            { DG_insstrNz.Columns[3].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
        }

        private bool CheckProjData()
        {
            bool jud_TowerNum = false;//0杆塔编号
            bool jud_TowerType = false;//1塔型
            bool jud_TowerModel = false;//2杆塔型号
            bool jud_PracticalH = false;//3呼高m
            bool jud_Span = false;//4档距
            bool jud_Hs = false;//5水平档距m
            bool jud_Vs = false;//6垂直档距m
            bool jud_RulingSpan = false;//7代表档距m
            bool jud_WeatherName = false;//8气象区
            bool jud_Terrain = false;//9地形
            bool jud_RareIceArea = false;//10是否为稀有覆冰区
            bool jud_RareIceArea_Temp = false;//11稀有覆冰气温
            bool jud_RareIceArea_Wind = false;//12稀有覆冰风速m/s
            bool jud_RareIceArea_WireIceThickness = false;//13稀有覆冰导线冰厚mm
            bool jud_WireHjz = false;//14导线计算平均对地高度
            bool jud_WireName = false;//15导线型号
            bool jud_WireHeightDifference = false;//16导线挂线点高差
            bool jud_WireBundle = false;//17导线分列数
            bool jud_Wirefsafety = false;//18导线安全系数
            bool jud_WireEverydayTension = false;//19导线平均运行张力系数
            bool jud_Galloping_weight = false;//20防舞增重系数 %

            // 禁用视觉样式以确保自定义颜色生效
            DG_ProjData.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage1;//切换到第1个选项卡
            //气象区名称校验
            jud_WeatherName = DataGridViewHelper.CheckColumnDataExists(cols: 8, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "weather", columnName: "WeatherName");
            jud_WireName = DataGridViewHelper.CheckColumnDataExists(cols: 15, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "wire", columnName: "name");
            
            for (int i = 0; i < DG_ProjData.Rows.Count; i++)//如下几列，从第一行到最后一行都不能为空
            {
                object cellValue = DG_ProjData.Rows[i].Cells[0].Value;
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))// 杆塔编号，如果为空报警
                {
                    DG_ProjData.Rows[i].Cells[0].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerNum = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[0].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的

                cellValue = DG_ProjData.Rows[i].Cells[1].Value;//塔型，如果为空报警
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()) || (cellValue.ToString() != "1" && cellValue.ToString() != "2"))// 杆塔类型，如果为空或（不等于1也不等于2）
                {
                    DG_ProjData.Rows[i].Cells[1].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerType = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[1].Style.BackColor = Color.White; }

                cellValue = DG_ProjData.Rows[i].Cells[2].Value;// 杆塔型号，如果为空报警
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))
                {
                    DG_ProjData.Rows[i].Cells[2].Style.BackColor = Color.Red;
                    jud_TowerModel = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[2].Style.BackColor = Color.White; }

                cellValue = DG_ProjData.Rows[i].Cells[3].Value;//呼高，如果不是数字或如果为空报警
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_ProjData.Rows[i].Cells[3].Style.BackColor = Color.Red;
                    jud_PracticalH = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[3].Style.BackColor = Color.White; }
            

                if (i != DG_ProjData.Rows.Count - 1)//如下几列，从第1行到倒数第2行都不能为空，倒数第1行可以为空
                {
                    cellValue = DG_ProjData.Rows[i].Cells[4].Value;//档距，如果不是数字或如果为空，报警
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[4].Style.BackColor = Color.Red;
                        jud_Span = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[4].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[5].Value;//水平档距，如果不是数字或如果为空，报警
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        if (i != 0)
                        {
                            DG_ProjData.Rows[i].Cells[5].Style.BackColor = Color.Red;
                            jud_Hs = true;
                        }
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[5].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[6].Value;
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))//垂直档距，如果不是数字或如果为空，报警
                    {
                        if (i != 0)
                        {
                            DG_ProjData.Rows[i].Cells[6].Style.BackColor = Color.Red;
                            jud_Vs = true;
                        }
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[6].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[7].Value;//代表档距，如果不是数字或如果为空，报警
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[7].Style.BackColor = Color.Red;
                        jud_RulingSpan = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[7].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[8].Value;//气象区，如果不是数字或如果为空，报警
                    if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[8].Style.BackColor = Color.Red;
                        jud_WeatherName = true;
                    }


                    cellValue = DG_ProjData.Rows[i].Cells[9].Value;//地形，如果为空或（不是平丘也不是山地），报警
                    if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()) || (cellValue.ToString() != "山地" && cellValue.ToString() != "平丘"))// 检查单元格的值是否为数字
                    {
                        DG_ProjData.Rows[i].Cells[9].Style.BackColor = Color.Red;
                        jud_Terrain = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[9].Style.BackColor = Color.White; }


                    cellValue = DG_ProjData.Rows[i].Cells[10].Value;//稀有覆冰区段，如果为空或（不是“是”也不是“否”），报警
                    if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()) || (cellValue.ToString() != "是" && cellValue.ToString() != "否"))
                    {
                        DG_ProjData.Rows[i].Cells[10].Style.BackColor = Color.Red;
                        jud_RareIceArea = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[10].Style.BackColor = Color.White; }

                    object cellValue01 = DG_ProjData.Rows[i].Cells[11].Value;
                    object cellValue02 = DG_ProjData.Rows[i].Cells[12].Value;
                    object cellValue03 = DG_ProjData.Rows[i].Cells[13].Value;
                    if (cellValue.ToString() == "是")// 如果是稀有覆冰区段，则需要检查其后3个单元格的值是否为数字
                    {
                        if (!TowerLoad.IsNumeric(cellValue01.ToString()))// 温度，如果不是数字
                        {
                            DG_ProjData.Rows[i].Cells[11].Style.BackColor = Color.Red;
                            jud_RareIceArea_Temp = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[11].Style.BackColor = Color.White; }

                        if (!TowerLoad.IsNumeric(cellValue02.ToString()))// 风速，如果不是数字
                        {
                            DG_ProjData.Rows[i].Cells[12].Style.BackColor = Color.Red;
                            jud_RareIceArea_Wind = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[12].Style.BackColor = Color.White; }

                        if (!TowerLoad.IsNumeric(cellValue03.ToString()))// 冰厚，如果不是数字
                        {
                            DG_ProjData.Rows[i].Cells[13].Style.BackColor = Color.Red;
                            jud_RareIceArea_WireIceThickness = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[13].Style.BackColor = Color.White; }

                    }
                    cellValue = DG_ProjData.Rows[i].Cells[14].Value;//导线平均计算高度，如果不是数字或如果为空，报警
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[14].Style.BackColor = Color.Red;
                        jud_WireHjz = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[14].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[15].Value;
                    if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))//导线型号，如果为空
                    {
                        DG_ProjData.Rows[i].Cells[15].Style.BackColor = Color.Red;// 设置背景色为红色
                        jud_TowerNum = true;
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[16].Value;//导线挂点高差，如果不是数字或如果为空，报警
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[16].Style.BackColor = Color.Red;
                        jud_WireHeightDifference = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[16].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[17].Value;//导线分裂数，如果不是数字，或是数字但数字为负数，或如果为空，报警
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[17].Style.BackColor = Color.Red;
                        jud_WireBundle = true;
                    }
                    else
                    {
                        if (Convert.ToInt32(cellValue) <= 0)
                        {
                            DG_ProjData.Rows[i].Cells[17].Style.BackColor = Color.Red;
                            jud_WireBundle = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[17].Style.BackColor = Color.White; }
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[18].Value;//导线安全系数，如果不是数字，或是数字但数字为负数，或如果为空，报警
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[18].Style.BackColor = Color.Red;
                        jud_Wirefsafety = true;
                    }
                    else
                    {
                        if (Convert.ToInt32(cellValue) <= 0)
                        {
                            DG_ProjData.Rows[i].Cells[18].Style.BackColor = Color.Red;
                            jud_WireBundle = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[18].Style.BackColor = Color.White; }
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[19].Value;//导线平均运行张力系数，如果不是数字或是数字大于1或小于0，或如果为空，报警
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[19].Style.BackColor = Color.Red;
                        jud_WireEverydayTension = true;
                    }
                    else
                    {
                        if (Convert.ToDouble(cellValue) >= 1 || Convert.ToDouble(cellValue) <= 0)
                        {
                            DG_ProjData.Rows[i].Cells[19].Style.BackColor = Color.Red;
                            jud_WireEverydayTension = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[19].Style.BackColor = Color.White; }
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[20].Value;//防舞增重系数 %，如果不是空，且不是数字
                    if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))// 可为空
                    {
                        DG_ProjData.Rows[i].Cells[20].Style.BackColor = Color.White;
                    }
                    else
                    {
                        if (!TowerLoad.IsNumeric(cellValue.ToString()))
                        {
                            DG_ProjData.Rows[i].Cells[20].Style.BackColor = Color.Red;
                            jud_Galloping_weight = true; 
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[20].Style.BackColor = Color.White; }
                    }
                }
            else
                {
                    DG_ProjData.Rows[i].Cells[4].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[5].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[6].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[7].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[8].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[9].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[10].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[11].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[12].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[13].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[14].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[15].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[16].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[17].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[18].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[19].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[20].Style.BackColor = Color.White;
                }
            }

            if (jud_TowerNum == true)
            {
                DG_ProjData.Columns[0].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[0].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TowerType == true)
            {
                DG_ProjData.Columns[1].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[1].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TowerModel == true)
            {
                DG_ProjData.Columns[2].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[2].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_PracticalH == true)
            {
                DG_ProjData.Columns[3].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[3].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Span == true)
            {
                DG_ProjData.Columns[4].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[4].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Hs == true)
            {
                DG_ProjData.Columns[5].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[5].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Vs == true)
            {
                DG_ProjData.Columns[6].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[6].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RulingSpan == true)
            {
                DG_ProjData.Columns[7].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[7].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WeatherName == true)
            {
                DG_ProjData.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色

            }
            else
            { DG_ProjData.Columns[8].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Terrain == true)
            {
                DG_ProjData.Columns[9].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色

            }
            else
            { DG_ProjData.Columns[9].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea == true)
            {
                DG_ProjData.Columns[10].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[10].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea_Temp == true)
            {
                DG_ProjData.Columns[11].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[11].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea_Wind == true)
            {
                DG_ProjData.Columns[12].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[12].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea_WireIceThickness == true)
            {
                DG_ProjData.Columns[13].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[13].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireHjz == true)
            {
                DG_ProjData.Columns[14].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[14].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireName == true)
            {
                DG_ProjData.Columns[15].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[15].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireHeightDifference == true)
            {
                DG_ProjData.Columns[16].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[16].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireBundle == true)
            {
                DG_ProjData.Columns[17].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色

            }
            else
            { DG_ProjData.Columns[17].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Wirefsafety == true)
            {
                DG_ProjData.Columns[18].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色

            }
            else
            { DG_ProjData.Columns[18].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireEverydayTension == true)
            {
                DG_ProjData.Columns[19].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色

            }
            else
            { DG_ProjData.Columns[19].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色


            if (jud_Galloping_weight == true)
            {
                DG_ProjData.Columns[20].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_ProjData.Columns[20].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            bool isAllValid= jud_TowerNum || jud_TowerType || jud_PracticalH || jud_Span || jud_Hs 
                || jud_Vs || jud_RulingSpan || jud_WeatherName || jud_Terrain || jud_RareIceArea 
                || jud_RareIceArea_Temp || jud_RareIceArea_Wind || jud_RareIceArea_WireIceThickness || jud_WireHjz || jud_WireName 
                || jud_WireHeightDifference || jud_WireBundle || jud_Wirefsafety|| jud_WireEverydayTension || jud_Galloping_weight;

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
        /// 看图
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void ViewImgItem_Click(object sender, EventArgs e)
        {
            // 获取当前选中的行
            ViewImg(filterableDG_StrXc);
        }

        private void ViewImg(DataGridView filterableDG_StrXc)
        {
            if (filterableDG_StrXc.CurrentRow == null || filterableDG_StrXc.CurrentRow.Index < 0)
            {
                MessageBox.Show("请选择一行数据", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DataGridViewRow currentRow = filterableDG_StrXc.CurrentRow;

            // 获取PictureName字段值（根据你的实际列名调整）
            string pictureName = "";
            string ModelName = currentRow.Cells["Model"]?.Value?.ToString();
            try
            {
                using (var connection = new MySqlConnection(Global.SQLConnectionString))
                {
                    connection.Open();
                    string query = "SELECT PictureName FROM insulator_string WHERE Model = @Model";

                    using (MySqlCommand cmd = new MySqlCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@Model", ModelName);

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // 检查字段是否为DBNull
                                if (!reader.IsDBNull(reader.GetOrdinal("PictureName")))
                                {
                                    pictureName = (string)reader["PictureName"];
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
                if (string.IsNullOrEmpty(pictureName))
                {
                    MessageBox.Show("未获取到图片名称", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                if (string.IsNullOrEmpty(ModelName))
                {
                    MessageBox.Show("未获取到有效型号数据", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }

            // 添加PDF后缀
            pictureName += ".PDF";
            byte[] pdfBinaryData = null;

            try
            {
                using (var connection = new MySqlConnection(Global.SQLConnectionString))
                {
                    connection.Open();
                    string query = "SELECT binary_data FROM files_tu WHERE file_name = @PictureName";

                    using (MySqlCommand cmd = new MySqlCommand(query, connection))
                    {
                        cmd.Parameters.AddWithValue("@PictureName", pictureName);

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // 检查字段是否为DBNull
                                if (!reader.IsDBNull(reader.GetOrdinal("binary_data")))
                                {
                                    pdfBinaryData = (byte[])reader["binary_data"];
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"查询文件失败: {ex.Message}", "错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (pdfBinaryData != null && pdfBinaryData.Length > 0)
            {
                try
                {
                    // 打开PDF视图
                    PDFView pdfView01 = new PDFView(pdfBinaryData, ModelName, "insulator_string");
                    pdfView01.Show();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"打开PDF视图失败: {ex.Message}", "错误",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            else
            {
                MessageBox.Show("未找到对应 PDF 数据或数据为空", "提示",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        /// <summary>
        /// 导入绝缘子和金具串
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void Import_Click_1(object sender, EventArgs e)
        {
            // 1. 验证左侧两个表格是否有选中行
            if (filterableDG_StrXc.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先在上方金具串表中选中一行数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (filterableDG_InsXc.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先在下方绝缘子表中选中一行数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 2. 获取左侧选中行的数据
            // 金具串表（dataGridView1）选中行的“金具串型号”
            DataGridViewRow selectedRow1 = filterableDG_StrXc.SelectedRows[0];
            string strModel = selectedRow1.Cells["Model"].Value?.ToString() ?? "";            
            int strUnitnum = 0;// 安全转换数值类型，避免空值/非数字报错
            if (!int.TryParse(selectedRow1.Cells["Unitnum"].Value?.ToString() ?? "", out strUnitnum))
            {
                MessageBox.Show("金具串表中“联数”列数据格式错误！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            double strstrength = 0;
            if (!double.TryParse(selectedRow1.Cells["Structuralstrength"].Value?.ToString() ?? "", out strstrength))
            {
                MessageBox.Show("绝缘子表中“结构强度”列数据格式错误！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            // 绝缘子表（dataGridView2）选中行的“材质”和“型号”
            DataGridViewRow selectedRow2 = filterableDG_InsXc.SelectedRows[0];
            string insMaterial = selectedRow2.Cells["Material"].Value?.ToString() ?? "";
            string insModel = selectedRow2.Cells["Model"].Value?.ToString() ?? "";
            double insDestroyLoad = 0;
            if (!double.TryParse(selectedRow2.Cells["DestroyLoad"].Value?.ToString() ?? "", out insDestroyLoad))
            {
                MessageBox.Show("绝缘子表中“破坏负荷”列数据格式错误！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if(strstrength != insDestroyLoad)//如果绝缘子的结构强度不等于金具串的破坏负荷
            {
                DialogResult result = MessageBox.Show("所选金具串的结构强度和绝缘子的破坏负荷不一致，确定要继续？", "提示", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (result == DialogResult.No)
                return;
            }
               double Structuralstrength = insDestroyLoad * strUnitnum;

            // 3. 检查主键是否已存在（先检查DataGridView的数据源，再检查数据库）
            DataTable dt = null;
            if (DG_insstrXc.DataSource is DataView dataView)
            {
                dt = dataView.Table;
            }
            else
            {
                dt = DG_insstrXc.DataSource as DataTable;
            }
   
            if (dt != null)
            {                
                var existingRow = dt.AsEnumerable().Where(row => row.RowState != DataRowState.Deleted).FirstOrDefault(row =>row.Field<string>("StrModel") == strModel);
                if (existingRow != null)
                {
                    MessageBox.Show("您选择的金具串型号已经存在于金具绝缘子串中，请重新选择。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }

            // 额外检查数据库中是否存在（防止DataGridView数据与数据库不一致）
            if (IsStrModelExistsInDatabase(strModel))
            {
                MessageBox.Show("您选择的金具串型号已经存在于金具绝缘子串中，请重新选择。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (DG_insstrXc.Columns.Count != 0)//右侧表格有列
            {
                var cellValue = DG_insstrXc.Rows[0].Cells[0].Value;
                if (cellValue == null)
                {
                    MessageBox.Show("右侧表格第一行第一列数据为空！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                string SModel = cellValue.ToString();
                string query = "SELECT Type FROM insulator_string WHERE Model = @Model";
                // 1. 右侧查询：同样转成 MySqlParameter 数组
                var parameters = new List<MySqlParameter>{new MySqlParameter("@Model", SModel)}; // 构造 MySQL 参数对象                
                InsulatorString insulatorStringRightTable = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<InsulatorString>();

                // 2. 左侧查询：同样转成 MySqlParameter 数组
                var parameters01 = new List<MySqlParameter> {new MySqlParameter("@Model", strModel)};
                InsulatorString insulatorStringLeftTable = Global.dbSystem.GetDataTable(query, parameters01.ToArray()).ToSingleModel<InsulatorString>();
                // 风险点2修复：判断两个对象是否为null，再比较Type
                if (insulatorStringLeftTable == null || insulatorStringRightTable == null)
                {
                    MessageBox.Show("未查询到对应串型数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                if (insulatorStringLeftTable.Type != insulatorStringRightTable.Type)
                { 
                    MessageBox.Show($"右侧表中您已选择了'{insulatorStringRightTable.Type}'，不能再选择'{insulatorStringLeftTable.Type}'", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            // 4. 填充数据到右侧DataGridView3
            if (dt != null)
            {
                // 创建新行并赋值（修正列索引注释）
                DataRow newRow = dt.NewRow();
                newRow[0] = strModel;               // 第0列：金具串型号
                newRow[1] = insMaterial;            // 第1列：绝缘子材质
                newRow[2] = insModel;               // 第2列：绝缘子型号
                newRow[3] = InsNum.Value;           // 第3列：绝缘子数量（修正注释）
                newRow[4] = V_str.Checked ? VAngle.Value : 0; // 第4列：V串夹角（简化写法）
                newRow[5] = Structuralstrength;     // 第5列：V串单联结构强度或I串结构强度
                // 添加到DataTable（DataGridView会自动刷新）
                dt.Rows.Add(newRow);
                // 可选：新增行后重新排序，保持表格从小到大的顺序
                dt.DefaultView.Sort = $"{dt.Columns[5].ColumnName} ASC";
                DG_insstrXc.Refresh();
            }
            else
            {
                MessageBox.Show("右侧表格未正确绑定数据源！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            try// 同时写入Access数据库的insstr表（如果需要持久化）
            {
                DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_insstrXc, "xcstrselection_insstr_xc", Global.LocalConnectionString);
            }
            catch (Exception ex)
            {
                if (ex.Message.Contains("主键") || ex.Message.Contains("Primary key"))// 捕获数据库主键冲突异常（双重保险）
                {
                    MessageBox.Show("您选择的金具串型号已经存在于金具绝缘子串中，请重新选择。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    // 回滚DataGridView中的添加（因为数据库插入失败）
                    if (dt != null && dt.Rows.Count > 0)
                    {
                        dt.Rows.RemoveAt(dt.Rows.Count - 1);
                    }
                }
                else
                {
                    MessageBox.Show("数据写入数据库失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    // 数据库写入失败时，回滚DataGridView的新增行
                    if (dt != null && dt.Rows.Count > 0)
                    {
                        dt.Rows.RemoveAt(dt.Rows.Count - 1);
                    }
                }
            }
        }
        // 检查数据库中是否存在指定的StrModel
        private bool IsStrModelExistsInDatabase(string strModel)
        {
            using (OleDbConnection conn = new OleDbConnection(Global.LocalConnectionString))
            {
                string sql = "SELECT COUNT(*) FROM xcstrselection_insstr_xc WHERE StrModel = ?";
                OleDbCommand cmd = new OleDbCommand(sql, conn);
                cmd.Parameters.AddWithValue("@StrModel", strModel);

                try
                {
                    conn.Open();
                    int count = (int)cmd.ExecuteScalar();
                    return count > 0;
                }
                catch (Exception ex)
                {
                    MessageBox.Show("检查数据库失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return false;
                }
            }
        }
        private void delete_Click(object sender, EventArgs e)
        {
            DG_StrDeleteRow(DG_insstrXc, "xcstrselection_insstr_xc");
        }

        private void DG_StrDeleteRow(DataGridView DG_insstr,string strTableName)
        {
            // 1. 检查是否选中行（至少选中一行）
            if (DG_insstr.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先选中要删除的行！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // 2. 弹出确认对话框，防止误删
            DialogResult confirmResult = MessageBox.Show(
                "确定要删除选中的行吗？删除后不可恢复！",
                "删除确认",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (confirmResult != DialogResult.Yes)
            {
                return; // 用户取消删除，直接返回
            }
            // 3. 获取选中行的「主键字段值」（关键：用于同步删除 MySQL 数据）
            // 注意：必须用ACCESS表的主键（如 id、主键列名），确保能唯一定位数据库中的行
            string primaryKeyColumn = "strModel"; // 主键列名
            DataGridViewRow selectedRow = DG_insstr.SelectedRows[0]; // 获取第一行选中行（如果允许多选，可遍历 SelectedRows）
            // 校验主键值是否存在（避免空值）
            object primaryKeyValue = selectedRow.Cells[primaryKeyColumn].Value;
            if (primaryKeyValue == null || primaryKeyValue == DBNull.Value || string.IsNullOrWhiteSpace(primaryKeyValue.ToString()))
            {
                MessageBox.Show("选中行的主键值为空，无法删除！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            // 4. 先删除 ACCESS 数据库中的对应数据（确保数据一致性：数据库删除成功后，再删界面行）
            bool deleteDbSuccess = DeleteRowFromAccess(primaryKeyColumn, primaryKeyValue.ToString(), Global.LocalConnectionString, strTableName);
            if (!deleteDbSuccess)
            {
                MessageBox.Show("数据库删除失败！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            // 5. 再删除 DataGridView 中的选中行（界面同步）
            DG_insstr.Rows.Remove(selectedRow);
        }

        private bool DeleteRowFromAccess(string primaryKeyColumn, string primaryKeyValue, string connectionString, string tableName)
        {
            try
            {
                using (var connection = new OleDbConnection(connectionString)) 
                {
                    connection.Open();
                    // 构建删除 SQL（参数化查询，避免 SQL 注入，且兼容主键值为字符串/数字的情况）
                    string deleteSql = $"DELETE FROM `{tableName}` WHERE `{primaryKeyColumn}` = @PrimaryKeyValue";
                    using (var command = new OleDbCommand(deleteSql, connection))
                    {
                        command.Parameters.AddWithValue("@PrimaryKeyValue", primaryKeyValue);// 添加参数（自动适配主键类型，无需手动转换）                        
                        int affectedRows = command.ExecuteNonQuery();// 执行删除：返回受影响的行数（1 表示删除成功，0 表示未找到对应行）
                        return affectedRows > 0;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"数据库删除异常：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        public static void ImportExcel(string sheetName, List<string> myStringArray01, DataGridView dataGridView1)
        {
            MessageBox.Show($"请注意，导入后界面上已有的数据将会被替换！\r\n请准备包含表名为{sheetName}的excel文件");
            OpenFileDialog openFileDialog = new OpenFileDialog();// 创建一个OpenFileDialog实例
            openFileDialog.Filter = "Excel files (*.xls,*.xlsx,*.xlsm)|*.xls;*.xlsx;*.xlsm";// 设置过滤条件，只显示Excel文件
            openFileDialog.Title = $"请选择包含表名为{sheetName}的excel文件"; // 设置标题
            openFileDialog.FilterIndex = 1;
            openFileDialog.DefaultExt = "xls";

            // 显示对话框，并检查用户是否点击了“打开”按钮
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                Excel.Application xlApp = null;
                Excel.Workbook xlWorkBook = null;
                Excel.Worksheet MyWorksheet = null;
                string excelFilePath = openFileDialog.FileName;// 获取选中的文件路径
                try
                {
                    xlApp = new Excel.Application();
                    xlWorkBook = xlApp.Workbooks.Open(excelFilePath);//上表名中的表头行内容。
                    string[] arr = myStringArray01.ToArray();

                    if (!WorksheetExists(xlWorkBook, sheetName))//判断文件中是否存在名为sheetNameProj的工作表
                    {
                        MessageBox.Show($"文件缺少名为'{sheetName}'的工作表，操作已终止，请检查文件");
                        xlApp.Visible = true;
                        return;
                    }
                    MyWorksheet = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;
                    object[,] dataArr;
                    int cols = arr.Length;  //要将excel表的前多少列数据导入进去
                    int rowproj = 0;//导入了多少行数据 
                    (dataArr, rowproj) = ExcelHelper.LoadExcelData(excelFilePath, sheetName, cols);//将excel表中工程数据，导入二维数组ProjArr中

                    //比对二维数组的第一行(也就是表头行)与arr数组的每一个元素是不是一致，作为要导入的列是否有问题的判断
                    bool jud_TableHead = false;
                    for (int i = 1; i <= cols; i++)
                    {
                        if (!Convert.ToString(dataArr[1, i]).Contains(arr[i - 1]))
                        {
                            jud_TableHead = true;
                            MyWorksheet.Cells[1, i].Interior.Color = ColorTranslator.ToOle(Color.Red);
                            MessageBox.Show("第" + (i) + "列有问题，其表头行应该包含'" + arr[i - 1] + "'相关内容，本操作终止，请检查文件");
                            continue;
                        }
                    }
                    if (jud_TableHead == true)
                    {
                        MessageBox.Show(sheetName + "中的表头行与 本界面上 的表头行不一致（列数、表头行文字均需保持一致），请检查！");
                        xlApp.Visible = true;
                        return;
                    }

                    //2将dataArr二维数组中的数据导入到DataTable ProjDt。以便接下来将ProjDt导入到界面上的DataGridView
                    DataTable ProjDt = new DataTable();
                    for (int j = 1; j <= cols; j++)
                    { ProjDt.Columns.Add(Convert.ToString(dataArr[1, j]), typeof(object)); }

                    // 存储第一列数据用于重复校验
                    List<string> firstColumnValues = new List<string>();
                    bool hasDuplicate = false;

                    for (int i = 1; i < rowproj; i++)
                    {
                        var row = ProjDt.NewRow();
                        for (int j = 0; j < cols; j++)
                        {
                            row[j] = dataArr[i + 1, j + 1];

                            // 检查第一列数据（金具串型号）
                            if (j == 0)
                            {
                                string cellValue = Convert.ToString(dataArr[i + 1, j + 1]).Trim();
                                if (firstColumnValues.Contains(cellValue))
                                {
                                    hasDuplicate = true;// 标记Excel中重复的行（可选）                                    
                                    MyWorksheet.Cells[i + 1, j + 1].Interior.Color = ColorTranslator.ToOle(Color.Yellow);
                                }
                                firstColumnValues.Add(cellValue);
                            }
                        }
                        ProjDt.Rows.Add(row);
                    }

                    // 检查是否存在重复项
                    if (hasDuplicate)
                    {
                        MessageBox.Show("金具串型号列有重复项，请重新选择。", "导入错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        xlApp.Visible = true;
                        return;
                    }

                    //3将ProjDt导入到界面上的DataGridView
                    dataGridView1.DataSource = ProjDt;
                    dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; // 设置行交替色
                    dataGridView1.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; //设置表头文字居中对齐
                    MessageBox.Show("已完成导入。");

                    xlApp.Visible = true;

                    // 注册工作簿关闭事件
                    xlWorkBook.BeforeClose += (ref bool Cancel) =>
                    {
                        // 释放资源
                        Marshal.ReleaseComObject(MyWorksheet);
                        Marshal.ReleaseComObject(xlWorkBook);
                        xlApp.Quit();
                        Marshal.ReleaseComObject(xlApp);
                        GC.Collect();
                        GC.WaitForPendingFinalizers();
                    };
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Error: " + ex.Message);
                    // 异常时释放资源
                    if (xlWorkBook != null)
                    {
                        xlWorkBook.Close(false);
                        Marshal.ReleaseComObject(xlWorkBook);
                    }
                    if (xlApp != null)
                    {
                        xlApp.Quit();
                        Marshal.ReleaseComObject(xlApp);
                    }
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }

            }
        }

        // 辅助方法：检查工作表是否存在（如果未定义需添加）
        private static bool WorksheetExists(Excel.Workbook workbook, string sheetName)
        {
            foreach (Excel.Worksheet sheet in workbook.Sheets)
            {
                if (sheet.Name == sheetName)
                {
                    Marshal.ReleaseComObject(sheet);
                    return true;
                }
                Marshal.ReleaseComObject(sheet);
            }
            return false;
        }
        /// <summary>
        /// 进行悬垂串选型计算
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void Start_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckProjData();
            if (isDataValid)
            {
                return;
            }
            if (DG_ProjData.Rows.Count < 3)//1判断数据表里到底有几行数据，如果ProjData有三行或三行以上数据才能开始计算，否则就要退出
            {
                MessageBox.Show($"至少导入连续的三个塔才能进行计算，请重新导入数据。");
                tabControl1.SelectedTab = tabPage1;//切换到第1个选项卡
                return;
            }
            if (DG_insstrXc.Rows.Count < 2)
            {
                MessageBox.Show($"必须选两个或两个以上悬垂绝缘子串型。");
                tabControl1.SelectedTab = tabPage2;//切换到第2个选项卡 
                insStrXcTxt.ForeColor = Color.Red;
                return;
            }
            if (DG_insstrNz.Rows.Count < 1)
            {
                MessageBox.Show($"请预选一个耐张绝缘子串，以便计算与耐张相临的直线塔的垂直档距。");
                tabControl1.SelectedTab = tabPage3;//切换到第3个选项卡 
                insStrNzTxt.ForeColor = Color.Red;
                return;
            }
            foreach (DataGridViewColumn column in DG_ProjData.Columns)
            {
                if (column.HeaderCell.Style.BackColor == Color.Red)
                {
                    MessageBox.Show("红色表头列有错误：" + column.HeaderText + "请修改并检查“工程数据_悬垂串选型用”表后再重新进行计算。");
                    return;
                }
            }
            CheckXcStrData();
            foreach (DataGridViewColumn column in DG_insstrXc.Columns)
            {
                if (column.HeaderCell.Style.BackColor == Color.Red)
                {
                    MessageBox.Show("红色表头列有错误：" + column.HeaderText + "请修改并检查“悬垂绝缘子串数据”表后再重新进行计算。");
                    tabControl1.SelectedTab = tabPage2;//切换到第2个选项卡
                    return;
                }
            }
            CheckNzStrData();
            foreach (DataGridViewColumn column in DG_insstrNz.Columns)
            {
                if (column.HeaderCell.Style.BackColor == Color.Red)
                {
                    MessageBox.Show("红色表头列有错误：" + column.HeaderText + "请修改并检查“耐张绝缘子串数据”表后再重新进行计算。");
                    tabControl1.SelectedTab = tabPage3;//切换到第3个选项卡
                    return;
                }
            }
            //从这里开始向下，目的是对悬垂串按照强度小到大进行排序
            DataTable dt = null;
            if (DG_insstrXc.DataSource is DataView dataView)
            {
                dt = dataView.Table;
            }
            else
            {
                dt = DG_insstrXc.DataSource as DataTable;
            }

            if (dt == null || dt.Rows.Count == 0 || dt.Columns.Count <= 5)
            {
                MessageBox.Show("数据源异常，无法进行计算和排序");
                return;
            }

            // 2. 确保第5列为数值类型（decimal），避免字符串排序
            if (dt.Columns[5].DataType != typeof(decimal))
            {
                DataTable newDt = dt.Clone();
                newDt.Columns[5].DataType = typeof(decimal);
                foreach (DataRow row in dt.Rows)
                {
                    newDt.ImportRow(row);
                }
                dt = newDt;
            }

            // 3. 循环计算并赋值（直接操作底层 DataTable，保证数据同步）

            var param01 = new List<MySqlParameter> { new MySqlParameter("@Model", MySqlDbType.VarChar) };
            var param02 = new List<MySqlParameter> { new MySqlParameter("@Material", MySqlDbType.VarChar),new MySqlParameter("@Model", MySqlDbType.VarChar)};
            string query01 = "SELECT Unitnum FROM insulator_string WHERE Model = @Model";
            string query02 = "SELECT DestroyLoad FROM insulator WHERE Material = @Material AND Model = @Model";
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                try
                {
                    string StrModel = dt.Rows[i][0].ToString();
                    param01[0].Value = StrModel; // 仅修改参数值
                    InsulatorString Str = Global.dbSystem.GetDataTable(query01, param01.ToArray()).ToSingleModel<InsulatorString>();

                    string InsMaterial = dt.Rows[i][1]?.ToString()?.Trim() ?? string.Empty;
                    string InsModel = dt.Rows[i][2]?.ToString()?.Trim() ?? string.Empty;
                    param02[0].Value = InsMaterial; // 仅修改参数值
                    param02[1].Value = InsModel;     // 仅修改参数值
                    InsulatorX Ins = Global.dbSystem.GetDataTable(query02, param02.ToArray()).ToSingleModel<InsulatorX>();
                    decimal singleStrength = Str.Unitnum * (decimal)Ins.DestroyLoad;
                    dt.Rows[i][5] = singleStrength;
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"第 {i + 1} 行数据处理失败：{ex.Message}");
                    dt.Rows[i][5] = DBNull.Value;
                }
            }

            // 4. 从小到大排序并优化刷新，保证多次运行生效
            dt.DefaultView.Sort = $"{dt.Columns[5].ColumnName} ASC";
            DG_insstrXc.DataSource = null;
            DG_insstrXc.DataSource = dt.DefaultView;
            DG_insstrXc.Refresh();
            DG_insstrXc.AutoResizeColumns();
            // 遍历赋值：将 insStrXcHead 中的中文依次设置为 DataGridView 列的表头
            for (int i = 0; i < insStrXcHead.Count; i++)
            {
                // HeaderText 属性：控制 DataGridView 列的表头显示文本（不影响底层数据列名）
                DG_insstrXc.Columns[i].HeaderText = insStrXcHead[i];
            }

            int StarttowerNum = 0;
            for (int i = 1; i <= DG_ProjData.Rows.Count - 1; i++)//2判断起始塔号和终止塔号谁先谁后，如果终止塔号在起始塔号前面，就要提示并退出
            {
                if (StartTower.Text == DG_ProjData.Rows[i].Cells[0].Value.ToString())
                {
                    StarttowerNum = i;
                    break;
                }
            }
            int EndtowerNum = 0;
            for (int i = 1; i <= DG_ProjData.Rows.Count - 1; i++)
            {
                if (EndTower.Text == DG_ProjData.Rows[i].Cells[0].Value.ToString())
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
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_insstrXc, "xcstrselection_insstr_xc", Global.LocalConnectionString);//将界面上的数据保存到本地数据库

            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;

            try
            {
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    return;
                }
                int lastrowMXB = DG_ProjData.Rows.Count;//确定MXB的行数 
                if (lastrowMXB == 0)
                {
                    MessageBox.Show("请先导入“杆塔明细表”或“MXB”。");
                    return;
                }
                // 禁用视觉样式以确保自定义颜色生效
                DG_ProjData.EnableHeadersVisualStyles = false;
                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);//创建工作簿              
                xlApp.Visible = false;//不显示Excel界面
                xlApp.DisplayAlerts = false; // 禁用警告提示
                Excel.Sheets xlWorkSheets = xlWorkBook.Sheets;//获取工作表集合

                // 删除多余工作表（保留第一个）
                while (xlWorkSheets.Count > 1)
                {
                    Excel.Worksheet lastSheet = (Excel.Worksheet)xlWorkSheets[xlWorkSheets.Count];
                    lastSheet.Delete();
                    ExcelHelper.ReleaseObject(lastSheet);
                }
                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();
                progressForm.Text = $"正在添加“工程数据表”，请稍等……";
                //1添加“工程数据表”表
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets[1];
                xlWorkSheet.Name = "定位检查表";
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, DG_ProjData.Rows.Count + 1, DG_ProjData.Columns.Count,DataGridViewHelper.PutOutArr(DG_ProjData, DG_ProjData.Columns.Count));
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, ProjDataHead.Count, ProjDataHead.ToArray());

                //2添加“参数设置”表
                ExcelHelper.AddWorksheet(xlWorkSheets, 2, "参数设置");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["参数设置"];
                OverHLDesign.ExcelUnchangingParaSet(xlApp, xlWorkSheet);//表格的格式处理和不变化内容填写
                OverHLDesign.ExcelBasicParaSet(xlWorkSheet);//工程基本参数内容填写

                // 3添加“SL_CHUAN”
                ExcelHelper.AddWorksheet(xlWorkSheets, 3, "绝缘子串参数_悬垂串选型用");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["绝缘子串参数_悬垂串选型用"];
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, DG_insstrXc.Rows.Count + 1, DG_insstrXc.Columns.Count,
                                DataGridViewHelper.PutOutArr(DG_insstrXc, DG_insstrXc.Columns.Count));
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, insStrXcHead.Count, insStrXcHead.ToArray());

                // 4添加“直线塔悬垂串配串表”
                ExcelHelper.AddWorksheet(xlWorkSheets, 4, "直线塔悬垂串配串表");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["直线塔悬垂串配串表"];
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, XcstrSelectionResult1.Count, XcstrSelectionResult1.ToArray());// 表头第1行
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, 1, XcstrSelectionResult2.Count, XcstrSelectionResult2.ToArray());// 表头第2行
                bool judjement_TowerDesignModel = true;//这个布尔型变量用于判断录入到本地数据库中的杆塔数据，里面是不是有这个塔型
                //因为就一种预设的耐张串，所以在循环之前就先计算预设的耐张串串重、串长、片数等信息，注意：串重没包含覆冰
                Insulator Nzstr = new Insulator();
                string calcResult01 = Nzstr.CalInsPara(DG_insstrNz.Rows[0].Cells[0].Value.ToString(), DG_insstrNz.Rows[0].Cells[1].Value.ToString(), DG_insstrNz.Rows[0].Cells[2].Value.ToString(), Convert.ToInt32(DG_insstrNz.Rows[0].Cells[3].Value)); 

                List<XcstrRowData> insulatorList = new List<XcstrRowData>(); // 先用水印列表收集，再转数组
                                                                             
                // 2. 遍历DataGridView所有有效行（排除新行、空行）
                for (int i = 0; i < DG_insstrXc.Rows.Count; i++)
                {
                    // 跳过DataGridView的新行（最后一行可能是空白新行）
                    if (DG_insstrXc.Rows[i].IsNewRow) continue;

                    // 安全读取每行数据（增加空值判断，避免NullReferenceException）
                    string strtype = DG_insstrXc.Rows[i].Cells[0].Value?.ToString() ?? "";
                    double strangle = double.TryParse(DG_insstrXc.Rows[i].Cells[4].Value?.ToString() ?? "", out double angleResult) ? angleResult : 0;
                    string instype = DG_insstrXc.Rows[i].Cells[1].Value?.ToString() ?? "";
                    string insmaterial = DG_insstrXc.Rows[i].Cells[2].Value?.ToString() ?? "";
                    int insnum = int.TryParse(DG_insstrXc.Rows[i].Cells[3].Value?.ToString() ?? "", out int numResult) ? numResult : 0;
                    Insulator currentXcstr = new Insulator();
                    string calResult = currentXcstr.CalInsPara(strtype, instype, insmaterial, insnum, strangle);
                    // 将当前行数据封装为对象，加入列表
                    insulatorList.Add(new XcstrRowData
                    {
                        StrType = strtype,
                        StrAngle = strangle,
                        InsType = instype,
                        InsMaterial = insmaterial,
                        InsNum = insnum,
                        InsObj = currentXcstr // 关键：保存Insulator对象，后续取len/weight
                    });
                }
                XcstrRowData[] xcstrArray = insulatorList.ToArray();
                
                // 初始化STR数组（存储CalInsPara的返回字符串）
                string[] STR= new string[xcstrArray.Length];
                for (int i = 0; i < xcstrArray.Length; i++)
                {
                    Insulator Xcstr = new Insulator();
                    STR[i] = Xcstr.CalInsPara(xcstrArray[i].StrType, xcstrArray[i].InsType, xcstrArray[i].InsMaterial, xcstrArray[i].InsNum, xcstrArray[i].StrAngle);
                }

                for (int i = StarttowerNum; i <= EndtowerNum; i++)
                {
                    int progress = 100 * (i + 1 - StarttowerNum) / (EndtowerNum - StarttowerNum + 1);
                    progressForm.Text = "完成悬垂串配串计算：第" + (i - StarttowerNum) + "本/合计" + (EndtowerNum - StarttowerNum + 1) + "本";
                    progressForm.UpdateProgress(progress);//进度条启动更新
                    System.Threading.Thread.Sleep(100); // 模拟耗时操作

                    object[] Arrtower = new object[] { 
                        DG_ProjData.Rows[i].Cells[0].Value, 
                        DG_ProjData.Rows[i].Cells[1].Value, 
                        DG_ProjData.Rows[i].Cells[2].Value, 
                        DG_ProjData.Rows[i].Cells[3].Value, 
                        DG_ProjData.Rows[i].Cells[4].Value, 
                        DG_ProjData.Rows[i].Cells[5].Value, 
                        DG_ProjData.Rows[i].Cells[6].Value, 
                        DG_ProjData.Rows[i].Cells[7].Value, 
                        DG_ProjData.Rows[i].Cells[8].Value, 
                        DG_ProjData.Rows[i].Cells[15].Value,
                        DG_ProjData.Rows[i].Cells[17].Value
                    };
                    ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 1, 1, 11, Arrtower);//加入基本信息
                    int judTowerType = Convert.ToInt32(DG_ProjData.Rows[i].Cells[1].Value);
                    if (judTowerType == 2)//如果是耐张塔，退出当前循环，如果是直线塔才计算下面的内容。
                    {continue;}

                    string TowerDesignModel = DG_ProjData.Rows[i].Cells[2].Value.ToString();//指的是杆塔具体型号
                    string query = "SELECT * FROM xcstrselection_towerdata WHERE TowerDesignModel = ?";
                    // 2. 创建Access专属OleDb参数，空值兜底+显式指定类型
                    var parameters = new List<OleDbParameter> {new OleDbParameter("@TowerDesignModel", OleDbType.VarChar){Value = TowerDesignModel?.Trim() ?? string.Empty}};
                    XcstrselectionTower xcstrselectionTower = Global.dbProject.GetDataTable(query, parameters.ToArray()).ToSingleModel<XcstrselectionTower>();

                    if (xcstrselectionTower == null)
                    {
                        judjement_TowerDesignModel = false;//部分塔型没有，最后完成计算时做个提醒
                        DG_ProjData.Rows[i].Cells[2].Style.ForeColor = Color.Red;
                        continue;
                    }

                    object[,] TWArray = new object[3, 21];
                    for (int j = 0; j <= 20; j++)// 填写"工程数据"表相关内容，输出查询结果
                    {
                        TWArray[0, j] = DG_ProjData.Rows[i - 1].Cells[j].Value?.ToString(); // 对应第2行
                        TWArray[1, j] = DG_ProjData.Rows[i].Cells[j].Value?.ToString();     // 对应第3行
                        TWArray[2, j] = DG_ProjData.Rows[i + 1].Cells[j].Value?.ToString(); // 对应第4行
                    }
                    XcstrSelectionProj TW01 = new XcstrSelectionProj();//后侧塔的工程参数
                    XcstrSelectionProj TW = new XcstrSelectionProj();//本塔的工程参数
                    XcstrSelectionProj TW02 = new XcstrSelectionProj();//前侧塔的工程参数
                    var towers = new[] { TW01, TW, TW02 };

                    // 获取TowerLoadProj的所有公共属性（按声明顺序）
                    var properties = typeof(XcstrSelectionProj).GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance).OrderBy(p => p.MetadataToken).ToList(); // 按声明顺序排列
                                                                                                                                                                                                    // 转换辅助方法（同上，处理null和类型转换）
                    for (int row = 0; row < 3; row++)
                    {
                        var tower = towers[row];
                        for (int col = 0; col < properties.Count && col <= 20; col++)
                        {
                            var prop = properties[col];
                            var value = TWArray[row, col]; // 原始值（可能为null、数字、字符串等）
                            object convertedValue;// 处理值：只对null或空白字符串替换，有值则正常转换
                            if (value == null || (value is string str && string.IsNullOrWhiteSpace(str)))
                            {
                                // 无效值：按类型替换
                                if (prop.PropertyType == typeof(int) || prop.PropertyType == typeof(double))
                                    convertedValue = 0;
                                else if (prop.PropertyType == typeof(string))
                                    convertedValue = "Empty";
                                else
                                    convertedValue = Activator.CreateInstance(prop.PropertyType); // 其他类型默认值
                            }
                            else
                            {
                                try// 有效值：尝试转换为属性类型
                                {
                                    convertedValue = Convert.ChangeType(value, prop.PropertyType);
                                }
                                catch
                                {
                                    // 转换失败（如字符串无法转数字）：按无效值处理
                                    if (prop.PropertyType == typeof(int) || prop.PropertyType == typeof(double))
                                        convertedValue = 0;
                                    else if (prop.PropertyType == typeof(string))
                                        convertedValue = "Empty";
                                    else
                                        convertedValue = Activator.CreateInstance(prop.PropertyType);
                                }
                            }
                            // 赋值给属性
                            prop.SetValue(tower, convertedValue);
                        }
                    }
                    //防注入，导线查询
                    query = "SELECT * FROM wire WHERE name = @WireName";
                    var para_wire = new List<MySqlParameter>()
                        {
                            new MySqlParameter("@WireName", MySqlDbType.VarChar) { Value = TW01.WireName ?? string.Empty }
                        };
                    Conductor conductor = Global.dbSystem.GetDataTable($"SELECT * FROM wire WHERE name = '{TW01.WireName}'", para_wire.ToArray()).ToSingleModel<Conductor>();//1导线名称
                    WeatherCondition weatherS01 = new WeatherCondition();//查询并计算气象条件
                    ResultOfCalTension Tcalculate_1 = new ResultOfCalTension();
                    string[] weathercondname = new string[] { "覆冰工况", "最大风工况", "平均气温工况", "断线", "断联","稀有" };//定义临时二维数组，用于存放10个气象区工况名称
                    double[,] weatherLS01 = new double[6, 3];//定义临时二维数组，用于存放6个气象区工况的气温、风速、冰厚参数

                    //☆1气象区计算
                    weatherS01 = WeatherCondition.GetWeatherCondition(TW01.WeatherName, conductor.coolvalue, Grh.Text, TW01.WireHjz);//调用WeatherCondition，这个方法写在模块的weatherCondition里

                    weatherLS01[0, 0] = weatherS01.calweather[3].Temperature;//覆冰工况是第3个
                    weatherLS01[0, 1] = weatherS01.calweather[3].WindSpeed;
                    weatherLS01[0, 2] = weatherS01.calweather[3].IceValue;

                    weatherLS01[1, 0] = weatherS01.calweather[2].Temperature;//大风工况是第2个
                    weatherLS01[1, 1] = weatherS01.calweather[2].WindSpeed;
                    weatherLS01[1, 2] = weatherS01.calweather[2].IceValue;

                    weatherLS01[2, 0] = weatherS01.calweather[1].Temperature;//平均温工况是第1个
                    weatherLS01[2, 1] = weatherS01.calweather[1].WindSpeed;
                    weatherLS01[2, 2] = weatherS01.calweather[1].IceValue;

                    weatherLS01[3, 0] = weatherS01.calweather[12].Temperature;//断线是第12个
                    weatherLS01[3, 1] = weatherS01.calweather[12].WindSpeed;
                    weatherLS01[3, 2] = weatherS01.calweather[12].IceValue;

                    weatherLS01[4, 0] = weatherS01.calweather[13].Temperature;//断联是第13个
                    weatherLS01[4, 1] = weatherS01.calweather[13].WindSpeed;
                    weatherLS01[4, 2] = weatherS01.calweather[13].IceValue;
                    if (TW01.RareIceArea == "是")//稀有覆冰的参数放进来，因为这里是关于直线塔的计算，所以这里默认前侧有稀有覆冰的话，后侧一定也会有
                    {
                        weatherLS01[5, 0] = TW.RareIceArea_Temp;//稀有工况从界面的DataGridView：DG_ProjData中上得到
                        weatherLS01[5, 1] = TW.RareIceArea_Wind;
                        weatherLS01[5, 2] = TW.RareIceArea_WireIceThickness;
                    }
                    else//如果没有稀有覆冰工况，则用平均温的代替
                    {
                        weatherLS01[5, 0] = weatherS01.calweather[1].Temperature;//覆冰工况是第3个
                        weatherLS01[5, 1] = weatherS01.calweather[1].WindSpeed;
                        weatherLS01[5, 2] = weatherS01.calweather[1].IceValue;
                    }
                    double[] Te = new double[6];//定义二维数字，用于存放导线各工况的张力
                    double val1 = xcstrselectionTower.WiresDisUp_Low ?? 0; // 如果是null则取0
                    double val2 = xcstrselectionTower.WiresDisMid_Low ?? 0; // 如果是null则取0
                    double HjzX = TW01.WireHjz + Math.Max(val1, val2);//最上一层导线的平均计算高度
                    double HjzStr = TW.PracticalH + Math.Max(val1, val2);

                    //☆2垂直档距对应线长的计算
                    double[] LVlineRear = new double[6];//塔后侧单侧垂直档距对应线长
                    double[] LHlineRear = new double[6];//塔后侧单侧水平档距对应线长
                    double[] LVlineFront = new double[6];//塔前侧单侧垂直档距对应线长
                    double[] LHlineFront = new double[6];//塔前侧单侧水平档距对应线长
                    double[] LVline = new double[6];//塔两侧垂直档距对应线长
                    double[] LHline = new double[6];//塔两侧水平档距对应线长
                    double[] LVlineLoad = new double[6];//塔两侧垂直档距对应线长的垂直荷载
                    double[] LHlineLoad = new double[6];//塔两侧水平档距对应线长的水平荷载
                    int XcCount = xcstrArray.Length;

                    for (int j = 0; j <= 5; j++)//共计6个工况需要计算，张力计算、分前后侧计算垂直档距对应线长
                    {
                        Insulator firstXcstr = XcCount > 0 ? xcstrArray[0].InsObj : new Insulator();// 取数组中第一个Insulator对象（空值保护：避免数组为空时报错）
                        CalCondition calCondition = new CalCondition(weathercondname[j], weatherLS01[j, 0], weatherLS01[j, 1], weatherLS01[j, 2]);//工况名称、气温、风速、冰厚（没有直接用excel表232行的数据完全是为了避免引用excel数据导致的速度变慢）
                        Tcalculate_1 = CalFunction.TcalculateHZ(conductor, weatherS01, TW01.Wirefsafety, TW01.WireEverydayTension, TW01.RulingSpan, calCondition, HjzX);//配合荷载覆冰和荷载大风工况的计算，这两个工况需要考虑折算中相高度
                        Te[j] = Tcalculate_1.T0;//将导线张力放在Te数组
                        double NzstrLoad = CalFunction.CalStrUnitLoad(Nzstr, calCondition, HjzStr).StrG0 / Global.CalPara.TxG;//金具串综合荷载，用于垂直档距计算，单位从原来的N改为kg
                        var wireLoad = CalFunction.CalWireUnitLoadHZ(conductor, HjzX, calCondition);//导线处于多高的平均高度，就折算到多高计算风荷载和综合荷载
                        double wireLoadG0 = wireLoad.g0 / Global.CalPara.TxG;//导线综合荷载，单位从原来的N/m改为kg/m
                        // ========== 后侧垂直档距对应线长 ==========
                        double[] rearLVResult;
                        if (TW01.TowerType == 1) // 后侧塔是直线塔，金具串参数为0
                            rearLVResult = TowerLoad.LV(TW01.TowerType, TW.TowerType, TW01.WireBundle, TW01.Span, TW01.WireHeightDifference, wireLoadG0, 0, 0, 0, 0, Te[j]);
                        else // 后侧塔是耐张塔，使用金具串参数
                            rearLVResult = TowerLoad.LV(TW01.TowerType, TW.TowerType, TW01.WireBundle,TW01.Span, TW01.WireHeightDifference, wireLoadG0, Nzstr.len, NzstrLoad, firstXcstr.len, 0, Te[j]);
                  
                        LVlineRear[j] = rearLVResult[1];
                        LHlineRear[j] = (rearLVResult[0] + LVlineRear[j]) / 2;

                        // ========== 前侧垂直档距对应线长 ==========
                        double[] frontLVResult; 
                        if (TW02.TowerType == 1) // 前侧塔是直线塔，金具串参数为0
                            frontLVResult = TowerLoad.LV(TW.TowerType, TW02.TowerType, TW.WireBundle,TW.Span, TW.WireHeightDifference, wireLoadG0, 0, 0, 0, 0, Te[j]);
                        else // 前侧塔是耐张塔，使用金具串参数
                            frontLVResult = TowerLoad.LV(TW.TowerType, TW02.TowerType, TW.WireBundle,TW.Span, TW.WireHeightDifference, wireLoadG0, firstXcstr.len, 0, Nzstr.len, NzstrLoad, Te[j]);
                        LVlineFront[j] = frontLVResult[0];
                        LHlineFront[j] = (frontLVResult[1] + LVlineFront[j]) / 2;

                        // ========== 统一合并计算 ==========
                        LVline[j] = LVlineRear[j] + LVlineFront[j];
                        LHline[j] = LHlineRear[j] + LHlineFront[j];
                        LVlineLoad[j] = LVline[j] * wireLoad.gv * TW01.WireBundle / 1000;//导线垂直荷载，单位，单位kN。
                        LHlineLoad[j] = LHline[j] * wireLoad.gh * TW01.WireBundle / 1000;//导线水平荷载，单位，单位kN。
                    }                    
                    ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 12, 1, 6, LHline);//水平档距对应线长
                    ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 18, 1, 6, LVline);//垂直档距对应线长
                    ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 24, 1, 6, LHlineLoad);//水平荷载
                    ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 30, 1, 6, LVlineLoad);//垂直荷载

                    for (int k = 0; k < XcCount; k++)//每个工况下，每个绝缘子串的垂直荷载和水平荷载
                    {
                        double[] XcstrLoadV = new double[6];//绝缘子串垂直荷载
                        double[] XcstrLoadH = new double[6];//绝缘子串水平荷载                        
                        double[] XcstrF = new double[6];//绝缘子串单联实际受力
                        double[] XcstrF_saft = new double[6];//绝缘子串单联受力×安全系数
                        bool judF = false;
                        Insulator currentXcstr = xcstrArray[k].InsObj;
                        double[] coff = new double[] { currentXcstr.coffMaxload, currentXcstr.coffMaxload, currentXcstr.coffEverydayload, currentXcstr.coffLinebreakage, currentXcstr.coffStrbreakage, currentXcstr.coffRare };//这个串6种工况的安全系数
                        for (int j = 0; j <= 5; j++)//共计6个工况需要计算，张力计算、分前后侧计算垂直档距对应线长
                        {
                            CalCondition calCondition = new CalCondition(weathercondname[j], weatherLS01[j, 0], weatherLS01[j, 1], weatherLS01[j, 2]);//工况名称、气温、风速、冰厚（没有直接用excel表232行的数据完全是为了避免引用excel数据导致的速度变慢）
                            var strUnitLoadResult = CalFunction.CalStrUnitLoad(currentXcstr, calCondition, HjzStr - currentXcstr.len / 2);
                            XcstrLoadV[j] = strUnitLoadResult.StrGv / 1000;//金具串加进覆冰的垂直荷载，单位kN。
                            XcstrLoadH[j] = strUnitLoadResult.StrGh / 1000;//金具串加进覆冰的风荷载，单位kN。
                            
                            if (currentXcstr.isvstr && ((LHlineLoad[j] +  XcstrLoadH[j] / 2) / (LVlineLoad[j] + XcstrLoadV[j] / 2) <= Math.Tan(currentXcstr.vstrangle / 2 * Math.PI / 180)))//如果是V串，且风速没有大到能够让一侧V串绝缘子不受力
                            {
                                XcstrF[j] = (LHlineLoad[j] + XcstrLoadH[j] / 2) / Math.Sin(currentXcstr.vstrangle / 2 * Math.PI / 180) + (LVlineLoad[j] + XcstrLoadV[j]/2) / Math.Cos(currentXcstr.vstrangle / 2 * Math.PI / 180);
                            }
                            else//如果风速足够大，能够让一侧V串绝缘子不受力，或者如果是I型串
                            {
                                XcstrF[j] = Math.Sqrt((LHlineLoad[j] + XcstrLoadH[j] / 2) * (LHlineLoad[j] + XcstrLoadH[j] / 2) + (LVlineLoad[j] + XcstrLoadV[j] / 2) * (LVlineLoad[j] + XcstrLoadV[j] / 2));
                            }
                            XcstrF_saft[j] = Math.Round(XcstrF[j] * coff[j]* Convert.ToDouble(safetyMargin.Value),2);
                            if (XcstrF[j]* coff[j]>= currentXcstr.strength)
                            {
                                judF = true;
                                break;//假如本工况不符合要求，说明这个串不符合要求，没有必要再进入下一个工况了，直接退出本for循环
                            }
                        }
                        
                        double thetaDegree = Math.Round(Math.Atan2((LHlineLoad[1] + XcstrLoadH[1]/ 2), (LVlineLoad[1] + XcstrLoadV[1]/2)) * 180.0 / Math.PI,2);  //风偏角度计算
                        if (judF == false)//如果上述循环得到的串没有超过安全系数
                        {
                            ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 36, 1, 6, XcstrLoadH);//水平荷载
                            ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 42, 1, 6, XcstrLoadV);//垂直荷载
                            ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 48, 1, 6, coff);//安全系数
                            ExcelHelper.SetRangeValue(xlWorkSheet, i - StarttowerNum + 3, 54, 1, 6, XcstrF_saft);//实际受力（含安全系数）

                            ExcelHelper.SetCellValue(xlWorkSheet, i - StarttowerNum + 3, 60, safetyMargin.Value);//安全裕度
                            ExcelHelper.SetCellValue(xlWorkSheet, i - StarttowerNum + 3, 61, currentXcstr.name);//绝缘子串名称
                            ExcelHelper.SetCellValue(xlWorkSheet, i - StarttowerNum + 3, 62, currentXcstr.strength);//绝缘子串强度
                            ExcelHelper.SetCellValue(xlWorkSheet, i - StarttowerNum + 3, 63, thetaDegree);//风偏角度
                            if (currentXcstr.isvstr)//V串才需要填写角度超不超条件
                            {
                                if (thetaDegree - currentXcstr.vstrangle >= Convert.ToDouble(VAngleAdd.Value)) //如果角度差大于等于用户设定的角度差
                                { 
                                    ExcelHelper.SetCellValue(xlWorkSheet, i - StarttowerNum + 3, 64, $"警告！大于{VAngleAdd.Value}°");
                                }
                                else
                                { ExcelHelper.SetCellValue(xlWorkSheet, i - StarttowerNum + 3, 64, "否"); }
                            }
                            break;//退出该循环，不再进入下一个绝缘子串的循环
                        }
                        else
                        {
                            ExcelHelper.SetCellValue(xlWorkSheet, i - StarttowerNum + 3, 61, "所选串强度均不满足要求");
                        }
                    }
                }

                progressForm.Close();
                if (judjement_TowerDesignModel == false)//这个布尔型变量用于判断录入到本地数据库中的杆塔数据，里面是不是有这个塔型
                { MessageBox.Show($"部分塔型没有数据信息，具体见“工程数据”红色单元格，请在“杆塔数据”中补充后计算"); }
                //处理表格格式
                for(int i = 1; i <= 11; i++)
                {
                    ExcelHelper.MergeCells(xlWorkSheet, 1, i, 2, 1); // 合并1-2行，第i列
                }
                for (int i = 0; i <= 7; i++)
                {
                    int startCol = 12 + i * 6;
                    ExcelHelper.MergeCells(xlWorkSheet, 1, startCol, 1, 6); // 合并第1行，startCol到startCol+5列
                }
                ExcelHelper.MergeCells(xlWorkSheet, 1, 60, 2, 1); // 合并1-2行，第60列
                ExcelHelper.MergeCells(xlWorkSheet, 1, 61, 1, 2); // 合并第1行，61-62列
                ExcelHelper.MergeCells(xlWorkSheet, 1, 63, 1, 2); // 合并第1行，63-64列
                ExcelHelper.MergeCells(xlWorkSheet, 1, 65, 2, 1); // 合并1-2行，第65列
                ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "A:BM", Excel.XlHAlign.xlHAlignCenter);//水平居中
                ExcelHelper.SetVerticalAlignment(xlWorkSheet, "A:BM", Excel.XlVAlign.xlVAlignCenter);   // 垂直居中
                ExcelHelper.SetBordersLine(xlWorkSheet, "A1:BM" + (3 + EndtowerNum - StarttowerNum), Excel.XlLineStyle.xlContinuous);// 设置边框
                int noteRow1 = 4 + EndtowerNum - StarttowerNum;
                int noteRow2 = 5 + EndtowerNum - StarttowerNum;
                ExcelHelper.SetCellValue(xlWorkSheet, noteRow1, 1, $"注：1.上表为每塔最上一相导线计算值");
                ExcelHelper.SetCellValue(xlWorkSheet, noteRow2, 1, $"    2.金具串的结构强度均按照金具内所使用绝缘子的破坏负荷计算，非金具的单联强度");
                MessageBox.Show("导出成功！", "操作成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                Program.UpdateLoginCount("直线塔悬垂串选型");//直线塔悬垂串选型计数
                xlApp.Visible = true;
                xlApp.DisplayAlerts = true; // 恢复Excel默认配置
            }
            catch (Exception ex)
            {
                MessageBox.Show($"操作失败：{ex.Message}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                // ========== 核心：统一、安全的COM对象释放逻辑 ==========
                // 1. 释放所有临时Range对象

                // 2. 释放所有Worksheet对象
                ExcelHelper.ReleaseObject(xlWorkSheet);

                // 3. 关闭并释放工作簿（带异常防护）
                if (xlWorkBook != null)
                {
                    try
                    {
                        xlWorkBook.Save(); // 保存工作簿
                        xlWorkBook.Close(false);
                    }
                    catch { }
                    ExcelHelper.ReleaseObject(xlWorkBook);
                }

                // 4. 退出并释放Excel应用（带异常防护）
                if (xlApp != null)
                {
                    try
                    {
                        xlApp.Quit();
                    }
                    catch { }
                    ExcelHelper.ReleaseObject(xlApp);
                }

                // 5. 强制垃圾回收（双层回收确保COM对象彻底释放）
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();

                // 6. 置空所有变量
                xlWorkSheet = null;
                xlWorkBook = null;
                xlApp = null;
            }
        }

        private void ReleaseObject(object obj)
        {
            try
            {
                if (obj != null)
                    Marshal.ReleaseComObject(obj);
            }
            finally
            {
                obj = null;
            }
        }
        private void 用杆塔明细表生成ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string sheetNameGTMXB = "本工程杆塔明细表";
            // 1. 先弹出确认-取消提示框
            DialogResult confirmResult = MessageBox.Show(
                $"请准备包含表名为【{sheetNameGTMXB}】和【MXB】的excel文件\r\n并且其中没有名为【工程数据_悬垂串选型用】的工作表\r\n是否继续选择文件？",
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

            // 声明所有需要的Excel对象（集中声明，便于统一释放）
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Sheets xlWorkSheets = null;
            Excel.Worksheet xlPPara = null;
            Excel.Worksheet xlGTMXB = null;
            Excel.Worksheet xlmxb = null;

            string excelFilePath = openFileDialog.FileName;

            try
            {
                xlApp = new Excel.Application();
                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                xlWorkSheets = xlWorkBook.Sheets;

                bool judgement01 = false;//是否有导入MXB
                bool judgement02 = false;//是否有本工程杆塔明细表
                bool judgement03 = false;//是否有工程数据_悬垂串选型用

                // 遍历工作表（注意：每次遍历的sheet都要释放）
                foreach (Excel.Worksheet sheet in xlWorkSheets)
                {
                    try
                    {
                        if (sheet.Name == "MXB")
                        {
                            judgement01 = true;
                            xlmxb = sheet; // 保留引用，后续统一释放
                        }
                        if (sheet.Name == "本工程杆塔明细表")
                        {
                            judgement02 = true;
                            xlGTMXB = sheet; // 保留引用，后续统一释放
                        }
                        if (sheet.Name == "工程数据_悬垂串选型用")
                        {
                            judgement03 = true;
                        }
                    }
                    finally
                    {
                        // 释放遍历中的sheet对象（关键！）
                        if (sheet != null && sheet != xlGTMXB && sheet != xlmxb)
                        {
                            ExcelHelper.ReleaseObject(sheet);
                        }
                    }
                }

                // 校验失败时的统一处理方法（避免重复return）
                bool CheckValidation()
                {
                    if (!judgement01)
                    {
                        MessageBox.Show("表里缺少名为【MXB】的工作表，本操作终止");
                        return false;
                    }
                    if (!judgement02)
                    {
                        MessageBox.Show($"表里缺少名为【{sheetNameGTMXB}】的工作表，本操作终止");
                        return false;
                    }
                    if (judgement03)
                    {
                        MessageBox.Show("表里已有名为【工程数据_悬垂串选型用】的工作表，本操作终止");
                        return false;
                    }
                    return true;
                }

                if (!CheckValidation())
                {
                    xlApp.Visible = true;
                    return; // 后续finally会处理释放
                }

                // 获取杆塔明细表数据
                xlGTMXB = xlWorkBook.Sheets[sheetNameGTMXB] as Excel.Worksheet;
                int rowGTMXB = 0;
                object[,] arrGTMXB;
                (arrGTMXB, rowGTMXB) = ExcelHelper.LoadExcelData(excelFilePath, sheetNameGTMXB, 46);

                // 表头校验数组
                string[] arr = GTMXBHeader.ToArray();

                // 表头校验
                bool jud_TableHead = false;
                for (int i = 1; i <= col_GTMXBHeader; i++)
                {
                    if (!Convert.ToString(arrGTMXB[1, i]).Contains(arr[i - 1]))
                    {
                        jud_TableHead = true;
                        ExcelHelper.SetCellBackColor(xlGTMXB, 1, i, Color.Red);
                        MessageBox.Show($"第{i}列有问题，其表头行应该包含'{arr[i - 1]}'相关内容，本操作终止，请检查文件");
                    }
                }
                if (jud_TableHead)
                {
                    xlApp.Visible = true;
                    return;
                }

                // 进度条
                ProgressBarForm progressForm = new ProgressBarForm();
                progressForm.Show();
                progressForm.Text = "开始处理表格，请稍等……";

                // 新建工程数据表
                xlPPara = (Excel.Worksheet)xlWorkBook.Sheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                xlPPara.Name = "工程数据_悬垂串选型用";
                ExcelHelper.SetRangeValue(xlPPara, 1, 1, 1,ProjDataHead.ToArray().Length, ProjDataHead.ToArray());

                // 导地线平均对地高度
                int hdao = 0;
                int hdi = 0;
                switch (ProjVoltage.Text)
                {
                    case "110": hdao = 15; hdi = 30; break;
                    case "220": hdao = 15; hdi = 35; break;
                    case "330": hdao = 15; hdi = 45; break;
                    case "500": case "±500": case "±660": hdao = 20; hdi = 55; break;
                    case "750": hdao = 30; hdi = 80; break;
                    case "±800": hdao = 30; hdi = 50; break;
                    case "1000": hdao = 40; hdi = 100; break;
                    case "±1100": hdao = 40; hdi = 65; break;
                }

                // 添加批注（封装方法已处理内部释放）
                ExcelHelper.AddCellComment(xlPPara, 1, 10, "程序:\n暂全部按山地取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 11, "程序:\n暂全部按非稀有覆冰区取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 12, "程序:\n暂全部按-5取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 13, "程序:\n暂全部按10取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 14, "程序:\n暂全部按10取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 15, $"程序:\n暂全部按{hdao}取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 19, $"程序:\n暂按杆塔明细表AS列取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 20, $"程序:\n暂全部按0.25取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 21, $"程序:\n例：如需增加6.5%。则填写6.5");

                // 设置单元格格式（每个Range都要释放）
                ExcelHelper.SetRangeBackColor(xlPPara, $"J1:O1", Color.Yellow);
                ExcelHelper.SetRangeBackColor(xlPPara, $"S1:T1", Color.Yellow);
                ExcelHelper.SetColumnWidth(xlPPara, "A:J", 12);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "I:I", 30);//设置列宽
                ExcelHelper.SetColumnWidth(xlPPara, "P:P", 25);//设置列宽
                ExcelHelper.SetRangeFontColor(xlPPara, $"J:O", Color.Red);
                ExcelHelper.SetRangeFontColor(xlPPara, $"S:T", Color.Red);
                int rowproj = (rowGTMXB - 1) / 2;
                ExcelHelper.SetBordersLine(xlPPara, $"A1:U{((rowGTMXB - 1) / 2 + 1)}", Excel.XlLineStyle.xlContinuous);
                ExcelHelper.SetRangeValidation(xlPPara, $"B2:B{rowproj + 1}", new List<string> { "1", "2" });
                ExcelHelper.SetRangeValidation(xlPPara, $"J2:J{rowproj + 1}", new List<string> { "平丘", "山地" });
                ExcelHelper.SetRangeValidation(xlPPara, $"K2:M{rowproj + 1}", new List<string> { "是", "否" });

                // 填充数据
                object[,] ProjArr = new object[rowproj + 1, 21];
                for (int i = 0; i < rowproj; i++)
                {
                    if (rowproj <= 0) continue;
                    int progress = Math.Min(100, Math.Max(0, 100 * i / rowproj));
                    progressForm.Text = $"正在处理excel表格格式，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);

                    ProjArr[i, 0] = arrGTMXB[i * 2 + 2, 1];
                    ProjArr[i, 1] = Convert.ToString(arrGTMXB[i * 2 + 1, 13]) != "" ? 2 : 1;
                    ProjArr[i, 2] = arrGTMXB[i * 2 + 2, 4];
                    ProjArr[i, 3] = arrGTMXB[i * 2 + 2, 5];
                    ProjArr[i, 4] = arrGTMXB[i * 2 + 3, 7];
                    ProjArr[i, 5] = arrGTMXB[i * 2 + 2, 10];
                    ProjArr[i, 6] = arrGTMXB[i * 2 + 2, 11];

                    string ls = Convert.ToString(arrGTMXB[i * 2 + 3, 13]);
                    ProjArr[i, 7] = ls != "" ? ls.Split('/')[1] : (i > 0 ? ProjArr[i - 1, 7] : "");

                    ProjArr[i, 8] = arrGTMXB[i * 2 + 3, 38];
                    ProjArr[i, 9] = "山地";
                    ProjArr[i, 10] = "否";
                    ProjArr[i, 11] = -5;
                    ProjArr[i, 12] = 10;
                    ProjArr[i, 13] = 10;
                    ProjArr[i, 14] = hdao;
                    ProjArr[i, 15] = arrGTMXB[i * 2 + 3, 39];

                    if (i == rowproj - 1)
                    {
                        ProjArr[i, 16] = 0;
                    }
                    else
                    {
                        try
                        {
                            double val1 = Convert.ToDouble(arrGTMXB[i * 2 + 4, 3]);
                            double val2 = Convert.ToDouble(arrGTMXB[i * 2 + 4, 5]);
                            double val3 = Convert.ToDouble(arrGTMXB[i * 2 + 2, 3]);
                            double val4 = Convert.ToDouble(arrGTMXB[i * 2 + 2, 5]);
                            ProjArr[i, 16] = Math.Round(val1 + val2 - val3 - val4, 2);
                        }
                        catch
                        {
                            ProjArr[i, 16] = "";
                        }
                    }

                    ProjArr[i, 17] = Global.Config.ProInf.ProjWire;
                    ProjArr[i, 18] = arrGTMXB[i * 2 + 3, 45];
                    ProjArr[i, 19] = 0.25;
                }

                // 写入数据
                ExcelHelper.SetRangeValue(xlPPara, 2, 1, rowproj, 21, ProjArr);

                // 完成提示
                progressForm.Close();
                MessageBox.Show("已生成名为‘工程数据_悬垂串选型用’的表，请补充完善后，进入第2步 导入工程数据表！");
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
            finally
            {
                ExcelHelper.ReleaseObject(xlWorkSheets);
                ExcelHelper.ReleaseObject(xlGTMXB);
                ExcelHelper.ReleaseObject(xlPPara);
                ExcelHelper.ReleaseObject(xlmxb);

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

        private void ImportNz_Click(object sender, EventArgs e)
        {
            // 1. 验证左侧两个表格是否有选中行
            if (filterableDG_StrNz.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先在左上方金具串表中选中一行数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (filterableDG_InsNz.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先在左下方绝缘子表中选中一行数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            // 2. 验证右侧表格是否为空（过滤已删除行，避免残留删除行导致判断错误）
            DataTable dt = DG_insstrNz.DataSource as DataTable;
            bool isDtHasValidRows = false;
            if (dt != null)// 检查DataTable中是否有未被删除的有效行
            {
                isDtHasValidRows = dt.AsEnumerable().Any(row => row.RowState != DataRowState.Deleted);
            }
            else
            {
                // 无数据源时，直接检查DataGridView的可视行
                isDtHasValidRows = DG_insstrNz.Rows.Count > 0 && !DG_insstrNz.Rows[0].IsNewRow;
            }

            if (isDtHasValidRows)
            {
                MessageBox.Show("只允许填写一种耐张金具绝缘子串，请先删除右侧表中数据再导入！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            // 3. 获取左侧选中行的数据
            // 金具串表（dataGridView1）选中行的“金具串型号”
            DataGridViewRow selectedRow1 = filterableDG_StrNz.SelectedRows[0];
            string strModel = selectedRow1.Cells["Model"].Value?.ToString() ?? "";
            int strUnitnum = 0;
            if (!int.TryParse(selectedRow1.Cells["Unitnum"].Value?.ToString() ?? "", out strUnitnum))
            {
                MessageBox.Show("金具串表中“联数”列数据格式错误！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            double strstrength = 0;
            if (!double.TryParse(selectedRow1.Cells["Structuralstrength"].Value?.ToString() ?? "", out strstrength))
            {
                MessageBox.Show("绝缘子表中“结构强度”列数据格式错误！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            // 绝缘子表（dataGridView2）选中行的“材质”和“型号”
            DataGridViewRow selectedRow2 = filterableDG_InsNz.SelectedRows[0];
            string insMaterial = selectedRow2.Cells["Material"].Value?.ToString() ?? "";
            string insModel = selectedRow2.Cells["Model"].Value?.ToString() ?? "";
            double insDestroyLoad = 0;
            if (!double.TryParse(selectedRow2.Cells["DestroyLoad"].Value?.ToString() ?? "", out insDestroyLoad))
            {
                MessageBox.Show("绝缘子表中“破坏负荷”列数据格式错误！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if (strstrength != insDestroyLoad)//如果绝缘子的结构强度不等于金具串的破坏负荷
            {
                DialogResult result = MessageBox.Show("所选金具串的结构强度和绝缘子的破坏负荷不一致，确定要继续？", "提示", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                if (result == DialogResult.No)
                    return;
            }
            // 4. 检查主键是否已存在（先检查DataGridView的数据源，再检查数据库）
            if (dt != null)
            {
                var existingRow = dt.AsEnumerable()
                                   .Where(row => row.RowState != DataRowState.Deleted) // 跳过已删除行
                                   .FirstOrDefault(row =>
                                       row.Field<string>("StrModel") == strModel); // 假设主键列是StrModel

                if (existingRow != null)
                {
                    MessageBox.Show("您选择的金具串型号已经存在于耐张金具绝缘子串中，请重新选择。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
            }
            // 5. 填充数据到右侧DataGridView3
            if (dt != null)
            {
                // 创建新行并赋值
                DataRow newRow = dt.NewRow();
                newRow[0] = strModel;       // 第0列：金具串型号
                newRow[1] = insMaterial;    // 第1列：绝缘子材质
                newRow[2] = insModel;       // 第2列：绝缘子型号
                newRow[3] = InsNum.Value;       // 第3列：绝缘子型号
                // 添加到DataTable（DataGridView会自动刷新）
                dt.Rows.Add(newRow);
            }
            else
            {
                MessageBox.Show("右侧表格未正确绑定数据源！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }            
            try// 同时写入Access数据库的insstr表（如果需要持久化）
            {
                DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_insstrNz, "xcstrselection_insstr_nz", Global.LocalConnectionString);
            }
            catch (Exception ex)
            {                
                if (ex.Message.Contains("主键") || ex.Message.Contains("Primary key"))// 捕获数据库主键冲突异常（双重保险）
                {
                    MessageBox.Show("您选择的金具串型号已经存在于金具绝缘子串中，请重新选择。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    // 回滚DataGridView中的添加（确保数据一致性）
                    if (dt != null && dt.Rows.Count > 0)
                    {
                        dt.Rows.RemoveAt(dt.Rows.Count - 1);
                    }
                }
                else
                {
                    MessageBox.Show("数据写入数据库失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    // 所有数据库写入失败都回滚新增行
                    if (dt != null && dt.Rows.Count > 0)
                    {
                        dt.Rows.RemoveAt(dt.Rows.Count - 1);
                    }
                }
            }
        }

        private void 导入杆塔数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string sheetName = "杆塔数据_悬垂串选型用";
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, TowerDataHead, DG_TowerData);
            if (!importSuccess)
            {
                return;
            }
            tabControl1.SelectedTab = tabPage4;//切换到第4个选项卡
            bool isDataValid = CheckTowerData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }

        private void 检查杆塔数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            tabControl1.SelectedTab = tabPage4;//切换到第4个选项卡
            bool isDataValid = CheckTowerData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }

        private void 导出杆塔数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("杆塔数据_悬垂串选型用", DG_TowerData);
            tabControl1.SelectedTab = tabPage4;//切换到第2个选项卡
        }
        /// <summary>
        /// 检查杆塔数据
        /// </summary>
        private bool CheckTowerData()
        {
            bool jud_TowerType = false;//塔型
            bool jud_PracticalH = false;//呼高m
            bool jud_Hs = false;//规划水平档距m
            bool jud_Vs = false;//规划垂直档距m
            bool jud_Mid_Lowwire = false;//中下导线距m
            bool jud_Hi_Lowwire = false;//上下导线距m
            bool jud_Bwire_Hiwire = false;//地线对最上方导线垂距            

            DG_TowerData.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage4;//切换到第4个选项卡

            for (int i = 0; i < DG_TowerData.Rows.Count; i++)
            {
                object cellValue = DG_TowerData.Rows[i].Cells[3].Value;
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()) || (cellValue.ToString() != "1" && cellValue.ToString() != "2"))// 杆塔类型，如果为空或（不等于1也不等于2）
                {
                    DG_TowerData.Rows[i].Cells[3].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerType = true;
                }
                else
                { DG_TowerData.Rows[i].Cells[3].Style.BackColor = Color.White; }

                cellValue = DG_TowerData.Rows[i].Cells[4].Value;//呼高，如果不是数字（为空已包含在内）
                if (cellValue == null || !TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerData.Rows[i].Cells[4].Style.BackColor = Color.Red;
                    jud_PracticalH = true;
                }
                else
                { DG_TowerData.Rows[i].Cells[4].Style.BackColor = Color.White; }

                cellValue = DG_TowerData.Rows[i].Cells[5].Value;//规划水平档距m，如果不是空，且不是数字
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[5].Style.BackColor = Color.White;
                }
                else
                {
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[5].Style.BackColor = Color.Red;
                        jud_Hs = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[5].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[6].Value;//规划垂直档距m，如果不是空，且不是数字
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[6].Style.BackColor = Color.White;
                }
                else
                {
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[6].Style.BackColor = Color.Red;
                        jud_Vs = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[6].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[7].Value;//中下导线距m，如果不是空，且不是数字
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[7].Style.BackColor = Color.White;
                }
                else
                {
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[7].Style.BackColor = Color.Red;
                        jud_Mid_Lowwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[7].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[8].Value;//上下导线距m，如果不是空，且不是数字
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[8].Style.BackColor = Color.White;
                }
                else
                {
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[8].Style.BackColor = Color.Red;
                        jud_Hi_Lowwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[8].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[9].Value;//地线对最上导线垂距m，如果不是空，且不是数字
                if (cellValue == null || cellValue == DBNull.Value || string.IsNullOrWhiteSpace(cellValue.ToString()))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[9].Style.BackColor = Color.White;
                }
                else
                {
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[9].Style.BackColor = Color.Red;
                        jud_Bwire_Hiwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[9].Style.BackColor = Color.White; }
                }

            }

            if (jud_TowerType == true)
            {
                DG_TowerData.Columns[3].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[3].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_PracticalH == true)
            {
                DG_TowerData.Columns[4].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[4].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Hs == true)
            {
                DG_TowerData.Columns[5].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[5].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Vs == true)
            {
                DG_TowerData.Columns[6].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[6].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Mid_Lowwire == true)
            {
                DG_TowerData.Columns[7].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[7].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Hi_Lowwire == true)
            {
                DG_TowerData.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色

            }
            else
            { DG_TowerData.Columns[8].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Bwire_Hiwire == true)
            {
                DG_TowerData.Columns[9].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色

            }
            else
            { DG_TowerData.Columns[9].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            bool isAllValid = jud_TowerType ||jud_PracticalH|| jud_Hs || jud_Vs || jud_Mid_Lowwire || jud_Hi_Lowwire || jud_Bwire_Hiwire;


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


    }
}

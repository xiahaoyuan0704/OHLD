using MySql.Data.MySqlClient;
using OHLD.Common;
using OHLD.Model;
using OHLD.Model.Structure;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.OleDb;
using System.Drawing;
using Excel = Microsoft.Office.Interop.Excel;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.IO;
using System.Linq;
using System.ComponentModel;

namespace OHLD.UI
{
    public partial class OPGW : Form
    {
        public static List<string> MXBHeader = new List<string> { "杆塔编号", "塔位里程", "测量桩号", "杆位高程", "杆位移动", "杆塔型式", "杆塔标高", "塔全高", "档距", "档内导线长"
                , "档地线根数", "水平档距", "垂直档距", "施工基面","气象区","导线型号" ,"地线型号" ,"地线2型号" ,"连续档个数" ,"转角线"
                ,"耐张段长" ,"间隔线2" ,"代表档距" ,"转角左右" ,"转角度","转角分" ,"转角秒" ,"中心桩位移" ,"接地型式" ,"后绝串型号"
                ,"后绝串数量","前绝串型号" ,"前绝串数量" ,"跳线串型号" ,"跳线串数量","后地金型号" ,"后地金数量" ,"前地金型号" ,"前地金数量" ,"导与地接头"
                ,"导重锤片数","间隔棒" ,"后导防振数" ,"前导防振数" ,"后地防振数","前地防振数" ,"后侧LV" ,"前侧LV" ,"交叉跨越" ,"导安全系数"
                ,"地安全系数" };
        public int col_MXBHeader = MXBHeader.Count;

        public static List<string> DG_OPGWHeader = new List<string> 
        {
            "杆塔编号",
            "塔型",
            "设为光缆开断塔", 
            "光缆根数",
            "塔位里程(m)",
            "塔位高程(m)",
            "杆塔型式",
            "杆塔呼高(m)",
            "塔全高(m)",
            "档距(m)",

            "档内线长(m)",
            "光缆型号",
            "气象区",
            "安全系数",
            "平均运行张力系数",
            "光缆计算平均对地高度(m)",
            "转角度数",
            "后金具串型",
            "后金具串数量",
            "后金具串绝缘子材质",

            "后金具串绝缘子型号",
            "后金具串绝缘子每肢片数",
            "前金具串串型",
            "前金具串数量",
            "前金具串绝缘子材质",
            "前金具串绝缘子型号",
            "前金具串绝缘子每肢片数",
            "防振金具型号"            
        };
        public int col_DG_OPGWMXBHeader = DG_OPGWHeader.Count;

 
        public static List<string> OPGWMXBPrompt = new List<string>
        {
            "本塔编号，不能为空",
            "本塔塔型，(注意：针对OPGW，直线必须填1、耐张填2)",
            "是否设为光缆开断塔，如设置则填“是”，如不填，则由程序自动设置",
            "本塔前侧档OPGW根数，只能是数字或为空，当塔型为“1”时，此数量必须与上一行数量相同",
            "本塔塔位里程，不能为空",
            "本塔杆位高程，单位m，只能是数字，且不能为空",
            "本塔塔型，不能为空",
            "本塔呼高，单位m，只能是数字，且不能为空",
            "塔全高，单位m，该数据影响光缆盘长，请注意检查正确性，只能是数字，且不能为空",
            "本塔前侧档的档距，单位m，只能是数字，且不能为空",

            "本塔前侧档的参考线长，单位m，只能是数字，且不能为空",
            "光缆型号，只允许填一种型号，必须是数据库中有的型号,当塔型为“1”时，此内容必须与上一行内容相同",
            "本塔前侧耐张段内的气象区，当塔型为“1”时，此内容必须与上一行数量相同",
            "本塔前侧耐张段内的OPGW安全系数，必须为大于1的数字，且当塔型为“1”时，此内容必须与上一行数量相同",
            "本塔前侧耐张段内的平均运行张力系数，必须为小于1的数字，且当塔型为“1”时，此内容必须与上一行数量相同",
            "光缆计算平均对地高度(m)，必须为大于0的数字，且当塔型为“1”时，此内容必须与上一行数量相同",
            "转角度数",
            "后金具串型",
            "后金具串数量",
            "后金具串绝缘子材质",

            "后金具串绝缘子型号",
            "后金具串绝缘子每肢片数，可为整数或空",
            "前金具串串型，如果该塔塔型为2，则此处必须有内容",
            "前金具串数量",
            "前金具串绝缘子材质",
            "前金具串绝缘子型号",
            "前金具串绝缘子每肢片数，可为整数或空",
            "防振金具型号，如全线均采用一种型号则可为空，否则要填写以便施工单位区分"
        };

        public static List<string> ResultMXBHeader = new List<string>
        {
            "杆塔编号",
            "塔位里程(m)",
            "塔位高程(m)",
            "杆塔型式",
            "杆塔呼高(m)",
            "档距(m)",
            "档内线长(m)",            
            "转角度数",

            "金具串型号",
            "金具串数量",
            "防振金具型号",
            "防振金具数量",
            "耐张段长度/代表档距(m)",
            "光缆型号",
            "光缆根数",
            "光缆盘长(m)",
            "盘号",
            "接头盒+余缆架数量(套)",
            "引下夹具数量(只)",
            "该段路径长(m)"
        };

        //表格工具
        private OleExcel excelUtil = new OleExcel();
        public OPGW()
        {
            InitializeComponent();
            this.FormClosing += OPGWMXB_FormClosing; // 手动订阅事件
            DataGridViewHelper.AddRowNumbers(this.DG_OPGWMXB);//datagridview添加行号
            DataGridViewHelper.EnableDoubleBuffering(this.DG_OPGWMXB);// 打开双缓冲区，使得datagridview刷新速度更快

            // 创建OPGWMXB的右键菜单
            ContextMenuStrip contextMenuOPGW = new ContextMenuStrip();

            ToolStripMenuItem importOPGWItem = new ToolStripMenuItem("导入OPGW用MXB");
            ToolStripMenuItem checkOPGWItem = new ToolStripMenuItem("检查OPGW用MXB");
            ToolStripMenuItem exportOPGWItem = new ToolStripMenuItem("导出OPGW用MXB");
            ToolStripMenuItem deleteOPGWItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem saveOPGWItem = new ToolStripMenuItem("保存");
            // 将菜单项添加到菜单中
            contextMenuOPGW.Items.AddRange(new ToolStripItem[] { importOPGWItem, checkOPGWItem, exportOPGWItem, deleteOPGWItem, saveOPGWItem });
            DG_OPGWMXB.ContextMenuStrip = contextMenuOPGW;// 为DataGridView分配右键菜单

            importOPGWItem.Click += (sender, e) =>
            {
                ImportOPGWMXB();
            };// 这里添加导入逻辑用的是MXB的代码

            checkOPGWItem.Click += (sender, e) =>
            {
                bool isDataValid = CheckOPGWMXB();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };// 这里添加检查逻辑
            exportOPGWItem.Click += (sender, e) =>
            {
                DataGridViewHelper.PutOutExcel("导入OPGW用MXB", DG_OPGWMXB);// 这里添加导出逻辑
            };
            deleteOPGWItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(DG_OPGWMXB);// 这里添加删除逻辑
            };
            saveOPGWItem.Click += (sender, e) => {
                DataGridViewHelper.BulkInsertDataGridToAccess(DG_OPGWMXB, "opgw_mxb", Global.LocalConnectionString);
                MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };//添加保存逻辑

        }
        private bool isInitializing = false;//防止触发其他方法
        private void OPGW_Load(object sender, EventArgs e)
        {
            isInitializing = true; // 标记初始化开始，防止触发其他方法
            this.Text = OverHLDesign.Tablename;//给窗体命名
            DataGridViewHelper.BindColumnTooltips(DG_OPGWMXB, OPGWMXBPrompt);//给DataGridView每一列设置注释提醒
            
            StartTower.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            EndTower.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读

            RearDownLeadFitting.Checked = true;
            FrontDownLeadFitting.Checked = true;
            RearStr.Checked = true;
            FrontStr.Checked = true;

            tabPage1.Text = "OPGW用MXB";
            tabPage2.Text = "工程参数";

            if (Global.CalPara.CodeVersion == "DLT 5582-2020") // 如果采用新国标DLT 5582-2020计算
                NewVersion.Checked = true;
            else
                OldVersion.Checked = true;

            NewVersion.Enabled = false;//无法点击修改，因为调用的函数都是直接从Global.CalPara.CodeVersion取得的，这里改了也没有用，影响不到调用的函数
            OldVersion.Enabled = false;//无法点击修改，因为调用的函数都是直接从Global.CalPara.CodeVersion取得的，这里改了也没有用，影响不到调用的函数

            OpgwStrainsection.Minimum = 3000;//设置光缆耐张段最大最小值，不能太小，万一比某档距还小就可能会出错
            OpgwStrainsection.Maximum = 8000;

            OpgwClamp.Minimum = 1;//设置光缆夹具最大最小值
            OpgwClamp.Maximum = 2;
            OpgwClamp.Increment = 0.5M;//每次增减0.001
            OpgwClamp.DecimalPlaces = 1;//3位小数

            OpgwMargin.Minimum = 1;//设置光缆线长裕度最大最小值
            OpgwMargin.Maximum = 2;
            OpgwMargin.Increment = 0.001M;//每次增减0.001
            OpgwMargin.DecimalPlaces = 3;//3位小数

            ProjName.Text = Global.Config.ProInf.ProjName;
            ProjNum.Text = Global.Config.ProInf.ProjNum;//工程号
            ProjVoltage.Text = Global.Config.ProInf.ProjVoltage;//工程电压等级
            ProjCircuit.Text = Global.Config.ProInf.ProjCircuit.ToString();//工程回路数，将回路数放开，便于不同回路分别出明细表
            ProjPhase.Text = Global.Config.ProInf.ProjPhase.ToString();//工程总相极数
            ProjWire.Text = Global.Config.ProInf.ProjWire.ToString();//工程导线分裂数
            ProjGroundwire.Text = Global.Config.ProInf.ProjGroundwire.ToString();//工程地线根数
            ProjOpgw.Text = Global.Config.ProInf.ProjOpgw.ToString();//工程光缆根数
            ProjWiremargin.Text = Global.Config.ProInf.ProjWiremargin.ToString();//工程线长损耗裕度
            ProjTx.Text = Global.Config.ProInf.ProjTx.ToString();//工程跳线长度
            ProjSpacer.Text = Global.Config.ProInf.ProjSpacer.ToString();//是否安装间隔棒
            ProjPage.Text = Global.Config.ProInf.ProjPage.ToString();//明细表说明页数
            ProjStrmargin.Text = Global.Config.ProInf.ProjStrmargin.ToString();//工程金具串重裕度
            ProjAbstract.Text = Global.Config.ProInf.ProjAbstract.ToString();//工程概况

            OWireSpan01.Text = Global.Config.AVHammer.OWireSpan01.ToString();//光缆1档距
            OWireSpan02.Text = Global.Config.AVHammer.OWireSpan02.ToString();//光缆2档距
            OWireSpan03.Text = Global.Config.AVHammer.OWireSpan03.ToString();//光缆3档距
            OWireSpan04.Text = Global.Config.AVHammer.OWireSpan04.ToString();//光缆4档距
            OWireSpan05.Text = Global.Config.AVHammer.OWireSpan05.ToString();//光缆5档距

            OpgwStrainsection.Text = Global.Config.OPGW.OpgwStrainsection.ToString();//OPGW应力分段数
            OpgwGroundarm.Text = Global.Config.OPGW.OpgwGroundarm.ToString();//OPGW地线臂长
            OpgwClamp.Text = Global.Config.OPGW.OpgwClamp.ToString();//OPGW引下夹具布置间隔长度
            OpgwMargin.Text = Global.Config.OPGW.OpgwMargin.ToString();//OPGW损耗量
            OpgwName.Text = Global.Config.OPGW.OpgwName.ToString();//OPGW应力

             //这些基本参数都是从主界面上继承下来的，不允许改动
            ProjName.ReadOnly = true;
            ProjNum.ReadOnly = true;
            ProjVoltage.Enabled = false;
            ProjCircuit.Enabled = false;
            ProjPhase.Enabled = false;
            ProjWire.Enabled = false;
            ProjGroundwire.Enabled = false;
            ProjOpgw.Enabled = false;
            ProjWiremargin.Enabled = false;
            ProjTx.Enabled = false;
            ProjSpacer.Enabled = false;
            ProjPage.Enabled = false;
            ProjStrmargin.Enabled = false;
            ProjAbstract.ReadOnly = true;

            OWireSpan01.Enabled = false;
            OWireSpan02.Enabled = false;
            OWireSpan03.Enabled = false;
            OWireSpan04.Enabled = false;
            OWireSpan05.Enabled = false;

            // 5 连接本地数据库，填写OPGW用MXB相关参数
            string query = "SELECT * FROM opgw_mxb";
            DataGridViewHelper.AccessToDGV(query, DG_OPGWHeader, col_DG_OPGWMXBHeader, DG_OPGWMXB);
            foreach (DataGridViewColumn column in DG_OPGWMXB.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }
            StartTower.Items.Clear();
            // 确保DataGridView至少有数据
            if (DG_OPGWMXB.Rows.Count > 1)
            {
                for (int i = 0; i < DG_OPGWMXB.Rows.Count; i++)
                {
                    string cellValue = DG_OPGWMXB.Rows[i].Cells[0].Value.ToString();// 假设第二列的数据是你想要添加到ComboBox的
                    // 添加到ComboBox
                    StartTower.Items.Add(cellValue);
                    EndTower.Items.Add(cellValue);
                }
                StartTower.Text = StartTower.Items[0].ToString();
                EndTower.Text = EndTower.Items[DG_OPGWMXB.Rows.Count - 1].ToString();
            }

            // ========== 核心修改2：强制刷新（双重保障） ==========
            DG_OPGWMXB.Refresh();
            DG_OPGWMXB.ClearSelection(); // 可选：清除默认选中，不影响格式化
            //button1.Visible = false;
            isInitializing = false; // 标记初始化完成

        }

        private void ImportOPGWMXB()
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
            string sheetName = "OPGW用MXB";
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, DG_OPGWHeader, DG_OPGWMXB);
            if (!importSuccess)
            {
                return;
            }
            foreach (DataGridViewColumn column in DG_OPGWMXB.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }

            // ========== 第三步：极简读取数据（只读DataGridView有效行） ==========
            List<string> towerList = new List<string>();
            // 遍历DataGridView，只取非NewRow的行
            foreach (DataGridViewRow row in DG_OPGWMXB.Rows)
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
            bool isDataValid = CheckOPGWMXB();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }
        private bool CheckOPGWMXB()
        {
            bool jud_TowerNum = false;//杆塔编号
            bool jud_TowerType = false;//塔型
            bool jud_OWireNum = false;//光缆数量
            bool jud_TowerMileage = false;//塔位里程
            bool jud_TowerElevation = false;//杆位高程
            bool jud_TowerModel = false;//杆塔型式
            bool jud_PracticalH = false;//呼高m
            bool jud_TotalHeight = false;//全高
            bool jud_Span = false;//档距
            bool jud_WireLength = false;//导线线长

            bool jud_OWireName = false;//光缆型号
            bool jud_WeatherName = false;//气象条件名称
            bool jud_OWirefsafety = false;//安全系数
            bool jud_EverydayTension = false;//平均运行张力
            bool jud_OWireHjz = false;//计算高度
            bool jud_OWireStr01_Type = false;//金具串型号
            bool jud_OWireStr01_Num = false;//金具串数量
            bool jud_OWireStr01_insMaterial = false;//绝缘子材质
            bool jud_OWireStr01_insType = false;//绝缘子型号
            bool jud_OWireStr01_insNum = false;//绝缘子数量
            bool jud_OWireStr02_Type = false;//金具串型号
            bool jud_OWireStr02_Num = false;//金具串数量
            bool jud_OWireStr02_insMaterial = false;//绝缘子材质
            bool jud_OWireStr02_insType = false;//绝缘子型号
            bool jud_OWireStr02_insNum = false;//绝缘子数量

            // 禁用视觉样式以确保自定义颜色生效
            DG_OPGWMXB.EnableHeadersVisualStyles = false;

            //气象区名称等的校验，以下检查的逻辑是：如果不为空，就开始检查数据，如果在数据库找不到就标红。也就是说如果为空，默认是没有问题的。 
            jud_OWireName = DataGridViewHelper.CheckColumnDataExists(cols: 11, dataGridView: DG_OPGWMXB, connectionString: Global.SQLConnectionString, tableName: "wire", columnName: "name");//光缆型号
            jud_WeatherName = DataGridViewHelper.CheckColumnDataExists(cols: 12, dataGridView: DG_OPGWMXB, connectionString: Global.SQLConnectionString, tableName: "weather", columnName: "WeatherName");//气象条件
            jud_OWireStr01_Type = DataGridViewHelper.CheckColumnDataExists(cols: 17, dataGridView: DG_OPGWMXB, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_OWireStr02_Type = DataGridViewHelper.CheckColumnDataExists(cols: 22, dataGridView: DG_OPGWMXB, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_OWireStr01_insType = DataGridViewHelper.CheckColumnPairExists(col1: 19, col2: 20, dataGridView: DG_OPGWMXB, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");
            jud_OWireStr02_insType = DataGridViewHelper.CheckColumnPairExists(col1: 24, col2: 25, dataGridView: DG_OPGWMXB, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");
            
            object cellValueNum = DG_OPGWMXB.Rows[0].Cells[3].Value;//第一行OPGW的数量
            object cellValueType = DG_OPGWMXB.Rows[0].Cells[11].Value;//第一行OPGW的型号
            object cellValueWeather = DG_OPGWMXB.Rows[0].Cells[12].Value;//第一行OPGW的气象区
            object cellValuefsafety = DG_OPGWMXB.Rows[0].Cells[13].Value;//第一行OPGW的安全系数
            object cellValueEverydayTension = DG_OPGWMXB.Rows[0].Cells[14].Value;//第一行OPGW的平均运行张力
            object cellValueHjz = DG_OPGWMXB.Rows[0].Cells[15].Value;//第一行OPGW的平均计算高度

            for (int i = 0; i < DG_OPGWMXB.Rows.Count; i++)//全部行都需要检查
            {
                object cellValue = DG_OPGWMXB.Rows[i].Cells[0].Value;

                if (MathLibrary.IsNullOrEmpty(cellValue))// 杆塔编号，如果为空
                {
                    DG_OPGWMXB.Rows[i].Cells[0].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerNum = true;
                }
                else
                { DG_OPGWMXB.Rows[i].Cells[0].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的

                cellValue = DG_OPGWMXB.Rows[i].Cells[1].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue) || (cellValue.ToString() != "1" && cellValue.ToString() != "2"))// 杆塔类型，如果为空或（不等于1也不等于2）
                {
                    DG_OPGWMXB.Rows[i].Cells[1].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerType = true;
                }
                else
                { DG_OPGWMXB.Rows[i].Cells[1].Style.BackColor = Color.White; }

                cellValue = DG_OPGWMXB.Rows[i].Cells[5].Value;//杆位高程，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_OPGWMXB.Rows[i].Cells[5].Style.BackColor = Color.Red;
                    jud_TowerElevation = true;
                }
                else
                { DG_OPGWMXB.Rows[i].Cells[5].Style.BackColor = Color.White; }

                cellValue = DG_OPGWMXB.Rows[i].Cells[6].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 杆塔型式，如果为空
                {
                    DG_OPGWMXB.Rows[i].Cells[6].Style.BackColor = Color.Red;
                    jud_TowerModel = true;
                }
                else
                { DG_OPGWMXB.Rows[i].Cells[6].Style.BackColor = Color.White; }

                cellValue = DG_OPGWMXB.Rows[i].Cells[7].Value;//杆塔呼高，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_OPGWMXB.Rows[i].Cells[7].Style.BackColor = Color.Red;
                    jud_PracticalH = true;
                }
                else
                {
                    if (Convert.ToDouble(cellValue) <= 0)//杆塔呼高，如果是负数也不行
                    {
                        DG_OPGWMXB.Rows[i].Cells[7].Style.BackColor = Color.Red;
                        jud_PracticalH = true;
                    }
                    else
                        DG_OPGWMXB.Rows[i].Cells[7].Style.BackColor = Color.White;
                }

                cellValue = DG_OPGWMXB.Rows[i].Cells[8].Value;//全高，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_OPGWMXB.Rows[i].Cells[8].Style.BackColor = Color.Red;
                    jud_TotalHeight = true;
                }
                else
                { DG_OPGWMXB.Rows[i].Cells[8].Style.BackColor = Color.White; }

                cellValue = DG_OPGWMXB.Rows[i].Cells[23].Value;//前侧金具数量，可以位数字可以为空
                if (MathLibrary.IsNullOrEmpty(cellValue) ||TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_OPGWMXB.Rows[i].Cells[23].Style.BackColor = Color.White;
                    
                }
                else
                {
                    jud_OWireStr02_Num = true; 
                    DG_OPGWMXB.Rows[i].Cells[23].Style.BackColor = Color.Red; 
                }


                if (i != DG_OPGWMXB.Rows.Count - 1)//3列、9至15列、22列，最后一行可以为空
                {
                    // 光缆数量，如果直线塔两侧型号不一样

                    cellValue = DG_OPGWMXB.Rows[i].Cells[3].Value;
                    if (DG_OPGWMXB.Rows[i].Cells[1].Value.ToString() == "1" && cellValue.ToString() != cellValueNum.ToString())
                    {
                        DG_OPGWMXB.Rows[i].Cells[3].Style.BackColor = Color.Red;// 设置背景色为红色
                        jud_OWireNum = true;
                    }
                    else
                    { DG_OPGWMXB.Rows[i].Cells[3].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的
                    cellValueNum = cellValue;

                    cellValue = DG_OPGWMXB.Rows[i].Cells[9].Value;
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))//档距，如果不是数字（为空已包含在内）
                    {
                        DG_OPGWMXB.Rows[i].Cells[9].Style.BackColor = Color.Red;
                        jud_Span = true;
                    }
                    else
                    {
                        if (Convert.ToDouble(cellValue) < 0)//档距，如果是负数也不行
                        {
                            DG_OPGWMXB.Rows[i].Cells[9].Style.BackColor = Color.Red;
                            jud_Span = true;
                        }
                        else
                            DG_OPGWMXB.Rows[i].Cells[9].Style.BackColor = Color.White;
                    }
                    //导线线长，如果不是数字（为空已包含在内）
                    cellValue = DG_OPGWMXB.Rows[i].Cells[10].Value;
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))
                    {
                        DG_OPGWMXB.Rows[i].Cells[10].Style.BackColor = Color.Red;
                        jud_WireLength = true;
                    }
                    else
                    {
                        if (Convert.ToDouble(cellValue) <= 0)//导线线长，如果是负数也不行
                        {
                            DG_OPGWMXB.Rows[i].Cells[10].Style.BackColor = Color.Red;
                            jud_WireLength = true;
                        }
                        else
                            DG_OPGWMXB.Rows[i].Cells[10].Style.BackColor = Color.White;
                    }

                    // 光缆型号，如果直线塔两侧型号不一样
                    
                    cellValue = DG_OPGWMXB.Rows[i].Cells[11].Value;
                    if (DG_OPGWMXB.Rows[i].Cells[1].Value.ToString()=="1" && cellValue.ToString() != cellValueType.ToString())
                    {
                        DG_OPGWMXB.Rows[i].Cells[11].Style.BackColor = Color.Red;// 设置背景色为红色
                        jud_OWireName = true;
                    }
                    else
                    { DG_OPGWMXB.Rows[i].Cells[11].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的
                    cellValueType = cellValue;

                    // 气象条件，如果为空
                    cellValue = DG_OPGWMXB.Rows[i].Cells[12].Value;
                    if (DG_OPGWMXB.Rows[i].Cells[1].Value.ToString() == "1" && cellValue.ToString() != cellValueWeather.ToString())
                    {
                        DG_OPGWMXB.Rows[i].Cells[12].Style.BackColor = Color.Red;// 设置背景色为红色
                        jud_WeatherName = true;
                    }
                    else
                    { DG_OPGWMXB.Rows[i].Cells[12].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的
                    cellValueWeather = cellValue;

                    //安全系数，如果不是数字（为空已包含在内）
                    cellValue = DG_OPGWMXB.Rows[i].Cells[13].Value;
                    if (!TowerLoad.IsNumeric(cellValue.ToString()) || Convert.ToDouble(cellValue) <= 0|| (DG_OPGWMXB.Rows[i].Cells[1].Value.ToString() == "1" && cellValue.ToString() != cellValuefsafety.ToString()))
                    {
                        DG_OPGWMXB.Rows[i].Cells[13].Style.BackColor = Color.Red;
                        jud_OWirefsafety = true;       
                     }
                    else
                    { DG_OPGWMXB.Rows[i].Cells[13].Style.BackColor = Color.White; }
                    cellValuefsafety = cellValue;

                    
                    //平均运行张力，如果不是数字（为空已包含在内）
                    cellValue = DG_OPGWMXB.Rows[i].Cells[14].Value;
                    if (!TowerLoad.IsNumeric(cellValue.ToString())|| Convert.ToDouble(cellValue) <= 0 || Convert.ToDouble(cellValue) >1 || (DG_OPGWMXB.Rows[i].Cells[1].Value.ToString() == "1" && cellValue.ToString() != cellValueEverydayTension.ToString()))
                    {
                        DG_OPGWMXB.Rows[i].Cells[14].Style.BackColor = Color.Red;
                        jud_EverydayTension = true;
                    }
                    else
                    { DG_OPGWMXB.Rows[i].Cells[14].Style.BackColor = Color.White; }
                    cellValueEverydayTension= cellValue;

                    //计算高度，如果不是数字（为空已包含在内）
                    cellValue = DG_OPGWMXB.Rows[i].Cells[15].Value;
                    if (!TowerLoad.IsNumeric(cellValue.ToString()) || Convert.ToDouble(cellValue) <= 0 || (DG_OPGWMXB.Rows[i].Cells[1].Value.ToString() == "1" && cellValue.ToString() != cellValueHjz.ToString()))
                    {
                        DG_OPGWMXB.Rows[i].Cells[15].Style.BackColor = Color.Red;
                        jud_OWireHjz = true;
                    }
                    else
                    { DG_OPGWMXB.Rows[i].Cells[15].Style.BackColor = Color.White; }
                    cellValueHjz = cellValue;
                    //前金具串串型，如果塔型为2，这里又为空
                    cellValue = DG_OPGWMXB.Rows[i].Cells[1].Value;
                    object cellValue2 = DG_OPGWMXB.Rows[i].Cells[11].Value;
                    if (cellValue.ToString() == "2"&&!MathLibrary.IsNullOrEmpty(cellValue2) )// 如果杆塔类型等于2，则说明是耐张塔,如果光缆有参数则说明前侧必然需要耐张串
                    { 
                        object cellValue1 = DG_OPGWMXB.Rows[i].Cells[22].Value;
                        if (MathLibrary.IsNullOrEmpty(cellValue1))//如果为空
                        {
                            DG_OPGWMXB.Rows[i].Cells[22].Style.BackColor = Color.Red;
                            jud_OWireStr02_Type = true;
                        }
                        else
                        { DG_OPGWMXB.Rows[i].Cells[22].Style.BackColor = Color.White; }
                    }
                }
                else
                {
                    DG_OPGWMXB.Rows[i].Cells[3].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[9].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[10].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[11].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[12].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[13].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[14].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[15].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[22].Style.BackColor = Color.White;

                }

                if (i != 0)//17、18两列的第1行可以为空，但其余都不能为空
                {
                    cellValue = DG_OPGWMXB.Rows[i].Cells[17].Value;
                    if (MathLibrary.IsNullOrEmpty(cellValue))// 后侧串型，如果为空
                    {
                        DG_OPGWMXB.Rows[i].Cells[17].Style.BackColor = Color.Red;// 设置背景色为红色
                        jud_OWireStr01_Type = true;
                    }
                    else
                    { DG_OPGWMXB.Rows[i].Cells[17].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的

                    cellValue = DG_OPGWMXB.Rows[i].Cells[18].Value;
                    if (MathLibrary.IsNullOrEmpty(cellValue))// 后侧串数量，如果为空
                    {
                        DG_OPGWMXB.Rows[i].Cells[18].Style.BackColor = Color.Red;// 设置背景色为红色
                        jud_OWireStr01_Num = true;
                    }
                    else
                    { DG_OPGWMXB.Rows[i].Cells[18].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的

                
                }
                else
                {
                    DG_OPGWMXB.Rows[i].Cells[17].Style.BackColor = Color.White;
                    DG_OPGWMXB.Rows[i].Cells[18].Style.BackColor = Color.White;
                }

                cellValue = DG_OPGWMXB.Rows[i].Cells[21].Value;//后金具绝缘子片数，如果不是数字（为空已包含在内）
                if (!MathLibrary.IsNullOrEmpty(cellValue) && !TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_OPGWMXB.Rows[i].Cells[21].Style.BackColor = Color.Red;
                    jud_OWireStr01_insNum = true;
                }
                else
                { DG_OPGWMXB.Rows[i].Cells[21].Style.BackColor = Color.White; }

                cellValue = DG_OPGWMXB.Rows[i].Cells[26].Value;//前金具绝缘子片数，如果不是数字（为空已包含在内）
                if (!MathLibrary.IsNullOrEmpty(cellValue) && !TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_OPGWMXB.Rows[i].Cells[26].Style.BackColor = Color.Red;
                    jud_OWireStr02_insNum = true;
                }
                else
                { DG_OPGWMXB.Rows[i].Cells[26].Style.BackColor = Color.White; }

            }

            if (jud_TowerNum)
            {
                DG_OPGWMXB.Columns[0].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else// 设置背景颜色为绿色
            {
                DG_OPGWMXB.Columns[0].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[0].DefaultCellStyle.BackColor = Color.White;
            }

            if (jud_TowerType)
            {
                DG_OPGWMXB.Columns[1].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else// 设置背景颜色为绿色
            {
                DG_OPGWMXB.Columns[1].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[1].DefaultCellStyle.BackColor = Color.White;
            }

            if (jud_OWireNum)
            {
                DG_OPGWMXB.Columns[3].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else// 设置背景颜色为绿色
            {
                DG_OPGWMXB.Columns[3].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[3].DefaultCellStyle.BackColor = Color.White;
            }

            if (jud_TowerMileage)
            {
                DG_OPGWMXB.Columns[4].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[4].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[4].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_TowerElevation)
            {
                DG_OPGWMXB.Columns[5].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[5].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[5].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_TowerModel)
            {
                DG_OPGWMXB.Columns[6].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[6].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[6].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_PracticalH)
            {
                DG_OPGWMXB.Columns[7].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[7].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[7].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_TotalHeight)
            {
                DG_OPGWMXB.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[8].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[8].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_Span)
            {
                DG_OPGWMXB.Columns[9].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[9].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[9].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_WireLength)
            {
                DG_OPGWMXB.Columns[10].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[10].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[10].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireName)
            {
                DG_OPGWMXB.Columns[11].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[11].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[11].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_WeatherName)
            {
                DG_OPGWMXB.Columns[12].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[12].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[12].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWirefsafety)
            {
                DG_OPGWMXB.Columns[13].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[13].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[13].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_EverydayTension)
            {
                DG_OPGWMXB.Columns[14].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[14].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[14].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireHjz)
            {
                DG_OPGWMXB.Columns[15].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[15].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[15].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireStr01_Type)
            {
                DG_OPGWMXB.Columns[17].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[17].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[17].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireStr01_Num)
            {
                DG_OPGWMXB.Columns[18].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[18].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[18].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色
            
            if (jud_OWireStr01_insMaterial)
            {
                DG_OPGWMXB.Columns[19].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[19].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[19].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireStr01_insType)
            {
                DG_OPGWMXB.Columns[20].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[20].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[20].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色
            if (jud_OWireStr01_insNum)
            {
                DG_OPGWMXB.Columns[21].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[21].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[21].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireStr02_Type)
            {
                DG_OPGWMXB.Columns[22].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[22].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[22].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireStr02_Num)
            {
                DG_OPGWMXB.Columns[23].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[23].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[23].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireStr02_insMaterial)
            {
                DG_OPGWMXB.Columns[24].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[24].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[24].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireStr02_insType)
            {
                DG_OPGWMXB.Columns[25].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[25].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[25].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_OWireStr02_insNum)
            {
                DG_OPGWMXB.Columns[26].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            {
                DG_OPGWMXB.Columns[26].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_OPGWMXB.Columns[26].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色
            DG_OPGWMXB.Columns[2].HeaderCell.Style.BackColor = Color.LightGreen;//这个本来不需要检查，但是人家其他的列都绿色了，就他一个没颜色会显得突兀，给他加绿色吧。

            bool isAllValid = jud_TowerNum
            || jud_TowerType
            || jud_OWireNum
            || jud_TowerMileage
            || jud_TowerElevation
            || jud_TowerModel
            || jud_PracticalH
            || jud_TotalHeight
            || jud_Span
            || jud_WireLength
            || jud_OWireName
            || jud_WeatherName
            || jud_OWirefsafety
            || jud_EverydayTension
            || jud_OWireHjz
            || jud_OWireStr01_Type
            || jud_OWireStr01_Num
            || jud_OWireStr01_insMaterial
            || jud_OWireStr01_insType
            || jud_OWireStr01_insNum
            || jud_OWireStr02_Type
            || jud_OWireStr02_Num
            || jud_OWireStr02_insMaterial
            || jud_OWireStr02_insType
            || jud_OWireStr02_insNum;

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
 
        private void OPGWMXB_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中

        {
            // 弹出确认对话框
            DialogResult result01 = MessageBox.Show("是否保存界面上的数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            switch (result01)
            {
                case DialogResult.Yes: 

                    // 执行保存操作
                    DataGridViewHelper.BulkInsertDataGridToAccess(DG_OPGWMXB, "opgw_mxb", Global.LocalConnectionString);

                    MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;

                case DialogResult.Cancel:
                    // 取消关闭操作
                    e.Cancel = true;
                    return;
            }
        }

        private void 第1步生成OPGW用MXB_Click(object sender, EventArgs e)
        {
            string sheetName = "MXB";
            DialogResult confirmResult = MessageBox.Show
            (
                $"请准备包含表名为【{sheetName}】的excel文件\r\n是否继续选择文件？",
                "导入确认",
                MessageBoxButtons.OKCancel,
                MessageBoxIcon.Warning
            );

            // 点击取消或关闭提示框，直接终止流程
            if (confirmResult != DialogResult.OK)
                return; // ❌ 取消

            // 2. 确认后，才初始化并显示文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Excel files (*.xls,*.xlsx,*.xlsm)|*.xls;*.xlsx;*.xlsm",
                Title = $"请选择包含【{sheetName}】的excel文件",
                FilterIndex = 1,
                DefaultExt = "xls",
                Multiselect = false,
                RestoreDirectory = true, // 记住上次选择的目录
                CheckFileExists = true,  // 检查文件是否存在
                CheckPathExists = true   // 检查路径是否存在
            };

            // 3. 显示文件选择对话框：点击取消/×，直接终止
            if (openFileDialog.ShowDialog() != DialogResult.OK)
            {
                return; // ❌ 取消
            }
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Sheets xlWorkSheets = null;       // 新增
            Excel.Worksheet xlWorksheet = null;
            Excel.Worksheet xlmxb = null;

            string excelFilePath = openFileDialog.FileName;
            bool needKeepExcelOpen = false;  // 👈 核心标记：校验失败需要保持Excel打开
            try
            {
                xlApp = new Excel.Application();
                xlApp.Visible = false; // 默认后台运行
                xlApp.DisplayAlerts = false; // 禁用弹窗
                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                xlWorkSheets = xlWorkBook.Sheets;
                bool judgement01 = false;//作为是否有导入MXB的判断
                bool judgement02 = false;//作为是否有工程数据的判断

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
                        if (sheet.Name == "OPGW用MXB")
                        {
                            judgement02 = true;
                        }
                    }
                    finally
                    {
                        // 释放遍历中的sheet对象（关键！）
                        if (sheet != null && sheet != xlmxb)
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
                        MessageBox.Show($"表里缺少名为【{sheetName}】的工作表，本操作终止");
                        return false;
                    }
                    if (judgement02)
                    {
                        MessageBox.Show("表里已有名为【OPGW用MXB】的工作表，本操作终止");
                        return false;
                    }
                    return true;
                }

                if (!CheckValidation())
                {
                    xlApp.Visible = true;
                    needKeepExcelOpen = true;  // 👈 标记：不释放
                    return;
                }

                (object[,] arrGTMXB, int rowMXB) = ExcelHelper.LoadExcelData(excelFilePath, sheetName, col_MXBHeader);//将MXB导入二维数组，行数也取出来放到变量rowmxb
                xlWorksheet = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;
                string[] arr = MXBHeader.ToArray();
                //比对二维数组的第一行(也就是表头行)与arr数组的每一个元素是不是一致，作为要导入的列是否有问题的判断
                bool jud_TableHead = false;

                for (int i = 1; i <= col_MXBHeader; i++)
                {
                    if (!Convert.ToString(arrGTMXB[1, i]).Contains(arr[i - 1]))
                    {
                        jud_TableHead = true;
                        ExcelHelper.SetCellBackColor(xlWorksheet, 1, i, Color.Red);
                        MessageBox.Show($"第{i}列有问题，其表头行应该包含'{arr[i - 1]}'相关内容，本操作终止，请检查文件", "表头校验失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        continue;
                    }
                }
                if (jud_TableHead == true)
                {
                    MessageBox.Show($"“{sheetName}”中的表头行与 安徽院通用的杆塔明细表 表头行不一致（列数、表头行文字均不允许修改），请检查！", "表头校验失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    xlApp.Visible = true;
                    needKeepExcelOpen = true;  // 👈 标记：不释放
                    return;
                }

                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();
                progressForm.Text = "开始处理表格，请稍等……";

                (object[,] arrmxb, int rowmxb) = ExcelHelper.LoadExcelData(excelFilePath, sheetName, col_MXBHeader);//将导入MXB导入二维数组，行数也取出来放到变量rowmxb

                // 新建工程数据表
                xlWorksheet = (Excel.Worksheet)xlWorkBook.Sheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                xlWorksheet.Name = "OPGW用MXB";
                // 生成表头
                ExcelHelper.SetRangeValue(xlWorksheet, 1, 1, 1, DG_OPGWHeader.Count, DG_OPGWHeader.ToArray());

                // 导地线平均对地高度
                int hdi = 0;
                switch (Global.Config.ProInf.ProjVoltage)
                {
                    case "110": hdi = 30; break;
                    case "220": hdi = 35; break;
                    case "330": hdi = 45; break;
                    case "500": case "±500": case "±660": hdi = 55; break;
                    case "750": hdi = 80; break;
                    case "±800": hdi = 50; break;
                    case "1000": hdi = 100; break;
                    case "±1100": hdi = 65; break;
                }
                // 添加批注（封装方法已处理内部释放）
                ExcelHelper.AddCellComment(xlWorksheet, 1, 2, "程序:\n暂按MXB判断，如某直线塔采用耐张型地线支架，则需将该塔型修改为2");
                ExcelHelper.AddCellComment(xlWorksheet, 1, 3, "程序:\n本程序能够自动完成光缆开断塔设置，但也支持手动设置某塔为光缆开断塔，如需手动设置请在该列填写“是”");
                ExcelHelper.AddCellComment(xlWorksheet, 1, 4, "程序:\n请根据实际情况修改光缆数量");
                ExcelHelper.AddCellComment(xlWorksheet, 1, 12, "程序:\n需采用数据库中已有型号，请注意修改");
                ExcelHelper.AddCellComment(xlWorksheet, 1, 13, "程序:\n需采用数据库中已有气象区，请注意修改");
                ExcelHelper.AddCellComment(xlWorksheet, 1, 14, "程序:\n暂全部按照地线安全系数取值，请注意修改");
                ExcelHelper.AddCellComment(xlWorksheet, 1, 15, $"程序:\n暂全部按0.25取值，请注意修改");//平均运行张力
                ExcelHelper.AddCellComment(xlWorksheet, 1, 16, $"程序:\n暂全部按" + hdi + "取值，请注意修改");
                ExcelHelper.AddCellComment(xlWorksheet, 1, 28, $"程序:\n不需采用数据库中已有型号");
                // 设置单元格格式
                ExcelHelper.SetRangeFontColor(xlWorksheet, "C:D", Color.Red);
                ExcelHelper.SetRangeFontColor(xlWorksheet, "L:L", Color.Red);
                ExcelHelper.SetRangeFontColor(xlWorksheet, "N:P", Color.Red);
                ExcelHelper.SetBordersLine(xlWorksheet, $"A1:AB{rowMXB}", Excel.XlLineStyle.xlContinuous);

                // 数据下拉选项
                ExcelHelper.SetRangeValidation(xlWorksheet, $"B2:B{rowMXB}", new List<string> { "1", "2" });
                ExcelHelper.SetRangeValidation(xlWorksheet, $"C2:C{rowMXB}", new List<string> { "是", "" });
                ExcelHelper.SetRangeValidation(xlWorksheet, $"D2:D{rowMXB}", new List<string> { "1", "2", "3", "4" });
                ExcelHelper.SetRangeValidation(xlWorksheet, $"T2:T{rowMXB}", new List<string> { "复合", "瓷", "玻璃" });
                ExcelHelper.SetRangeValidation(xlWorksheet, $"Y2:Y{rowMXB}", new List<string> { "复合", "瓷", "玻璃" });
                ExcelHelper.SetRangeValidation(xlWorksheet, $"V2:V{rowMXB}", new List<string> { "1", "2", "3", "4", "5", "6"});// 绝缘子数量
                ExcelHelper.SetRangeValidation(xlWorksheet, $"AA2:AA{rowMXB}", new List<string> { "1", "2", "3", "4", "5", "6" });// 绝缘子数量
                object[,] OPGWArr = new object[rowMXB, col_DG_OPGWMXBHeader];//工程数据，由杆塔明细表确定行数
                
                string Owire = arrGTMXB[2, 17].ToString();//光缆型号;
                string weatherArea = arrGTMXB[2,15].ToString();//气象区名称;                
                string Owiresafty = arrGTMXB[2,51].ToString();//导线安全系数;

                for (int i = 2; i <= rowMXB; i++)//将杆塔明细表中的数据和导入MXB中的数据处理好后放入ProjArr的二维数组里，然后将这个二维数组直接赋值到excel表，这样快。
                {
                    if (rowMXB <= 0) continue;
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (rowMXB)));
                    progressForm.Text = $"正在处理excel表格格式，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新

                    OPGWArr[i-2, 0] = arrGTMXB[i, 1]; //杆塔编号arrGTMXB的第1行是表头，第2行是内容
                    OPGWArr[i-2, 1] = Convert.ToString(arrGTMXB[i, 21]) != "" ? 2 : 1; //杆塔类型（耐张塔2/直线塔1）

                    OPGWArr[i - 2, 3] = ProjOpgw.Text; //光缆根数
                    OPGWArr[i - 2, 4] = arrGTMXB[i, 2]; //塔位里程
                    OPGWArr[i - 2, 5] = arrGTMXB[i, 7];///塔位高程
                    OPGWArr[i - 2, 6] = arrGTMXB[i, 6]; //杆塔形式
                    OPGWArr[i - 2, 7] = arrGTMXB[i, 7]; //杆塔呼高
                    OPGWArr[i - 2, 8] = arrGTMXB[i, 8]; //杆塔全高
                    OPGWArr[i - 2, 9] = arrGTMXB[i, 9]; //档距
                    OPGWArr[i - 2, 10] = arrGTMXB[i, 10]; //档内线长
                    if (i == 2)//如果是第一行数据，则直接赋值，如果是最后一行数据，则不赋值
                    {
                        OPGWArr[i - 2, 11] = Owire;//光缆型号;
                        OPGWArr[i - 2, 12] = weatherArea;//气象区名称;                
                        OPGWArr[i - 2, 13] = Owiresafty;//导线安全系数;
                    }
                    else
                    {
                        if (!MathLibrary.IsNullOrEmpty(arrGTMXB[i, 17]) && arrGTMXB[i, 17].ToString() != Owire)//气象区
                        {
                            OPGWArr[i - 2, 11] = arrGTMXB[i, 17];
                            Owire = arrGTMXB[i, 17].ToString();
                        }
                        else
                        { OPGWArr[i - 2, 11] = Owire; }

                        if (!MathLibrary.IsNullOrEmpty(arrGTMXB[i, 15]) && arrGTMXB[i, 15].ToString() != weatherArea)//导线型号
                        {
                            OPGWArr[i - 2, 12] = arrGTMXB[i, 15];
                            weatherArea = arrGTMXB[i, 15].ToString();
                        }
                        else
                        { OPGWArr[i - 2, 12] = weatherArea; }

                        if (!MathLibrary.IsNullOrEmpty(arrGTMXB[i, 51]) && arrGTMXB[i, 51].ToString() != Owiresafty)//地线型号
                        {
                            OPGWArr[i - 2, 13] = arrGTMXB[i, 51];
                            Owiresafty = arrGTMXB[i, 51].ToString();
                        }
                        else
                        { OPGWArr[i - 2, 13] = Owiresafty; }
                    }

                    OPGWArr[i - 2, 14] = 0.25; //平均运行张力系数
                    OPGWArr[i - 2, 15] = hdi; //光缆计算平均对地高度(m)
                    OPGWArr[i - 2, 16] = $"{arrGTMXB[i, 24]}{arrGTMXB[i, 25]}{arrGTMXB[i, 26]}{arrGTMXB[i, 27]}";//转角度数
                    OPGWArr[i - 2, 17] = arrGTMXB[i, 36];//后金具串型
                    OPGWArr[i - 2, 18] = arrGTMXB[i, 37];//后金具数量

                    OPGWArr[i - 2, 22] = arrGTMXB[i, 38];//前金具型号
                    OPGWArr[i - 2, 23] = arrGTMXB[i, 39];//前金具数量
                }
                // 将数据写入Excel表格
                ExcelHelper.SetRangeValue(xlWorksheet, 2,1, rowMXB,col_DG_OPGWMXBHeader, OPGWArr);
                progressForm.Close();
                // 保存并关闭Excel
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
                GC.WaitForPendingFinalizers();
            }
        }

        private void 导入OPGW用MXBToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ImportOPGWMXB();
        }

        private void 检查OPGW用MVBToolStripMenuItem_Click(object sender, EventArgs e)
        {
            CheckOPGWMXB();
        }

        private void 导出OPGW用MXBToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("OPGW用MXB", DG_OPGWMXB);// 这里添加导出逻辑
        }



        private void OPGWmxb_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckOPGWMXB();
            if (isDataValid)
            {
                return;
            }
            //2判断起始塔号和终止他号谁先谁后，如果终止塔号在起始塔号前面，就要提示并退出
            int startRowIndex = -1;
            int endRowIndex = -1;
            string startText = StartTower.Text.Trim();
            string endText = EndTower.Text.Trim();

            foreach (DataGridViewRow row in DG_OPGWMXB.Rows)
            {
                if (row.IsNewRow) continue;

                // 安全获取单元格值
                string cellValue = row.Cells[0].Value?.ToString().Trim() ?? "";

                if (cellValue == startText)
                    startRowIndex = row.Index;

                if (cellValue == endText)
                    endRowIndex = row.Index;

                // 两个都找到了，提前退出循环，更快
                if (startRowIndex != -1 && endRowIndex != -1)
                    break;
            }            
            if (startRowIndex == -1)// 校验：没找到起始塔号
            {
                MessageBox.Show($"未找到起始塔号：{startText}");
                return;
            }            
            if (endRowIndex == -1)// 校验：没找到终止塔号
            {
                MessageBox.Show($"未找到终止塔号：{endText}");
                return;
            }            
            if (startRowIndex >= endRowIndex)// 校验：顺序错误
            {
                MessageBox.Show("终算塔号必须在起算塔号后面，请重新选择！");
                return;
            }
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Sheets xlWorkSheets = null;

            try
            {
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    return;
                }
                int lastrowMXB = DG_OPGWMXB.Rows.Count;//确定MXB的行数 
                if (lastrowMXB <= 1)
                {
                    MessageBox.Show("请先导入至少两行的OPGW用MXB！");
                    return;
                }

                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();
                progressForm.Text = $"请稍等，正在进行光缆分盘……";

                startText = StartTower.Text.Trim();
                endText = EndTower.Text.Trim();
                startRowIndex = -1;
                endRowIndex = -1;
                //头尾要写“是”
                foreach (DataGridViewRow row in DG_OPGWMXB.Rows)
                {
                    if (row.IsNewRow) continue;

                    string cell1Value = row.Cells[0].Value?.ToString().Trim() ?? "";

                    if (cell1Value == startText)
                    {
                        row.Cells[2].Value = "是";
                        startRowIndex = row.Index; // 记录起始行号
                    }
                    if (cell1Value == endText)
                    {
                        row.Cells[2].Value = "是";
                        endRowIndex = row.Index; // 记录结束行号
                    }
                }
                // 对于地3和第11列，如果不一致则要强行光缆开断
                if (startRowIndex >= 0 && endRowIndex > startRowIndex)
                {

                    for (int i = startRowIndex + 1; i < endRowIndex; i++)
                    {
                        DataGridViewRow currentRow = DG_OPGWMXB.Rows[i];
                        if (currentRow.IsNewRow) break;

                        //3列前后不一致，则第二列填写“是”
                        string currentVal3 = Convert.ToString(currentRow.Cells[3].Value).Trim();
                        string prevVal3 = Convert.ToString(DG_OPGWMXB.Rows[i - 1].Cells[3].Value).Trim();
                        //11列前后不一致，则第二列填写“是”
                        string currentVal11 = Convert.ToString(currentRow.Cells[11].Value).Trim();
                        string prevVal11 = Convert.ToString(DG_OPGWMXB.Rows[i - 1].Cells[11].Value).Trim();

                        if (currentVal3 != prevVal3 || currentVal11 != prevVal11) 
                        {
                            currentRow.Cells[2].Value = "是";
                        }
                    }
                }
                if (startRowIndex >= 0 && endRowIndex > startRowIndex)
                {
                    double maxLength = Convert.ToDouble(OpgwStrainsection.Value);
                    double sum = 0;

                    // 从第一个“是”开始，到最后一个“是”的前一行
                    int i = startRowIndex;
                    while (i < endRowIndex)
                    {
                        DataGridViewRow currentRow = DG_OPGWMXB.Rows[i];
                        if (currentRow.IsNewRow) break;

                        double num = Convert.ToDouble(currentRow.Cells[9].Value);

                        // 关键：判断 累加后是否超限
                        if (sum + num > maxLength)
                        {
                            int markRow = -1;
                            for (int back = i; back >= startRowIndex; back--)
                            {
                                var backRow = DG_OPGWMXB.Rows[back];
                                string col1 = backRow.Cells[1].Value?.ToString().Trim() ?? "";

                                if (col1 == "2") // 第1列 = 2
                                {
                                    markRow = back;
                                    break;
                                }
                            }

                            // 找到就标记“是”
                            if (markRow != -1)
                            {
                                DG_OPGWMXB.Rows[markRow].Cells[2].Value = "是";

                                // 累加器重置：从标记行开始重新算
                                sum = 0;
                                for (int j = markRow; j <= i; j++)
                                {
                                    sum += Convert.ToDouble(DG_OPGWMXB.Rows[j].Cells[9].Value);
                                }

                                i++; // 继续下一行
                            }
                            else
                            {
                                // 没找到符合条件的行，直接加，继续走
                                sum += num;
                                i++;
                            }
                        }
                        else
                        {
                            // 没超限，正常累加
                            sum += num;
                            i++;
                        }
                    }
                }
                lastrowMXB = endRowIndex - startRowIndex + 1;//重新确定MXB的行数


                progressForm.Text = $"请稍等，正在生成明细表封面……";
                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);//创建工作簿
                // ====================== 【核心修复】绑定 Excel 关闭事件 ======================
                xlWorkBook.BeforeClose += (ref bool cancel) =>
                {
                    try
                    {
                        ExcelHelper.ReleaseObject(xlWorkBook);
                        ExcelHelper.ReleaseObject(xlApp);
                    }
                    catch { }
                };


                xlWorkSheet = null;//创建工作表
                xlApp.Visible = false;//不显示Excel界面
                xlApp.DisplayAlerts = false; // 禁用警告提示
                xlWorkSheets = xlWorkBook.Sheets;//获取工作表集合

                // 删除多余工作表（保留第一个）
                while (xlWorkSheets.Count > 1)
                {
                    Excel.Worksheet lastSheet = (Excel.Worksheet)xlWorkSheets[xlWorkSheets.Count];
                    lastSheet.Delete();
                    ExcelHelper.ReleaseObject(lastSheet);
                }

                // 1设置第一个工作表为封面页
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets[1];
                xlWorkSheet.Name = "封面_光缆明细表";
                string volNum = "";
                if (Global.Config.ProInf.ProjVoltage.ToString() == "110"
                    || Global.Config.ProInf.ProjVoltage.ToString() == "220"
                    || Global.Config.ProInf.ProjVoltage.ToString() == "330"
                    || Global.Config.ProInf.ProjVoltage.ToString() == "500"
                    )
                { volNum = $"{Global.Config.ProInf.ProjNum}S-D04"; }
                else
                { volNum = $"{Global.Config.ProInf.ProjNum}S-D07"; }
                ExcelCoverSet(xlWorkSheet, volNum, Global.Config.ProInf.ProjName);//调用表格的格式处理和不变化内容填写
                ExcelCoverPageSet(xlWorkSheet);//打印页面设置
                //2添加“参数设置”表
                ExcelHelper.AddWorksheet(xlWorkSheets, 2, "参数设置");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["参数设置"];
                OverHLDesign.ExcelUnchangingParaSet(xlApp, xlWorkSheet);//表格的格式处理和不变化内容填写
                OverHLDesign.ExcelBasicParaSet(xlWorkSheet);//工程基本参数内容填写

                ExcelHelper.SetRangeValue(xlWorkSheet, 5, 7, 1, 2, new int[2] { Global.Config.AVHammer.OWireSpan01, Global.Config.AVHammer.OWireSpan01 });
                ExcelHelper.SetRangeValue(xlWorkSheet, 5, 10, 1, 2, new int[2] { Global.Config.AVHammer.OWireSpan02, Global.Config.AVHammer.OWireSpan02 });
                ExcelHelper.SetRangeValue(xlWorkSheet, 5, 13, 1, 2, new int[2] { Global.Config.AVHammer.OWireSpan03, Global.Config.AVHammer.OWireSpan03 });
                ExcelHelper.SetRangeValue(xlWorkSheet, 5, 16, 1, 2, new int[2] { Global.Config.AVHammer.OWireSpan04, Global.Config.AVHammer.OWireSpan04 });
                ExcelHelper.SetRangeValue(xlWorkSheet, 5, 19, 1, 2, new int[2] { Global.Config.AVHammer.OWireSpan05, Global.Config.AVHammer.OWireSpan05 });
                ExcelHelper.SetRangeValue(xlWorkSheet, 13, 4, 1, 11, new object[11]
                {
                    Convert.ToDouble(OpgwStrainsection.Value),
                    Convert.ToDouble(OpgwGroundarm.Text),0,0,
                    Convert.ToDouble(OpgwClamp.Text),0,0,
                    Convert.ToDouble(OpgwMargin.Value),0,0,
                    OpgwName.Text
                });
                
                //3 添加"OPGW用MXB"
                ExcelHelper.AddWorksheet(xlWorkSheets, 3, "OPGW用MXB");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["OPGW用MXB"];
                ExcelHelper.SetRangeValue(
                    xlWorkSheet,                  // 目标工作表
                    1,                            // 起始行：第1行
                    1,                            // 起始列：第1列
                    endRowIndex - startRowIndex + 2,        // 行数：第n行到第m行，合计有m-n+1行，再加上表头，就是m-n+2（含表头）
                    col_DG_OPGWMXBHeader,                           // 列数
                    DataGridViewHelper.PutOutArrInRow(DG_OPGWMXB, col_DG_OPGWMXBHeader, startRowIndex, endRowIndex) //将二维数组中的数据导入到Excel工作表中，这样速度最快
                );

                //4 添加"OPGW光缆参数表"
                progressForm.Text = $"请稍等，正在提取光缆参数……";
                ExcelHelper.AddWorksheet(xlWorkSheets, 4, "OPGW光缆参数表");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["OPGW光缆参数表"];
                object[] ARRwire = DataGridViewHelper.GetDistinctColumn(11, DG_OPGWMXB);//获取第11列所有不重复的值，OPGW导线型号
                for (int i = 0; i < ARRwire.Length; i++)
                {
                    string cellValue = Convert.ToString(ARRwire[i]);
                    ExcelHelper.SetCellValue(xlWorkSheet, i + 2, 1, cellValue);// 写入第1列
                    string sql = "SELECT * FROM wire WHERE name = @Name";
                    var parameters = new List<MySqlParameter> { new MySqlParameter("@Name", cellValue) };
                    Conductor wirename = Global.dbSystem.GetDataTable(sql, parameters.ToArray()).ToSingleModel<Conductor>(); //导线
                    if (wirename != null)
                    {
                        object[,] Arrwire = new object[1, 10] { { wirename.area, wirename.diameter, wirename.RTS, wirename.weight, wirename.elas, wirename.alpha, wirename.coolvalue, wirename.linef, wirename.dancingCoff, "OPGW" } };
                        ExcelHelper.SetRangeValue(xlWorkSheet, i + 2, 2, 1, 10, Arrwire);
                    }
                }

                string[] ArrHead = new string[] { "型号", "截面积(mm2)", "直径(mm)", "额定拉断力(N)", "单位质量(kg/m)", "弹性模量(N/mm2)", "温度膨胀系数", "新线降温值(℃)", "新线系数", "防舞增重系数", "备注" };
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, 11, ArrHead);// 写入第3列

                //5 添加"OPGW光缆明细表"
                ExcelHelper.AddWorksheet(xlWorkSheets, 5, "光缆明细表");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["光缆明细表"];

                opgwMXBExcelSet(xlWorkSheet);//格式调整
                opgwMXBPageSet(xlApp, xlWorkSheet, lastrowMXB);//设置opgwMXB打印区域格式
                int panNum = 0;
                object[,] resultMXB = new object[lastrowMXB * 2, ResultMXBHeader.Count];//创建一个二维数组，用于存储光缆明细表数据，但不包括表头行

                for (int i = 0; i < lastrowMXB; i++) //遍历所有MXB
                {
                    int progress = 100 * (i) / (lastrowMXB-1);
                    progressForm.Text = "请稍等，正在生成光缆明细表……";
                    progressForm.UpdateProgress(progress);//进度条启动更新
                    Application.DoEvents(); // 必须加！让界面实时刷新
                    System.Threading.Thread.Sleep(100); // 模拟耗时操作

                    int iDG = startRowIndex + i;
                    resultMXB[i * 2, 0] = DG_OPGWMXB.Rows[iDG].Cells[0].Value;//☆杆塔编号
                    resultMXB[i * 2, 1] = DG_OPGWMXB.Rows[iDG].Cells[4].Value;//☆塔位里程
                    resultMXB[i * 2, 2] = DG_OPGWMXB.Rows[iDG].Cells[5].Value;//☆塔位高程(m)",
                    resultMXB[i * 2, 3] = DG_OPGWMXB.Rows[iDG].Cells[6].Value;//☆杆塔型式",
                    resultMXB[i * 2, 4] = DG_OPGWMXB.Rows[iDG].Cells[7].Value;//☆杆塔呼高(m)",
                    if (i != lastrowMXB - 1)//最后一行的档距和线长时最后一个塔后面的，不应包含在内
                    {
                        resultMXB[i * 2 + 1, 5] = DG_OPGWMXB.Rows[iDG].Cells[9].Value;//☆档距(m)",
                        resultMXB[i * 2 + 1, 6] = DG_OPGWMXB.Rows[iDG].Cells[10].Value;//☆档内线长(m)",
                        resultMXB[i * 2 + 1, 13] = DG_OPGWMXB.Rows[iDG].Cells[11].Value;//☆光缆型号",
                        resultMXB[i * 2 + 1, 14] = DG_OPGWMXB.Rows[iDG].Cells[3].Value;//☆光缆根数",
                    }
                    
                    resultMXB[i * 2, 7] = DG_OPGWMXB.Rows[iDG].Cells[16].Value;//☆转角度数",
                    if (!(RearStr.Checked == false && iDG == startRowIndex))//☆后金具串型号",
                    {
                        resultMXB[i * 2, 8] = DG_OPGWMXB.Rows[iDG].Cells[17].Value;
                        resultMXB[i * 2, 9] = DG_OPGWMXB.Rows[iDG].Cells[18].Value;//☆金具串数量",
                    }
                    if (!(FrontStr.Checked == false && iDG == endRowIndex))//☆前金具串型号",
                    {
                        resultMXB[i * 2 + 1, 8] = DG_OPGWMXB.Rows[iDG].Cells[22].Value;
                        resultMXB[i * 2 + 1, 9] = DG_OPGWMXB.Rows[iDG].Cells[23].Value;//☆金具串数量",
                    }

                    resultMXB[i * 2, 10] = DG_OPGWMXB.Rows[iDG].Cells[27].Value;//☆防振金具型号",

                    //☆防振金具数量前后侧塔之间的防震锤安装方案的计算
                    int OnumFront = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[iDG].Cells[3].Value) ? 0 : Convert.ToInt32(DG_OPGWMXB.Rows[iDG].Cells[3].Value);
                    if (i < lastrowMXB - 1 && OnumFront != 0)//☆防振金具数量",不能到lastrowMXB，否则就会越界
                    {
                        double ham = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[iDG].Cells[9].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[iDG].Cells[9].Value);
                        string hammerCount = GetHammerCount(ham, OnumFront);
                        resultMXB[i * 2 + 1, 11] = hammerCount;
                        resultMXB[i * 2 + 2, 11] = hammerCount;
                    } 

                    //接头盒+余缆架数量，光缆盘号
                    if (!MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[iDG].Cells[2].Value) && DG_OPGWMXB.Rows[iDG].Cells[2].Value.ToString() == "是")
                    {
                        panNum += 1;
                        ExcelHelper.SetCellBackColor(xlWorkSheet, 2 * i + 2, 1, Color.LightGray);
                        int OnumBack = 0;
                        if (iDG != 0)//看这个塔的后侧光缆几根
                        {
                            OnumBack = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[iDG - 1].Cells[3].Value) ? 0 : Convert.ToInt32(DG_OPGWMXB.Rows[iDG - 1].Cells[3].Value);
                        }

                        //这个塔的前侧光缆几根
                        int Onum = Math.Max(OnumBack, OnumFront);
                        resultMXB[i * 2, 17] = Onum;//看该塔两侧的光缆数，取光缆数多的那个数字作为接头盒和余缆架的数量。
                        double rawValue = Onum * (Convert.ToInt32(DG_OPGWMXB.Rows[iDG].Cells[8].Value) + Convert.ToInt32(OpgwGroundarm.Text) - 8) / Convert.ToInt32(OpgwClamp.Value);
                        int intValue = (int)Math.Round(rawValue);// 2. 四舍五入成整数（解决 double 除不尽问题）
                        int evenValue = intValue % 2 == 0 ? intValue : intValue + 1;
                        resultMXB[i * 2, 18] = evenValue;// 4. 最终赋值
                        //光缆盘号，最后一个杆塔的前方不需要盘号
                        string panhao = "";

                        if (i < lastrowMXB - 1)
                        {
                            if (OnumFront == 1)//如果有光缆
                            {
                                panhao = $"-1";//盘号"
                            }
                            else if (OnumFront == 2)
                            {
                                panhao = $"-1/2";//盘号"
                            }
                            else if (OnumFront == 3)
                            {
                                panhao = $"-1/2/3";//盘号
                            }
                            else if (OnumFront == 4)
                            {
                                panhao = $"-1/2/3/4";//盘号
                            }
                            resultMXB[i * 2 + 1, 16] = $"{OpgwName.Text}-{panNum}{panhao}";//盘号"
                        }
                        else
                        {
                            resultMXB[i * 2 + 1, 16] = "/";//盘号
                        }
                    }
                }

                // 第一基塔后侧的防振金具安装数量，根据 RearStr.Checked
                if (RearStr.Checked == true && startRowIndex != 0)// 需要考虑后侧，且后侧有数据
                {
                    int OnumRear = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[startRowIndex-1].Cells[3].Value)
                        ? 0
                        : Convert.ToInt32(DG_OPGWMXB.Rows[startRowIndex-1].Cells[3].Value);

                    if (OnumRear != 0)
                    {
                        // 取 第一行的上一行档距
                        double ham = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[startRowIndex - 1].Cells[9].Value)
                            ? 0
                            : Convert.ToDouble(DG_OPGWMXB.Rows[startRowIndex - 1].Cells[9].Value);

                        resultMXB[0, 11] = GetHammerCount(ham, OnumRear);
                    }
                    
                }
                // 最后一基塔前侧的防振金具安装数量，根据 FrontStr.Checked
                if (FrontStr.Checked == true)
                {
                    int lastIDG = startRowIndex + (lastrowMXB - 1);
                    int OnumFront = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[lastIDG].Cells[3].Value)
                        ? 0
                        : Convert.ToInt32(DG_OPGWMXB.Rows[lastIDG].Cells[3].Value);
                    if (OnumFront != 0)
                    {
                        // 取最后一行档距
                        double ham = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[lastIDG].Cells[9].Value)
                            ? 0
                            : Convert.ToDouble(DG_OPGWMXB.Rows[lastIDG].Cells[9].Value);

                        resultMXB[lastrowMXB * 2 - 1, 11] = GetHammerCount(ham, OnumFront);
                    }
                }
                progressForm.UpdateProgress(100);//进度条启动更新
                Application.DoEvents();  // 强制刷新界面
                System.Threading.Thread.Sleep(50); // 给界面一点点时间显示
                progressForm.Text = $"请稍等，正在处理明细表格式……";
                double margin = Convert.ToDouble(OpgwMargin.Value);
                double armLength = Convert.ToDouble(OpgwGroundarm.Text);
                GetSumAndRepSpan(DG_OPGWMXB, startRowIndex, endRowIndex, 1, "2", resultMXB, 12);// 每个耐张段长和代表档距
                GetSumAddLeading(DG_OPGWMXB, startRowIndex, endRowIndex, 2, "是", resultMXB, 15, margin, armLength);// 每盘光缆的盘长
                GetSum(DG_OPGWMXB, startRowIndex, endRowIndex, 2, "是", resultMXB, 19);// 每盘光缆对应的耐张段求和：从 startRowIndex 开始，到下一个“是”为止，不超过 endRowIndex
                
                //对第一个塔引下和最后一个塔引下的处理
                if (RearDownLeadFitting.Checked == false)
                {
                    resultMXB[0, 17] = "/";
                    resultMXB[0, 18] = "/";
                }
                if (FrontDownLeadFitting.Checked == false)
                {
                    resultMXB[lastrowMXB * 2 - 2, 17] = "/";
                    resultMXB[lastrowMXB * 2 - 2, 18] = "/";
                }

                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, lastrowMXB * 2, ResultMXBHeader.Count, resultMXB);// 写入数据
                ExcelHelper.SetBordersLine(xlWorkSheet, "A1:T" + (lastrowMXB * 2 + 1), Excel.XlLineStyle.xlContinuous);// 设置边框
                ExcelHelper.SetWrapText(xlWorkSheet, "1:1", true);//// 第1行自动换行

                for (int i = 0; i < lastrowMXB; i++)//对5到6列合并单元格
                {
                    int iDG = startRowIndex + i;
                    if (lastrowMXB <= 0) continue;
                    int[] targetColumns0 = { 1, 2, 3, 4, 5, 8, 18, 19 };
                    foreach (int col in targetColumns0)
                    {
                        ExcelHelper.MergeCells(xlWorkSheet, i * 2 + 2, col, 2, 1);//合并单元格。
                    }
                    if (Convert.ToInt32(DG_OPGWMXB.Rows[iDG].Cells[1].Value) == 1)//判断塔型
                    {
                        int[] targetColumns1 = { 9, 10 };
                        foreach (int col in targetColumns1)
                        {
                            ExcelHelper.MergeCells(xlWorkSheet, i * 2 + 2, col, 2, 1);//合并单元格。
                        }
                    }
                    int[] targetColumns2 = { 6, 7, 11, 14, 15 };
                    if (i != lastrowMXB - 1)
                    {
                        foreach (int col in targetColumns2)
                        {
                            ExcelHelper.MergeCells(xlWorkSheet, i * 2 + 3, col, 2, 1);//合并单元格。
                        }
                    }
                }
                AutoMergeByColumn(xlWorkSheet, resultMXB, 12);// 合并耐张段长度和代表档距列单元格（Excel第13列，数组第12列）
                AutoMergeByColumn(xlWorkSheet, resultMXB, 15);// 合并光缆盘长列单元格（Excel第16列，数组第15列）
                AutoMergeByColumn(xlWorkSheet, resultMXB, 16);// 合并光缆盘号列单元格（Excel第16列，数组第15列）
                AutoMergeByColumn(xlWorkSheet, resultMXB, 19);// 合并光缆对应路径长度列单元格（Excel第20列，数组第19列）

                progressForm.Text = $"请稍等，正在生成材料统计表……";
                //6 添加"OPGW光缆材料表"
                ExcelHelper.AddWorksheet(xlWorkSheets, 6, "OPGW光缆材料表");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["OPGW光缆材料表"];

                //表1 表头与内容
                string[,] arrCANS1 = new string[2, 9]
                {
                    {$"表1.{Global.Config.ProInf.ProjName}光缆分盘表", "", "", "", "", "", "", "", ""},
                    {"序号", "起点杆塔", "终点杆塔","耐张段长m", "光缆型号", "光缆盘长m", "盘号", "盘数", "备注"}
                };
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, arrCANS1.GetLength(0), arrCANS1.GetLength(1), arrCANS1);

                List<int> validRows = new List<int>();
                for (int i = 0; i < resultMXB.GetLength(0); i++)
                {
                    object col15 = resultMXB[i, 15];
                    if (!MathLibrary.IsNullOrEmpty(col15) && decimal.TryParse(col15.ToString(), out _))
                    { validRows.Add(i); }
                }
                if (validRows.Count == 0) return;// 无数据直接退出

                int excelRowCount = validRows.Count;
                object[,] excelData = new object[excelRowCount + 1, 8];// 0~6 共7列
                int lastDataRowIndex = resultMXB.GetLength(0) - 2; // 源数组倒数第二行

                for (int k = 0; k < validRows.Count; k++)
                {
                    int rowNum = validRows[k];// 当前在源数组中的行号
                    excelData[k, 0] = k + 1; // 序号
                    excelData[k, 1] = resultMXB[rowNum - 1, 0] ?? ""; // 起点杆塔
                    if (k != 0)
                    {
                        excelData[k - 1, 2] = resultMXB[rowNum - 1, 0] ?? ""; // 终止杆塔
                    }
                    if (k == validRows.Count - 1)
                    {
                        excelData[k, 2] = resultMXB[lastDataRowIndex, 0] ?? ""; // 最后一段光缆盘长的终止杆塔
                    }
                    excelData[k, 3] = resultMXB[rowNum, 19] ?? ""; // 路径长度
                    excelData[k, 4] = resultMXB[rowNum, 13];       // 型号
                    excelData[k, 5] = resultMXB[rowNum, 15];       // 第15列数字
                    excelData[k, 6] = resultMXB[rowNum, 16] ?? ""; // 盘号
                    excelData[k, 7] = resultMXB[rowNum, 14] ?? ""; // 盘数
                }
                excelData[excelRowCount, 0] = "合计"; // 序号
                excelData[excelRowCount, 3] = $"=SUM(D3:D{excelRowCount + 2})"; // 耐张段长度
                excelData[excelRowCount, 5] = $"=SUMPRODUCT(F3:F{excelRowCount + 2},H3:H{excelRowCount + 2})"; // 光缆盘长求和
                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 1, excelData.GetLength(0), excelData.GetLength(1), excelData);
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A2:I{excelRowCount + 3}", Excel.XlLineStyle.xlContinuous);

                //表2 表头
                string[,] arrCANS2 = new string[2, 6]
                {
                    {$"表2.{Global.Config.ProInf.ProjName}光缆材料统计表", "", "","", "",DateTime.Now.ToString("生成时间")},
                    {"材料", "型号", "数量","单位", "备注",DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")}
                };

                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 11, arrCANS2.GetLength(0), arrCANS2.GetLength(1), arrCANS2);

                object[] opgwType = ArrayHelper.GetDistinctColumnFrom2DArray(resultMXB, 13);// 光缆型号列不重复的值
                for (int i = 0; i < opgwType.Length; i++)
                {
                    if (i == 0)
                    { ExcelHelper.SetCellValue(xlWorkSheet, i + 3, 11, "光缆"); }

                    ExcelHelper.SetCellValue(xlWorkSheet, i + 3, 12, opgwType[i].ToString());
                    ExcelHelper.SetCellValue(xlWorkSheet, i + 3, 13, $"=SUMIF(光缆明细表!N:N, L{i + 3}, 光缆明细表!P:P)");
                    ExcelHelper.SetCellValue(xlWorkSheet, i + 3, 14, "m");
                }
                ExcelHelper.MergeCells(xlWorkSheet, 3, 11, opgwType.Length, 1);// 光缆型号列单元格合并

                object[] opgwStr = ArrayHelper.GetDistinctColumnFrom2DArray(resultMXB, 8);// 光缆金具串型号列不重复的值                
                for (int i = 0; i < opgwStr.Length; i++)
                {
                    if (i == 0)
                    { ExcelHelper.SetCellValue(xlWorkSheet, i + opgwType.Length + 3, 11, "光缆金具串"); }

                    ExcelHelper.SetCellValue(xlWorkSheet, i + opgwType.Length + 3, 12, opgwStr[i].ToString());
                    ExcelHelper.SetCellValue(xlWorkSheet, i + opgwType.Length + 3, 13, $"=SUMIF(光缆明细表!I:I, L{i + opgwType.Length + 3}, 光缆明细表!J:J)");
                    ExcelHelper.SetCellValue(xlWorkSheet, i + opgwType.Length + 3, 14, "套");
                }
                ExcelHelper.MergeCells(xlWorkSheet, opgwType.Length + 3, 11, opgwStr.Length, 1);// 光缆金具串型号列单元格合并

                string ss = "\"*\"";//将将“*”这三个字符赋值给ss
                arrCANS2 = new string[7, 5]
                {
                    // 关键：把公式里的 " 全部替换为 ""，其他完全不变
                    {"光缆防振锤", "", $"=SUMPRODUCT(IFERROR(LEFT(光缆明细表!L2:L{resultMXB.GetLength(0)+1},FIND({ss},光缆明细表!L2:L{resultMXB.GetLength(0)+1})-1)*MID(光缆明细表!L2:L{resultMXB.GetLength(0)+1},FIND({ss},光缆明细表!L2:L{resultMXB.GetLength(0)+1})+1,99),0))","只", "未按照型号分类"},
                    {"光缆接头盒", "", "=SUM(光缆明细表!R:R)","套", ""},
                    {"光缆余缆架", "", "=SUM(光缆明细表!R:R)","套", ""},
                    {"光缆引下夹具", "", "=SUM(光缆明细表!S:S)","只", ""},
                    {"绝缘子", "", "","片", "请根据使用情况填写"},
                    {"注：1.本表部分数量未显示，请在该单元格双击后点Enter键即可显示", "", "","", "" },
                    { "       2.通常仅构架档金具串使用绝缘子，本表未统计数量，请自己计算并填写", "", "","", "" }
                };

                ExcelHelper.SetRangeValue(xlWorkSheet, 3 + opgwStr.Length + opgwType.Length, 11, arrCANS2.GetLength(0), arrCANS2.GetLength(1), arrCANS2);
                ExcelHelper.SetBordersLine(xlWorkSheet, $"K2:O{2 + opgwType.Length + opgwStr.Length + 5}", Excel.XlLineStyle.xlContinuous);

                ExcelHelper.SetHorizontalAlignment(xlWorkSheet, $"K2:O{2 + opgwType.Length + opgwStr.Length + 5}", Excel.XlHAlign.xlHAlignCenter);// 设置水平居中
                ExcelHelper.SetColumnWidth(xlWorkSheet, "E:E", 15);// 设置列宽
                ExcelHelper.SetColumnWidth(xlWorkSheet, "K:K", 15);// 设置列宽
                ExcelHelper.SetColumnWidth(xlWorkSheet, "L:L", 20);// 设置列宽
                ExcelHelper.SetColumnWidth(xlWorkSheet, "O:O", 20);// 设置列宽

                Program.UpdateLoginCount("生成光缆明细表");//多少次生成光缆明细表
                progressForm.Close();
                MessageBox.Show("已生成“本工程OPGW光缆明细表”。\r\n1、请修改封面页。\r\n2、请认真检查各列数据是否符合要求！");

                xlApp.Visible = true;
                xlApp.DisplayAlerts = true; // 恢复Excel默认配置
            }
            catch (Exception ex)
            {
                MessageBox.Show($"操作失败：{ex.Message}\r\n详细信息：{ex.StackTrace}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                try
                {
                    // 释放顺序：子对象 → 表 → 集合 → 工作簿 → 应用
                    ExcelHelper.ReleaseObject(xlWorkSheet);
                    ExcelHelper.ReleaseObject(xlWorkSheets);   // 你漏掉的！必须加
                    ExcelHelper.ReleaseObject(xlWorkBook);
                    ExcelHelper.ReleaseObject(xlApp);
                }
                catch { }

                // 强制GC清理残留（不影响Excel打开）
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();

                // 全部置空
                xlWorkSheet = null;
                xlWorkSheets = null;
                xlWorkBook = null;
                xlApp = null;
            }
        }
        private string GetHammerCount(double ham, int coreCount)
        {
            var config = Global.Config.AVHammer;

            if (ham >= config.OWireSpan01 && ham < config.OWireSpan02)
                return $"1*{coreCount}";
            else if (ham >= config.OWireSpan02 && ham < config.OWireSpan03)
                return $"2*{coreCount}";
            else if (ham >= config.OWireSpan03 && ham < config.OWireSpan04)
                return $"3*{coreCount}";
            else if (ham >= config.OWireSpan04 && ham < config.OWireSpan05)
                return $"4*{coreCount}";
            else if (ham >= config.OWireSpan05)
                return $"5*{coreCount}";
            else
                return "";
        }
        private void opgwMXBExcelSet(Excel.Worksheet xlWorkSheet)
        {
            ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, ResultMXBHeader.Count, ResultMXBHeader.ToArray());// 写入表头行
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 1, "程序:\n标注颜色塔位为光缆开断塔");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 16, $"程序:\n光缆盘长 = 该区段线长*{OpgwMargin.Value} + 前后端两光缆开断塔全高 + 地线横担长度{OpgwGroundarm.Text}*2 + 20*2");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 18, "程序:\n每套设备包含1个接头盒和1个余缆架");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 19, $"程序:\n每隔{OpgwClamp.Value}m安装一个光缆引下夹具");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 20, "程序:\n仅用于与光缆盘长做直观对比");
            ExcelHelper.SetColumnWidth(xlWorkSheet, "B:B", 10);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "D:D", 20);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "H:H", 12);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "I:I", 20);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "N:N", 15);//设置列宽
            ExcelHelper.SetRowHeight(xlWorkSheet, "1:1", 45);//行高
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "A:T", Excel.XlHAlign.xlHAlignCenter);//居中对齐
            ExcelHelper.SetVerticalAlignment(xlWorkSheet, "A:T", Excel.XlVAlign.xlVAlignCenter);//居中对齐

            ExcelHelper.SetCellValue(xlWorkSheet, 1, ResultMXBHeader.Count + 1, DateTime.Now.ToString("生成时间"));
            ExcelHelper.SetCellValue(xlWorkSheet, 2, ResultMXBHeader.Count + 1, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

        }

        private void opgwMXBPageSet(Excel.Application xlApp, Excel.Worksheet xlWorkSheet, int lastrowMXB)
        {
            // 设置打印区域和页面方向
            xlWorkSheet.PageSetup.PrintArea = "$A$1:$S$" + (lastrowMXB * 2 + 1);//设置打印区域
            xlWorkSheet.PageSetup.PrintTitleRows = "$1:$1";//第一行重复打印标题行
            xlWorkSheet.PageSetup.Orientation = Excel.XlPageOrientation.xlLandscape;  // 横向
            xlWorkSheet.PageSetup.PaperSize = Excel.XlPaperSize.xlPaperA3;  // A3纸张
            xlWorkSheet.PageSetup.CenterHorizontally = true;  // 水平居中
            xlWorkSheet.PageSetup.Zoom = false;// 关键：关闭手动缩放，启用自动适应
            xlWorkSheet.PageSetup.LeftMargin = xlApp.InchesToPoints(0.25);//
            xlWorkSheet.PageSetup.RightMargin = xlApp.InchesToPoints(0.25);//
            xlWorkSheet.PageSetup.TopMargin = xlApp.InchesToPoints(0.5);//
            xlWorkSheet.PageSetup.BottomMargin = xlApp.InchesToPoints(0.5);//
            xlWorkSheet.PageSetup.HeaderMargin = xlApp.InchesToPoints(0.3);//
            xlWorkSheet.PageSetup.FooterMargin = xlApp.InchesToPoints(0.3);//

            xlWorkSheet.PageSetup.FitToPagesWide = 1;//按照所有列在一页来布置版面
            xlWorkSheet.PageSetup.FitToPagesTall = false;//布置版面对行无要求，这一句不能少

            // 设置分页预览视图 + 缩放比例
            xlWorkSheet.Application.ActiveWindow.View = Excel.XlWindowView.xlPageBreakPreview;
            xlWorkSheet.Application.ActiveWindow.Zoom = 75;

            xlWorkSheet.PageSetup.RightHeader = ProjName.Text + "  光缆明细表    第&P页(共&N页)"; //抬头上加上第几页，共几页，且加上了前面的Word页
            xlWorkSheet.PageSetup.LeftFooter = "";
            xlWorkSheet.PageSetup.CenterFooter = "";
            xlWorkSheet.PageSetup.RightFooter = "";
        }
        private static void GetSum(DataGridView DG_OPGWMXB,int startRowIndex, int endRowIndex, int DGCol, string DGColval, object[,] resultMXB, int arrCol )
        {
            // 耐张段求和：从 startRowIndex 开始，到下一个“是”为止，不超过 endRowIndex
            int currentRow = startRowIndex;
            while (currentRow < endRowIndex)
            {
                int i = currentRow;
                double sumSpan = 0;

                // 1. 累加当前起点行（是）
                sumSpan += MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[9].Value) ? 0 : Convert.ToInt32(DG_OPGWMXB.Rows[i].Cells[9].Value);
                i++;

                // 2. 继续往后加，直到遇到下一个“是”或超出结束行
                while (i < endRowIndex)
                {
                    bool isNextShi = DG_OPGWMXB.Rows[i].Cells[DGCol].Value?.ToString() == DGColval;
                    // 遇到下一个“是” → 本段结束
                    if (isNextShi)
                        break;
                    sumSpan += MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[9].Value) ? 0 : Convert.ToInt32(DG_OPGWMXB.Rows[i].Cells[9].Value);
                    i++;
                }
                // ✅ 核心正确点：求和结果 放回 【当前段起点行】
                resultMXB[(currentRow - startRowIndex) * 2 + 1, arrCol] = sumSpan;
                if (i >= endRowIndex)// 如果已经到最后了，退出
                    break;
                // 下一段的起点 = 刚才遇到的那个“是”所在行
                currentRow = i;                
            }
            resultMXB[(endRowIndex - startRowIndex) * 2 + 1, arrCol] = "/";
        }

        /// <summary>
        /// 求光缆盘长
        /// </summary>
        /// <param name="DG_OPGWMXB">DataGridView</param>
        /// <param name="startRowIndex">统计开始行</param>
        /// <param name="endRowIndex">统计结束行</param>
        /// <param name="DGCol">查看DataGridView的哪一列</param>
        /// <param name="DGColval">这一列如果数值是val</param>
        /// <param name="resultMXB">返回的二维数组名</param>
        /// <param name="arrCol">将统计的和值放在数组的哪一列</param>
        /// <param name="margin">盘长裕度</param>
        /// <param name="groundarm">地线支架长度</param>
        private static void GetSumAddLeading(DataGridView DG_OPGWMXB, int startRowIndex, int endRowIndex, int DGCol, string DGColval, object[,] resultMXB, int arrCol,double margin, double groundarm)
        {
            // 耐张段求和：从 startRowIndex 开始，到下一个“是”为止，不超过 endRowIndex
            int currentRow = startRowIndex;            
            while (currentRow < endRowIndex)
            {
                int i = currentRow;
                double sumSpan = 0;

                object col3Value = DG_OPGWMXB.Rows[currentRow].Cells[3].Value;
                bool isCol3ZeroOrEmpty = false;

                // 判断：空 或者 数值为0
                if (MathLibrary.IsNullOrEmpty(col3Value))
                {
                    isCol3ZeroOrEmpty = true;
                }
                else
                {
                    if (double.TryParse(col3Value.ToString(), out double val3) && val3 == 0)
                    {
                        isCol3ZeroOrEmpty = true;
                    }
                }
                // ===================== 新增：取出【第一个DGColval行】的第8列值 =====================
                double firstRowCol8 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[currentRow].Cells[8].Value)
                                    ? 0
                                    : Convert.ToDouble(DG_OPGWMXB.Rows[currentRow].Cells[8].Value);

                // 1. 累加当前起点行（是）
                sumSpan += MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[10].Value) ? 0 : Convert.ToInt32(DG_OPGWMXB.Rows[i].Cells[10].Value);
                i++;

                // 2. 继续往后加，直到遇到下一个“是”或超出结束行
                while (i < endRowIndex)
                {
                    bool isNextShi = DG_OPGWMXB.Rows[i].Cells[DGCol].Value?.ToString() == DGColval;
                    // 遇到下一个“是” → 本段结束
                    if (isNextShi)
                        break;
                    sumSpan += MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[10].Value) ? 0 : Convert.ToInt32(DG_OPGWMXB.Rows[i].Cells[10].Value);
                    i++;
                }
                double secondRowCol8 = 0;
                if (i < endRowIndex)
                {
                    secondRowCol8 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[8].Value)
                                    ? 0
                                    : Convert.ToDouble(DG_OPGWMXB.Rows[i].Cells[8].Value);
                }
                double total = sumSpan + firstRowCol8 + secondRowCol8;


                if (isCol3ZeroOrEmpty)
                {
                    // 第3列空/0 → 直接赋值0
                    resultMXB[(currentRow - startRowIndex) * 2 + 1, arrCol] = 0;
                }
                else
                {
                    // 原有逻辑不变
                    if (sumSpan != 0)
                    {
                        resultMXB[(currentRow - startRowIndex) * 2 + 1, arrCol] = (int)(total * margin + (20 + groundarm) * 2);
                    }
                    else
                    {
                        resultMXB[(currentRow - startRowIndex) * 2 + 1, arrCol] = "/";
                    }
                }
                if (i > endRowIndex)// 如果已经到最后了，退出
                    break;
                // 下一段的起点 = 刚才遇到的那个“是”所在行
                currentRow = i;
            }
            resultMXB[(endRowIndex-startRowIndex) * 2 + 1, arrCol] = "/";
        }

        /// <summary>
        /// 获取每段的和，并计算代表档距,将耐张段和和/代表档距赋值给每个耐张塔所对应的那一行，其他直线塔对应的行不需要
        /// </summary>
        /// <param name="DG_OPGWMXB"></param>
        /// <param name="startRowIndex"></param>
        /// <param name="endRowIndex"></param>
        /// <param name="DGCol"></param>
        /// <param name="DGColval"></param>
        /// <param name="resultMXB"></param>
        /// <param name="arrCol"></param>
        /// <returns></returns>
        private static void GetSumAndRepSpan(DataGridView DG_OPGWMXB, int startRowIndex, int endRowIndex, int DGCol, string DGColval, object[,] resultMXB, int arrCol)
        {
            // 耐张段求和：从 startRowIndex 开始，到下一个“是”为止，不超过 endRowIndex
            int currentRow = startRowIndex;

            // 用于存储最终输出的 2列 二维数组
            double[,] segmentTwoColumnArray;

            while (currentRow < endRowIndex)
            {
                int i = currentRow;
                double sumSpan = 0;

                // ===================== 1. 先遍历本段所有行，获取总行数 =====================
                List<double> col9List = new List<double>();   // 存储本段第9列所有值
                List<double> diffList = new List<double>();   // 存储差值
                if (i >= endRowIndex) break;
                // 加入起点行
                double col9 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[9].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[i].Cells[9].Value);
                col9List.Add(col9);
                sumSpan += col9;
                i++;

                // 继续往后加，直到遇到下一个“是”或超出结束行
                while (i < endRowIndex)
                {
                    bool isNextShi = DG_OPGWMXB.Rows[i].Cells[DGCol].Value?.ToString() == DGColval;
                    if (isNextShi)
                        break;

                    // 读取当前行第9列
                    col9 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[9].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[i].Cells[9].Value);
                    col9List.Add(col9);
                    sumSpan += col9;
                    i++;
                }

                // ===================== 2. 计算差值：第1列数据 =====================
                // 差值公式：(i+1行7+8列) - (i行7+8列)
                // 本段共有 N 行 → 生成 N 个差值（最后一行用自身计算，保证长度一致）
                int rowCount = col9List.Count;
                for (int n = 0; n < rowCount; n++)
                {
                    int dataRow = currentRow + n;          // 当前数据行
                    int nextRow = dataRow + 1;      // 下一行

                    // 安全判断：如果是最后一行，下一行不存在 → 差值=0
                    if (nextRow >= endRowIndex)
                    {
                        diffList.Add(0);
                        continue;
                    }

                    // 读取当前行 7+8 列和
                    double curr7 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[dataRow].Cells[7].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[dataRow].Cells[7].Value);
                    double curr8 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[dataRow].Cells[8].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[dataRow].Cells[8].Value);
                    double currSum = curr7 + curr8;

                    // 读取下一行 7+8 列和
                    double next7 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[nextRow].Cells[7].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[nextRow].Cells[7].Value);
                    double next8 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[nextRow].Cells[8].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[nextRow].Cells[8].Value);
                    double nextSum = next7 + next8;

                    // 计算差值
                    double diff = nextSum - currSum;
                    diffList.Add(diff);
                }

                // ===================== 3. 生成 2列 double 二维数组 =====================
                segmentTwoColumnArray = new double[rowCount, 2];
                for (int n = 0; n < rowCount; n++)
                {
                    segmentTwoColumnArray[n, 0] = col9List[n];   // 第0列：第9列原始值
                    segmentTwoColumnArray[n, 1] = diffList[n];   // 第1列：行差值
                }
                double Lr = GetRepSpan(segmentTwoColumnArray);
                resultMXB[(currentRow - startRowIndex) * 2 + 1, arrCol] = $"{sumSpan:F0}/{Lr:F0}";

                if (i > endRowIndex)
                    break;

                // 下一段的起点
                currentRow = i;
            }
            // ===================== 【新增】最后一行赋值为 / =====================
            resultMXB[(endRowIndex - startRowIndex) * 2 + 1, arrCol] = "/";
        }
        /// <summary>
        /// 按耐张段分段计算代表档距，返回与行范围等长的一维数组（每一行对应一个Lr）
        /// </summary>
        /// <param name="DG_OPGWMXB">DataGridView数据源</param>
        /// <param name="startRowIndex">起始行</param>
        /// <param name="endRowIndex">结束行</param>
        /// <param name="DGCol">分段判断列（耐张段标志列）</param>
        /// <param name="DGColval">分段标志值（如"2"）</param>
        /// <returns>一维数组：每一行对应的代表档距Lr</returns>
        private static double[] GetRepresentativeSpanArray(DataGridView DG_OPGWMXB, int startRowIndex, int endRowIndex, int DGCol, string DGColval)
        {
            // 结果数组长度 = 总行数
            int totalRows = endRowIndex - startRowIndex + 1;
            double[] lrArray = new double[totalRows];

            int currentRow = startRowIndex;

            while (currentRow <= endRowIndex)
            {
                int i = currentRow;
                List<double> col9List = new List<double>();   // 档距（第9列）
                List<double> diffList = new List<double>();   // 高差差值

                // === 读取本段起点行（第9列）===
                double col9 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[9].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[i].Cells[9].Value);
                col9List.Add(col9);
                i++;

                // === 向后读取直到下一个分段点或结束 ===
                while (i <= endRowIndex)
                {
                    bool isNextSegment = DG_OPGWMXB.Rows[i].Cells[DGCol].Value?.ToString() == DGColval;
                    if (isNextSegment) break;

                    col9 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[i].Cells[9].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[i].Cells[9].Value);
                    col9List.Add(col9);
                    i++;
                }

                // === 本段行数 ===
                int segmentRowCount = col9List.Count;

                // === 计算高差差值（和你原代码完全一致）===
                for (int n = 0; n < segmentRowCount; n++)
                {
                    int dataRow = currentRow + n;
                    int nextRow = currentRow + n + 1;

                    if (nextRow > endRowIndex)
                    {
                        diffList.Add(0);
                        continue;
                    }

                    // 当前行 7+8 列和
                    double curr7 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[dataRow].Cells[7].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[dataRow].Cells[7].Value);
                    double curr8 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[dataRow].Cells[8].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[dataRow].Cells[8].Value);
                    double currSum = curr7 + curr8;

                    // 下一行 7+8 列和
                    double next7 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[nextRow].Cells[7].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[nextRow].Cells[7].Value);
                    double next8 = MathLibrary.IsNullOrEmpty(DG_OPGWMXB.Rows[nextRow].Cells[8].Value) ? 0 : Convert.ToDouble(DG_OPGWMXB.Rows[nextRow].Cells[8].Value);
                    double nextSum = next7 + next8;

                    diffList.Add(nextSum - currSum);
                }

                // === 构建二维数组，计算代表档距 Lr ===
                double[,] segmentArray = new double[segmentRowCount, 2];
                for (int n = 0; n < segmentRowCount; n++)
                {
                    segmentArray[n, 0] = col9List[n];
                    segmentArray[n, 1] = diffList[n];
                }
                double Lr = GetRepSpan(segmentArray);

                // === 关键：把本段所有行 赋值同一个 Lr ===
                for (int n = 0; n < segmentRowCount; n++)
                {
                    int arrayIndex = (currentRow - startRowIndex) + n;
                    if (arrayIndex >= 0 && arrayIndex < totalRows)
                    {
                        lrArray[arrayIndex] = Lr;
                    }
                }

                // 进入下一段
                if (i > endRowIndex) break;
                currentRow = i;
            }

            return lrArray;
        }

        /// <summary>
        /// 根据第一列是档距、第二列是高差的二维数组，求这个耐张段的代表档距
        /// </summary>
        /// <param name="arrS"></param>
        /// <returns></returns>
        private static double GetRepSpan(double[,] arrS)
        {
            int rowCount = arrS.GetLength(0);
            double[] li = new double[rowCount];//耐张段内各档的档距
            double[] hi = new double[rowCount];//耐张段内各档的高差
            double[] Cosg = new double[rowCount];//耐张段内各档的cos值

            for (int i = 0; i < rowCount; i++)
            {
                li[i] = arrS[i, 0];//档距
                hi[i] = arrS[i, 1];//高差
                if (li[i] == 0)
                    Cosg[i] = 1;
                else
                    Cosg[i] = Math.Cos(Math.Atan(hi[i] / li[i]));
            }
            double dd0 = 0;
            double dd1 = 0;
            double dd2 = 0;
            for (int i = 0; i < rowCount; i++)
            {
                dd0 += li[i] * li[i] * li[i] * Cosg[i];//电力工程设计手册新版P306,根号下分子的内容
                dd1 += li[i] / Cosg[i];//电力工程设计手册新版P306,根号下分母的内容
                dd2 += li[i] / Cosg[i] / Cosg[i];//电力工程设计手册新版P307,cosβ分母的内容
            }
            if (dd1 == 0) return 0;
            double lr = (dd2 / dd1) * Math.Sqrt(dd0 / dd1);//求得代表档距
            return lr;
        }
        public static void ExcelCoverSet(Excel.Worksheet coverSheet, string projectNum, string projectName)
        {
            ExcelHelper.SetColumnWidth(coverSheet, "A:A", 40);//设置列宽
            ExcelHelper.SetColumnWidth(coverSheet, "L:L", 20);//设置列宽
            ExcelHelper.SetColumnWidth(coverSheet, "B:K", 12);//设置列宽

            ExcelHelper.SetRowHeight(coverSheet, "1:15", 50);//行高
            ExcelHelper.SetRowHeight(coverSheet, "16:18", 30);//行高

            ExcelHelper.SetRangeFontSize(coverSheet, 1, 1, 18, 13, 20);//第1行第1列单元格之后的18行13列，设置字体大小20
            ExcelHelper.SetRangeFontSize(coverSheet, 3, 2, 6, 5, 24);//第3行第2列单元格之后的6行5列，设置字体大小24

            ExcelHelper.MergeCells(coverSheet, 3, 2, 1, 9);//合并单元格，从第3行第2列，包含该行该列，向下1行，向右9列。
            ExcelHelper.MergeCells(coverSheet, 4, 3, 1, 7);//合并单元格，从第4行第3列，包含该行该列，向下1行，向右7列。
            ExcelHelper.MergeCells(coverSheet, 5, 3, 1, 7);//合并单元格，从第5行第3列，包含该行该列，向下1行，向右7列。
            ExcelHelper.MergeCells(coverSheet, 7, 3, 1, 7);//合并单元格，从第7行第3列，包含该行该列，向下1行，向右7列。
            ExcelHelper.MergeCells(coverSheet, 14, 3, 1, 7);//合并单元格，从第14行第3列，包含该行该列，向下1行，向右7列。
            ExcelHelper.MergeCells(coverSheet, 15, 3, 1, 7);//合并单元格，从第15行第3列，包含该行该列，向下1行，向右7列。

            ExcelHelper.SetBordersLine(coverSheet, "A1", Excel.XlLineStyle.xlContinuous);// 设置边框
            ExcelHelper.SetCellValue(coverSheet, 1, 1, projectNum);//设置单元格值卷册编号
            ExcelHelper.SetCellValue(coverSheet, 3, 2, projectName);//设置单元格值，工程名称
            ExcelHelper.SetHorizontalAlignment(coverSheet, "A1:L18", Excel.XlHAlign.xlHAlignCenter);//水平居中

            ExcelHelper.SetRangeBorderWeight(coverSheet, "F9:G9", Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);//单元格的下方画线
            ExcelHelper.SetRangeBorderWeight(coverSheet, "F10:G10", Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);//单元格的下方画线
            ExcelHelper.SetRangeBorderWeight(coverSheet, "F11:G11", Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);//单元格的下方画线
            ExcelHelper.SetRangeBorderWeight(coverSheet, "F12:G12", Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);//单元格的下方画线

            // 8. 设置A1:L18四周边框粗细 - 封装释放Range
            ExcelHelper.SetRangeBorderWeight(coverSheet, "A1:L18", Excel.XlBordersIndex.xlEdgeLeft, Excel.XlBorderWeight.xlMedium);
            ExcelHelper.SetRangeBorderWeight(coverSheet, "A1:L18", Excel.XlBordersIndex.xlEdgeTop, Excel.XlBorderWeight.xlMedium);
            ExcelHelper.SetRangeBorderWeight(coverSheet, "A1:L18", Excel.XlBordersIndex.xlEdgeRight, Excel.XlBorderWeight.xlMedium);
            ExcelHelper.SetRangeBorderWeight(coverSheet, "A1:L18", Excel.XlBordersIndex.xlEdgeBottom, Excel.XlBorderWeight.xlMedium);

            ExcelHelper.SetRangeValue(coverSheet, 4, 3, 4, 1, new string[4, 1] { { "施工图设计" }, { "第X卷 第1册 含封面共X页" }, { "" }, { "OPGW光缆明细表" } });
            ExcelHelper.SetRangeValue(coverSheet, 9, 5, 4, 1, new string[4, 1] { { "批    准：" }, { "审    核：" }, { "校    核：" }, { "设    计：" } });
            ExcelHelper.SetCellValue(coverSheet, 12, 6, Global.Username);
            ExcelHelper.SetRangeValue(coverSheet, 14, 3, 2, 1, new string[2, 1] { { "中国能源建设集团安徽省电力设计院有限公司" }, { DateTime.Now.ToString("yyyy-MM-dd") } });

            
        }

        private static void ExcelCoverPageSet(Excel.Worksheet coverSheet)
        {
            // 声明所有要用到的COM对象，必须手动释放
            Excel.PageSetup pageSetup = null;
            Excel.Application app = null;
            Excel.Window activeWindow = null;

            try
            {
                // 1. 一次性取出 PageSetup，不再重复调用
                pageSetup = coverSheet.PageSetup;

                pageSetup.PrintArea = "$A$1:$L$18";
                pageSetup.Orientation = Excel.XlPageOrientation.xlLandscape;
                pageSetup.PaperSize = Excel.XlPaperSize.xlPaperA3;
                pageSetup.CenterHorizontally = true;
                pageSetup.Zoom = false;
                pageSetup.FitToPagesWide = 1;
                pageSetup.FitToPagesTall = 1;

                // 2. 一次性取出 Application 和 ActiveWindow
                app = coverSheet.Application;
                activeWindow = app.ActiveWindow;

                activeWindow.View = Excel.XlWindowView.xlPageBreakPreview;
                activeWindow.Zoom = 100;
            }
            finally
            {
                // 【关键】所有COM对象必须释放
                if (pageSetup != null)
                {
                    Marshal.ReleaseComObject(pageSetup);
                    pageSetup = null;
                }
                if (activeWindow != null)
                {
                    Marshal.ReleaseComObject(activeWindow);
                    activeWindow = null;
                }
                if (app != null)
                {
                    Marshal.ReleaseComObject(app);
                    app = null;
                }
            }
        }

        /// <summary>
        /// 根据第数组col列的值，合并excel表col+1列的单元格，这个数组必须从excel的第2行第一列开始复制
        /// </summary>
        /// <param name="xlWorkSheet">excel</param>
        /// <param name="resultMXB">与excel对应的数组。</param>
        /// <param name="col">数组的列号</param>
        public void AutoMergeByColumn(dynamic xlWorkSheet, object[,] resultMXB, int col)
        {
            int lastrowMXB = resultMXB.GetLength(0);
            int start = 0; // 记录【开始合并的数组行号】
            bool first = true;
            // 1. 循环遍历数组每一行
            for (int i = 0; i < lastrowMXB-1; i++)
            {
                object cellValue = resultMXB[i, col];

                // ✅ 规则：空 或者 等于 / → 不参与合并
                if (MathLibrary.IsNullOrEmpty(cellValue) || cellValue.ToString() == "/")
                {
                    continue;
                }

                // 有有效值 → 开始合并逻辑
                if (first)
                {
                    start = i;
                    first = false;
                }
                else
                {
                    ExcelHelper.MergeCells(xlWorkSheet, start + 2, col + 1, i - start, 1);
                    start = i;
                }
            }

            //// 2. 最后一段合并（必须有）
            int lastRow = lastrowMXB - 1; // 最后一行下标
            if (start < lastRow && !MathLibrary.IsNullOrEmpty(resultMXB[start, col]) && resultMXB[start, col].ToString() != "/")
            {
                ExcelHelper.MergeCells(xlWorkSheet, start + 2, col + 1, lastRow - start, 1);
            }
        }
        /// <summary>
        /// 
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void button1_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckOPGWMXB();
            if (isDataValid) return;
            //1判断起始塔号和终止塔号谁先谁后，如果终止塔号在起始塔号前面，就要提示并退出
            string startTowerText = StartTower.Text.Trim();
            string endTowerText = EndTower.Text.Trim();
            int StarttowerNum = -1;
            int EndtowerNum = -1;
            foreach (DataGridViewRow row in DG_OPGWMXB.Rows)
            {
                // 跳过新行，避免无效行匹配
                if (row.IsNewRow) continue;
                // 空值安全处理：获取塔号单元格值，统一去除首尾空格
                string cellTowerValue = row.Cells[0].Value?.ToString().Trim() ?? string.Empty;
                if (StarttowerNum == -1 && cellTowerValue == startTowerText)// 匹配起始塔号，仅首次匹配时记录行号（避免重复塔号覆盖）
                    StarttowerNum = row.Index;

                if (EndtowerNum == -1 && cellTowerValue == endTowerText)// 匹配终止塔号，仅首次匹配时记录行号（避免重复塔号覆盖）
                    EndtowerNum = row.Index;

                if (StarttowerNum != -1 && EndtowerNum != -1)// 提前退出：两个塔号都已找到，无需继续遍历剩余行
                    break;
            }

            // 增强校验：先判断塔号是否存在，再判断顺序
            if (StarttowerNum == -1)
            {
                MessageBox.Show($"未找到起算塔号【{startTowerText}】，请检查输入的塔号是否正确。");
                return;
            }
            if (EndtowerNum == -1)
            {
                MessageBox.Show($"未找到终算塔号【{endTowerText}】，请检查输入的塔号是否正确。");
                return;
            }
            if (StarttowerNum >= EndtowerNum)
            {
                MessageBox.Show($"终算塔号必须在起算塔号后面，请重新选择起算塔号或终算塔号。");
                return;
            }

            // 禁用按钮，防止重复点击
            button1.Enabled = false;
            ProgressBarForm progressForm = new ProgressBarForm();
            progressForm.Show();
            progressForm.Text = "正在生成，请稍候...";
            int totalCount = EndtowerNum - StarttowerNum;

            // 启动后台线程执行计算
            BackgroundWorker worker = new BackgroundWorker();
            worker.WorkerReportsProgress = true;
            worker.WorkerSupportsCancellation = false;

            // 后台任务
            worker.DoWork += (s, args) =>
            {
                Excel.Application xlApp = null;
                Excel.Workbook xlWorkBook = null;
                Excel.Worksheet xlWorkSheet = null;
                Excel.Sheets xlWorkSheets = null; // 必须加
                try
                {
                    // 导线数据缓存（只查一次库）
                    Dictionary<string, Conductor> wireCache = new Dictionary<string, Conductor>();
                    DataTable allWireDt = Global.dbSystem.GetDataTable("SELECT * FROM wire", null);
                    foreach (DataRow dr in allWireDt.Rows)
                    {
                        DataTable singleRowTable = dr.Table.Clone();
                        singleRowTable.ImportRow(dr);
                        Conductor tempWire = singleRowTable.ToSingleModel<Conductor>();
                        if (!wireCache.ContainsKey(tempWire.name))
                            wireCache.Add(tempWire.name, tempWire);
                    } 

                    // 4. 架线表
                    //✅ 优化：全局缓存所有金具串（一次计算，全表复用）//这个不能调用DataGridViewHelper.GetBWingInsulatorCache，因为那是专用于开荷载工程表
                    Dictionary<string, Insulator> insulatorString = new Dictionary<string, Insulator>();                    
                    for (int i = 0; i < DG_OPGWMXB.Rows.Count; i++)// 第一步：遍历全表，收集所有地线金具串的不重复型串（前侧 + 后侧，地位完全一样）
                    {
                        var row = DG_OPGWMXB.Rows[i];
                        if (row.IsNewRow) continue;

                        string type2 = GetSafeStr(row.Cells[17]);//OWireStr02_Type
                        string mat2 = GetSafeStr(row.Cells[19]);//OWireStr02_insMaterial
                        string model2 = GetSafeStr(row.Cells[20]);//OWireStr02_insType
                        int num2 = GetSafeInt(row.Cells[21]); // OWireStr02_insNum数字，空=0

                        string type1 = GetSafeStr(row.Cells[22]);//OWireStr01_Type
                        string mat1 = GetSafeStr(row.Cells[24]);//OWireStr01_insMaterial
                        string model1 = GetSafeStr(row.Cells[25]);//OWireStr01_insType
                        int num1 = GetSafeInt(row.Cells[26]); // OWireStr01_insNum数字，空=0

                        // 生成唯一KEY（4个参数一组，标准格式）
                        string key2 = $"{type2}_{mat2}_{model2}_{num2}";
                        string key1 = $"{type1}_{mat1}_{model1}_{num1}";

                        // 加入缓存（自动去重）
                        AddToInsulatorCache(insulatorString, key2);
                        AddToInsulatorCache(insulatorString, key1);
                    }

                    // 第二步：一次性计算所有缓存的串（只算1次，全表复用）
                    foreach (var kvp in insulatorString)
                    {
                        string key = kvp.Key;
                        var parts = key.Split('_');

                        if (parts.Length >= 4)
                        {
                            string type = parts[0];
                            string mat = parts[1];
                            string model = parts[2];
                            string numStr = parts[3];
                            int.TryParse(numStr, out int num);
                            // 这里的 mat 和 model 永远不可能为空，一定是 "Empty" 或有效值
                            kvp.Value.CalInsPara(type, mat, model, num);
                        }
                    }

                    double[] resultLrArray = GetRepresentativeSpanArray(DG_OPGWMXB, StarttowerNum, EndtowerNum, 1, "2");
                    double BRlen = Global.CalPara.BRlen;
                    double Rtemp = Global.CalPara.Rtemp;
                    string Grh = Global.CalPara.Grh;
                    double starttem = Global.CalPara.Jxt01;
                    double endtem = Global.CalPara.Jxt02;
                    double stemptem = Global.CalPara.Jxdt0;
                    double[] tempArray = CreateTemperatureArray(starttem, endtem, stemptem);
                    int tempLen = tempArray.Length;

                    int rowCount = EndtowerNum - StarttowerNum;
                    int colCount = 9 + tempLen + 1;
                    object[,] excelData = new object[rowCount, colCount];
                    int dataRowIndex = 0;

                    Insulator strdata = new Insulator();
                    Insulator strdata02 = new Insulator();
                    WeatherCondition weatherS01 = new WeatherCondition();
                    ResultOfCalTension Tcalculate_1 = new ResultOfCalTension();
                    ResultOfCalTension TgldCalculate_1 = new ResultOfCalTension();

                    // 反射属性只获取一次
                    var properties = typeof(OPGWmxb).GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance)
                                                    .OrderBy(p => p.MetadataToken).ToList();

                    for (int i = StarttowerNum; i < EndtowerNum; i++)
                    {
                        int currentIndex = i - StarttowerNum;
                        int progress = totalCount > 0 ? (currentIndex * 100) / totalCount : 100;

                        // 通知UI更新进度条
                        worker.ReportProgress(progress, $"正在计算：第{currentIndex + 1}档/共{totalCount} 档");

                        object[,] TWArray = new object[2, DG_OPGWHeader.Count];
                        for (int j = 0; j < DG_OPGWHeader.Count; j++)
                        {
                            TWArray[0, j] = DG_OPGWMXB.Rows[i].Cells[j].Value?.ToString();
                            TWArray[1, j] = DG_OPGWMXB.Rows[i + 1].Cells[j].Value?.ToString();
                        }

                        OPGWmxb TW = new OPGWmxb();
                        OPGWmxb TW02 = new OPGWmxb();
                        var towers = new[] { TW, TW02 };

                        for (int row = 0; row < 2; row++)
                        {
                            var tower = towers[row];
                            for (int col = 0; col < properties.Count && col < DG_OPGWHeader.Count; col++)
                            {
                                var prop = properties[col];
                                var value = TWArray[row, col];
                                object convertedValue;

                                if (value == null || (value is string str && string.IsNullOrWhiteSpace(str)))
                                {
                                    convertedValue = prop.PropertyType == typeof(int) || prop.PropertyType == typeof(double)
                                        ? 0
                                        : prop.PropertyType == typeof(string) ? "Empty" : Activator.CreateInstance(prop.PropertyType);
                                }
                                else
                                {
                                    try { convertedValue = Convert.ChangeType(value, prop.PropertyType); }
                                    catch
                                    {
                                        convertedValue = prop.PropertyType == typeof(int) || prop.PropertyType == typeof(double)
                                            ? 0
                                            : prop.PropertyType == typeof(string) ? "Empty" : Activator.CreateInstance(prop.PropertyType);
                                    }
                                }
                                prop.SetValue(tower, convertedValue);
                            }
                        }

                        TW.RulingSpan = resultLrArray[i - StarttowerNum];
                        int GroundType = TW.TowerType;
                        if (TW.OWireStr02_Type != "Empty") GroundType = 2;
                        int GroundType02 = TW02.TowerType;
                        if (TW02.OWireStr02_Type != "Empty") GroundType02 = 2;

                        if (TW.OWireName != "" && TW.OWireName != "Empty")
                        {
                            if (!wireCache.TryGetValue(TW.OWireName, out Conductor wirename))
                                continue;

                            weatherS01 = WeatherCondition.GetWeatherCondition(TW.WeatherName, wirename.coolvalue, Grh, TW.Hjz);
                            double HeightDifference = (TW02.TotalHeight + TW02.TowerElevation) - (TW.TotalHeight + TW.TowerElevation);
                            string spanType = "";
                            object[] shiGongandJunGong = new object[tempLen];
                            double Tmax = 0;
                            if (GroundType == 1 || GroundType02 == 1)//非孤立档，四种控制工况找到最大使用张力
                            {
                                for (int j = 0; j < 4; j++)
                                {
                                    CalCondition calCondition = weatherS01.calweather[j];
                                    ResultOfCalTension Tc = CalFunction.Tcalculate(wirename, weatherS01, TW.OWirefsafety, TW.EverydayTension, TW.RulingSpan, calCondition);
                                    if (Tc.T0 > Tmax)
                                    {
                                        Tmax = Tc.T0;
                                    }
                                }
                            }
   
                            for (int j = 0; j < tempLen; j++)
                            {
                                double BcoolTemp = tempArray[j] - wirename.coolvalue;
                                CalCondition calCondition = new CalCondition("温度(" + tempArray[j] + ")", BcoolTemp, 0, 0);

                                if (GroundType == 1 || GroundType02 == 1)
                                {
                                    Tcalculate_1 = CalFunction.Tcalculate(wirename, weatherS01, TW.OWirefsafety, TW.EverydayTension, TW.RulingSpan, calCondition);
                                    double arc = Math.Round(TW.Span * TW.Span * wirename.weight * Global.CalPara.TxG / (8 * Tcalculate_1.T0 * TW.Span / Math.Sqrt(TW.Span * TW.Span + HeightDifference * HeightDifference)), 2);
                                    shiGongandJunGong[j] = arc;
                                }
                                else
                                {
                                    spanType = "孤立档";                               
                                    Func<string, string> safe = (input) =>
                                    {
                                        return string.IsNullOrWhiteSpace(input) ? "Empty" : input.Trim();
                                    };

                                    // 拼接 100% 匹配缓存的 KEY
                                    string keyA = $"{safe(TW.OWireStr02_Type)}_{safe(TW.OWireStr02_insMaterial)}_{safe(TW.OWireStr02_insType)}_{TW.OWireStr02_insNum}";
                                    string keyB = $"{safe(TW02.OWireStr01_Type)}_{safe(TW02.OWireStr01_insMaterial)}_{safe(TW02.OWireStr01_insType)}_{TW02.OWireStr01_insNum}";

                                    strdata = insulatorString[keyA];
                                    strdata02 = insulatorString[keyB];

                                    TgldCalculate_1 = CalFunction.TgldCalculate(TW.Span, HeightDifference, weatherS01, wirename, 1, TW.OWirefsafety, TW.EverydayTension, strdata, strdata02, calCondition, 0, Rtemp);
                                    double jun = Math.Round(TgldCalculate_1.fmax, 2);

                                    TgldCalculate_1 = CalFunction.TgldCalculate(TW.Span, HeightDifference, weatherS01, wirename, 1, TW.OWirefsafety, TW.EverydayTension, strdata, strdata02, calCondition, BRlen, Rtemp);
                                    double shi = Math.Round(TgldCalculate_1.fmax, 2);
                                    shiGongandJunGong = TowerLoad.CalculateIsolatedSpan(
                                       TW.Span,
                                       HeightDifference,
                                       wirename,
                                       strdata,
                                       strdata02,
                                       weatherS01,
                                       BRlen,
                                       Rtemp,
                                       tempArray,
                                       tempLen,
                                       1,
                                       TW.EverydayTension,
                                       TW.OWirefsafety,                                       
                                       TW.Hjz,
                                       out Tmax   // 新增这一个 
                                   );
                                    shiGongandJunGong[j] = $"{shi}/{jun}";
                                    
                                }
                            }

                            excelData[dataRowIndex, 0] = $"{TW.TowerDesignNumber}-{TW02.TowerDesignNumber}";
                            excelData[dataRowIndex, 1] = TW.Span;
                            excelData[dataRowIndex, 2] = spanType;                            
                            excelData[dataRowIndex, 3] = TW.WeatherName;
                            excelData[dataRowIndex, 4] = TW.OWireName;
                            excelData[dataRowIndex, 5] = TW.OWirefsafety;
                            excelData[dataRowIndex, 6] = TW.EverydayTension;
                            excelData[dataRowIndex, 7] = Math.Round(Tmax); // 四舍五入取整最大水平张力
                            excelData[dataRowIndex, 8] = GroundType == 1 || GroundType02 == 1 ? "施竣工" : "施工/竣工";

                            for (int j = 0; j < tempLen; j++)
                            {
                                excelData[dataRowIndex, 9 + j] = shiGongandJunGong[j];
                            }

                            excelData[dataRowIndex, 9 + tempLen] = wirename.coolvalue;
                            dataRowIndex++;
                        }
                    }
                    xlApp = new Excel.Application();
                    xlApp.Visible = false;
                    xlApp.DisplayAlerts = false;
                    xlApp.ScreenUpdating = false;

                    xlWorkBook = xlApp.Workbooks.Add(Type.Missing);
                    xlWorkSheets = xlWorkBook.Sheets;

                    // 0. 清理多余工作表
                    while (xlWorkSheets.Count > 1)
                    {
                        Excel.Worksheet lastSheet = (Excel.Worksheet)xlWorkSheets[xlWorkSheets.Count];
                        lastSheet.Delete();
                        ExcelHelper.ReleaseObject(lastSheet);
                    }
                    // 1. OPGW用MXB参数表
                    xlWorkSheet = (Excel.Worksheet)xlWorkSheets[1];
                    xlWorkSheet.Name = "OPGW用MXB";
                    ExcelHelper.SetRangeValue(
                        xlWorkSheet, 1, 1,
                        EndtowerNum - StarttowerNum + 2,
                        col_DG_OPGWMXBHeader,
                        DataGridViewHelper.PutOutArrInRow(DG_OPGWMXB, col_DG_OPGWMXBHeader, StarttowerNum, EndtowerNum)
                    );

                    // 2. OPGW参数表
                    ExcelHelper.AddWorksheet(xlWorkSheets, 2, "OPGW光缆参数表");
                    xlWorkSheet = (Excel.Worksheet)xlWorkSheets["OPGW光缆参数表"];
                    object[] ARRwire = DataGridViewHelper.GetDistinctColumn(11, DG_OPGWMXB);
                    for (int i = 0; i < ARRwire.Length; i++)
                    {
                        string cellValue = Convert.ToString(ARRwire[i]);
                        ExcelHelper.SetCellValue(xlWorkSheet, i + 2, 1, cellValue);
                        if (wireCache.TryGetValue(cellValue, out Conductor wirename))
                        {
                            object[,] Arrwire = new object[1, 10] {
                            { wirename.area, wirename.diameter, wirename.RTS, wirename.weight, wirename.elas,
                              wirename.alpha, wirename.coolvalue, wirename.linef, wirename.dancingCoff, "OPGW" }
                            };
                            ExcelHelper.SetRangeValue(xlWorkSheet, i + 2, 2, 1, 10, Arrwire);
                        }
                    }
                    string[,] Arrmxb03 = new string[1, 11] {
                    { "导线型号", "截面积(mm2)", "直径(mm)", "拉断力(N)", "单位重量(kg/m)", "弹性模量(ＭＰa)",
                      "温度膨胀系数(１/℃)", "降温值(℃)", "新线系数", "防舞增重系数", "电线类别" }
                    };
                    ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, 11, Arrmxb03);

                    //3. OPGW用MXB参数表
                    ExcelHelper.AddWorksheet(xlWorkSheets, 3, "OPGW光缆架线表");
                    xlWorkSheet = (Excel.Worksheet)xlWorkSheets["OPGW光缆架线表"];
                    ExcelHelper.SetRangeValue(xlWorkSheet, 3, 1, rowCount, colCount, excelData);// 一次性写入架线表数据                    
                    string version = NewVersion.Checked ? "DLT 5582-2020《架空输电线路电气设计规范》" : "GB 50545-2010《110kV~750kV架空输电线路设计规范》等";
                    SagExcelType(xlWorkSheet, rowCount + 1, BRlen, version, tempArray);//处理架线表格式

                    xlApp.ScreenUpdating = true;
                    xlApp.DisplayAlerts = true;
                    args.Result = xlApp;
                }
                catch (Exception ex)
                {
                    args.Result = ex;
                }
                finally
                {
                    //只释放中间对象，不释放 xlApp 和 xlWorkBook
                    ExcelHelper.ReleaseObject(xlWorkSheet);
                    ExcelHelper.ReleaseObject(xlWorkSheets);
                }
            };

            // 进度更新事件（UI线程）
            worker.ProgressChanged += (s, progressArgs) =>
            {
                progressForm.Text = progressArgs.UserState.ToString();
                progressForm.UpdateProgress(progressArgs.ProgressPercentage);
            };

            worker.RunWorkerCompleted += (s, completedArgs) =>
            {
                progressForm.Close();
                button1.Enabled = true;
                Excel.Application xlApp = null;
                Excel.Workbook xlBook = null;
                try
                {
                    if (completedArgs.Result is Exception ex)
                    {
                        MessageBox.Show($"操作失败：{ex.Message}\r\n{ex.StackTrace}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                    // 拿到子线程传过来的Excel实例
                    xlApp = completedArgs.Result as Excel.Application;
                    if (xlApp == null) return;

                    // 你的原有弹窗
                    MessageBox.Show("已生成架线表！\r\n2、请认真检查各列数据是否符合要求！");

                    // 弹窗结束后，显示Excel 【完全保留你原有要求】
                    xlApp.Visible = true;
                    xlBook = xlApp.ActiveWorkbook;

                    Program.UpdateLoginCount("生成光缆架线表");
                }
                catch { }
                finally
                {
                    // ========== 终极修复：UI线程统一彻底释放 ==========
                    // 等用户手动关闭Excel后，自动回收，杜绝空白Excel
                    // 绑定Excel关闭事件，全自动清理
                    if (xlBook != null)
                    {
                        // 正确的 BeforeClose 事件签名（必须带 ref bool Cancel 参数）
                        xlBook.BeforeClose += (ref bool cancel) =>
                        {
                            try
                            {
                                // 捕获当前引用，避免后续变量被置空导致访问异常
                                Excel.Workbook localBook = xlBook;
                                Excel.Application localApp = xlApp;

                                // 立即置空外部引用，防止循环引用
                                xlBook = null;
                                xlApp = null;

                                // 释放 Workbook 对象（注意：不要在这里再调用 localBook.Close()，用户已经在关闭了）
                                ExcelHelper.ReleaseObject(localBook);

                                // 关闭并释放 Excel 应用程序实例
                                if (localApp != null)
                                {
                                    localApp.Quit();
                                    ExcelHelper.ReleaseObject(localApp);
                                }

                                // 强制GC回收，彻底清除COM对象残留
                                GC.Collect();
                                GC.WaitForPendingFinalizers();
                                GC.Collect();
                                GC.WaitForPendingFinalizers();
                            }
                            catch
                            {
                                // 忽略异常，避免用户关闭Excel时弹出错误提示
                            }
                        };
                    }
                }
            };
            worker.RunWorkerAsync();
        }
        private string GetSafeStr(DataGridViewCell cell)
        {
            if (cell == null || cell.Value == null)
                return "Empty";

            string val = cell.Value.ToString().Trim();
            return string.IsNullOrEmpty(val) ? "Empty" : val;
        }

        // 安全获取int（空/无效 → 返回0）
        private int GetSafeInt(DataGridViewCell cell)
        {
            if (cell == null || cell.Value == null)
                return 0;

            if (int.TryParse(cell.Value.ToString().Trim(), out int result))
                return result;

            return 0;
        }

        // 向缓存添加（自动去重）
        private void AddToInsulatorCache(Dictionary<string, Insulator> cache, string key)
        {
            // 无效KEY不加入
            if (string.IsNullOrWhiteSpace(key))
                return;

            if (!cache.ContainsKey(key))
            {
                cache[key] = new Insulator();
            }
        }

        private static void SagExcelType(Excel.Worksheet xlWorkSheet, int lastrowMXB, double BRlen, string NewVersion, double[] tempArray)
        {
            string[] arrCANS1 = new string[10] { "档", "档距L(m)", "档类型", "气象条件", "光缆型号", "设计安全系数", "平均运行张力%", "允许最大张力/相（N）", "情况", "不同气温(单位：℃)下的观测弧垂f(单位：m)" };
            ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, arrCANS1.Length, arrCANS1);
            ExcelHelper.SetRangeValue(xlWorkSheet, 2, 10, 1, tempArray.Length, tempArray);
            ExcelHelper.SetRangeBordersLine(xlWorkSheet, 1, 1, 1 + lastrowMXB, 10 + tempArray.Length, Excel.XlLineStyle.xlContinuous);


            ExcelHelper.SetColumnWidth(xlWorkSheet, "A:A", 15);// 设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "D:E", 25);// 设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "I:X", 10);// 设置列宽
            ExcelHelper.MergeCells(xlWorkSheet, 1, 1, 2, 1);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, 2, 2, 1);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, 3, 2, 1);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, 4, 2, 1);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, 5, 2, 1);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, 6, 2, 1);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, 7, 2, 1);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, 8, 2, 1);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, 9, 2, 1);//表头行合并单元格
            ExcelHelper.SetCellValue(xlWorkSheet, 1, tempArray.Length + 10, "降温值(℃)");
            ExcelHelper.SetCellValue(xlWorkSheet, 1, tempArray.Length + 11, "生成时间：");
            ExcelHelper.SetCellValue(xlWorkSheet, 2, tempArray.Length + 11, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
            ExcelHelper.MergeCells(xlWorkSheet, 1, 10, 1, tempArray.Length);//表头行合并单元格
            ExcelHelper.MergeCells(xlWorkSheet, 1, tempArray.Length + 10, 2, 1);//表头行合并单元格
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, $"A1:C{lastrowMXB + 1}", Excel.XlHAlign.xlHAlignCenter);//居中对齐
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, $"E1:X{lastrowMXB + 1}", Excel.XlHAlign.xlHAlignCenter);//居中对齐

            string[,] arrCANS2 = new string[5, 1]
            {
                    { "注：1.上表弧垂已按照备注中温度值考虑初审长影响，如现场气温与上表所列气温不符，可用插值法求得观测弧垂。"},
                    { $"       2.架线施工时过牵引长度值应尽量减少，最大不应超过{BRlen}m。"},
                    { "       3.长连续档应选择档距较大的“直-直”档进行弧垂观测；“耐-直-耐”档本档过牵引则选邻档进行观测。"},
                    { "       4.如因塔位调整导致档距与上表不符，请用百米架线弧垂计算观测弧垂，或联系设计人员处理。"},
                    { $"       5.所用规范{NewVersion}，粗糙系数{Global.CalPara.Grh}"},
            };
            ExcelHelper.SetRangeValue(xlWorkSheet, lastrowMXB + 2, 1, 5, 1, arrCANS2);
        }

        /// <summary>
        /// 根据起始温度、终止温度、步长，生成等差一维 double 数组（最后一项严格等于 endtem）
        /// </summary>
        /// <param name="starttem">起始温度</param>
        /// <param name="endtem">终止温度</param>
        /// <param name="steptem">步长</param>
        /// <returns>温度一维数组</returns>
        private static double[] CreateTemperatureArray(double starttem, double endtem, double steptem)
        {
            List<double> tempList = new List<double>();

            // 第一步：加入起始温度
            double current = starttem;
            tempList.Add(current);

            // 第二步：循环按步长增加，直到接近 endtem
            while (true)
            {
                current += steptem;

                // 如果超过了 endtem，就停止
                if (current > endtem)
                    break;

                tempList.Add(current);
            }

            // 第三步：强制把最后一项设为 endtem（关键！）
            if (tempList.Count > 0 && tempList.Last() != endtem)
            {
                tempList.Add(endtem);
            }

            return tempList.ToArray();
        }
        private void 操作流程ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "操作流程";
            string lblProcess =
                $"1.需向界面中【OPGW用MXB】表导入“OPGW用MXB”，格式为“.xls”“.xlsx”或“.xlsm”，其中需有名为“OPGW用MXB”的工作表，且表头行必须与界面中【OPGW用MXB】表头行完全一致。" +
                $"\r\n" +
                $"\r\n2.“OPGW用MXB”文件可在菜单上【第1步 生成OPGW用MXB】用含有“MXB”的excel(该文件可从道亨排杆软件中选择“安徽院_aq”模版导出)生成，生成后请注意部分列需手动补充数据。" +
                $"\r\n" +
                $"\r\n3.如无“MXB”，可在【第2步 导入OPGW用MXB】下拉菜单导出(或右键导出)界面中的“OPGW用MXB”，手动填写后再导入。" +
                $"\r\n" +
                $"\r\n4.“OPGW用MXB”导入成功后程序会自动检查数据格式，表头行变绿则该列无格式错误(但不代表内容没有错误)；表头行变红则该列有错误；表头行不变色则说明未检查该列。" +
                $"\r\n" +
                $"\r\n5.注意检查【OPGW用MXB】的塔全高是否正确，该数值为从MXB中获取，有可能因排杆时设置不正确导致数字错误，从而造成光缆盘长计算错误！" +
                $"\r\n" +
                $"\r\n6.本软件能够自动判断并根据最大累计耐张段长设置光缆开断塔，也支持手动将某塔设为光缆开断塔，需在运行前先在第三列填写“是”。" +
                $"\r\n" +
                $"\r\n7.本软件支持直线塔但地线为耐张的特殊情况，此时该塔“塔型”列需填写2。" +
                $"\r\n" +
                $"\r\n8.界面中【OPGW用MXB】允许右键保存数据，以备再次打开软件时使用。" +
                $"\r\n" +
                $"\r\n9.界面中【工程参数】无法修改，需回到软件主界面中修改后再打开本界面。";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示

        }

        private void 第2步导入OPGW用MXBToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void 注意事项ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "注意事项";
            string lblProcess =
                $"1.本软件所用的“MXB”源文件可从道亨排杆软件中读取，导出时选择“安徽院_aq”模版" +
                $"\r\n" +
                $"\r\n2.如有左右两根OPGW光缆，则本软件仅支持OPGW型号相同且在同一杆塔处接头，如两根OPGW型号不同或需要在不同的杆塔引下接头，请在生成的OPGW明细表基础上自行修改。" +
                $"\r\n" +
                $"\r\n3.本软件支持某耐张段无OPGW光缆的特殊情况，此时需将某杆塔前侧整个耐张段内的“光缆根数”列填0或置空。" +
                $"\r\n" +
                $"\r\n4.本软件支持手动将某塔设为光缆开断塔，此时需在运行前先在第三列填写“是”。" +
                $"\r\n" +
                $"\r\n5.程序支持直线塔但地线为耐张的特殊情况，此时该塔“塔型”列需填写2。如“塔型”列为2则该塔对应的“前金具串型”“后金具串型”列都必须有内容。" +
                $"\r\n" +
                $"\r\n6.在OPGW架线弧垂计算时，如某塔对应的“前金具串型”“后金具串型”列都有内容，则无论该塔“塔型”为1还是2均默认该塔地线为耐张。";


            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }

    }
}

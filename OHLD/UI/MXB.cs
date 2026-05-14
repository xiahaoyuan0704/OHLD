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

namespace OHLD.UI
{
    public partial class MXB : Form
    {
        public double set_span;       //公共变量，档距
        public double set_lv;         //公共变量，垂直档距
        public double set_lv1;        //公共变量，单侧垂直档距
        public double set_angle;      //公共变量，高差角度
        public double set_spanR;      //公共变量，档距比
        public static List<string> GTMXBHeader = new List<string> {"杆塔编号", "塔位里程m", "塔位高程m", "杆塔型式", "杆塔呼高m", "桩号", "档距m", "参考线长m", "不含耐张串线长m", "水平档距m",
                        "垂直档距m", "施工基面m", "耐张段长度/代表档距m", "转角度数", "接地型式", "导线金具串型", "导线金具串数", "导线绝缘子材质", "导线绝缘子型号", "导线绝缘子每肢片数",
                        "跳线金具串型", "跳线金具串数量", "跳线绝缘子材质", "跳线绝缘子型号", "跳线绝缘子每肢片数", "地线金具串型", "地线金具串数量", "地线绝缘子材质", "地线绝缘子型号", "地线绝缘子每肢片数",
                        "悬垂串重锤片数", "跳线串重锤片数", "导地线接头", "导线间隔棒数", "导线防振锤数", "地线防振锤数", "交叉跨越物", "气象区", "导线型号", "地线型号",
                        "总相数", "转角/度", "转角/分", "转角/秒", "导线安全系数", "地线安全系数","单侧垂直档距m"};
        public int col_GTMXBHeader = GTMXBHeader.Count;

        public static List<string> MXBPrompt = new List<string>
                                                {
                                                    "本塔设计编号，不能为空",
                                                    "本塔塔位里程，不能为空",
                                                    "本塔测量桩号，不能为空",
                                                    "本塔杆位高程，单位m，只能是数字，且不能为空",
                                                    "本塔杆位移动，单位m，只能是数字或为空",
                                                    "本塔塔型，不能为空",
                                                    "本塔呼高，单位m，只能是数字，且不能为空",
                                                    "本塔全高，单位m，只能是数字，且不能为空",
                                                    "本塔前侧档的档距，单位m，只能是数字，且不能为空",
                                                    "本塔前侧档的参考线长，单位m，只能是数字，且不能为空",

                                                    "本塔前侧档地线根数，只能是数字或为空",
                                                    "本塔水平档距，单位m，只能是数字，且不能为空",
                                                    "本塔垂直档距，单位m，只能是数字，且不能为空",
                                                    "本塔施工基面抬高数，单位m，只能是数字或为空",
                                                    "本塔前侧耐张段内的气象区，耐张塔必填，直线塔为空",
                                                    "本塔前侧耐张段内的导线参数，耐张塔必填，直线塔为空",
                                                    "本塔前侧耐张段内的地线参数，如有地线则耐张塔必填，直线塔为空",
                                                    "本塔前侧耐张段内的另一种地线参数，可为空",
                                                    "本耐张塔前侧连续当个数，如为耐张塔则必填，程序根据这里有没有内容判断是不是耐张塔",
                                                    "本塔为耐张塔，则有转角线",

                                                    "本塔前侧耐张段的长度，为耐张塔则需要填写，单位m，否则不填",
                                                    " ",
                                                    "本塔前侧耐张段的代表档距，为耐张塔则需要填写，单位m，否则不填",
                                                    " ",
                                                    "本塔有度数则填写数字，否则不填",
                                                    "本塔有度数则填写数字，否则不填",
                                                    "本塔有度数则填写数字，否则不填",
                                                    " ",
                                                    "本塔的接地型号",
                                                    "如为耐张塔则为后侧耐张串型号，如为直线塔则为该塔的一种悬垂串",

                                                    "对应金具串的数量，只能为数字或为空",
                                                    "如为耐张塔则为前侧耐张串型号，如为直线塔则为该塔的另一种悬垂串，可为空",
                                                    "对应金具串的数量，只能为数字或为空",
                                                    "如为耐张塔则为跳线串型号，可为空",
                                                    "对应金具串的数量，只能为数字或为空",
                                                    "如为耐张塔则为后侧地线耐张串型号，如为直线塔则为地线悬垂串型号",
                                                    "对应金具串的数量，只能为数字或为空",
                                                    "如为耐张塔则为前侧地线耐张串型号",
                                                    "对应金具串的数量，只能为数字或为空",
                                                    " ",

                                                    "每串悬垂串的重锤片数量，为空或填数字",
                                                    "本塔前侧间隔棒数量，可不填写，本程序可以自动计算",
                                                    "本塔后侧导线防振锤数量，可不填写，本程序可以自动计算",
                                                    "本塔前侧导线防振锤数量，可不填写，本程序可以自动计算",
                                                    "本塔后侧地线防振锤数量，可不填写，本程序可以自动计算",
                                                    "本塔前侧地线防振锤数量，可不填写，本程序可以自动计算",
                                                    "本塔后侧单侧垂直档距，单位m，可不填，仅供后续计算时参考",
                                                    "本塔前侧单侧垂直档距，单位m，可不填，仅供后续计算时参考",
                                                    "本塔前侧交叉跨越物，可为空",
                                                    "本塔前侧档导线安全系数，耐张塔必填，直线塔为空",
                                                    "本塔前侧档地线安全系数，耐张塔必填，直线塔为空"
                                                };


        //表格工具
        private OleExcel excelUtil = new OleExcel();
        public MXB()
        {
            InitializeComponent();
            this.FormClosing += MXB_FormClosing; // 手动订阅事件
            tabControl1.SelectedIndexChanged -= tabControl1_SelectedIndexChanged; // 先取消重复绑定
            tabControl1.SelectedIndexChanged += tabControl1_SelectedIndexChanged;
            DataGridViewHelper.AddRowNumbers(this.DG_MXB);//datagridview添加行号
            DataGridViewHelper.EnableDoubleBuffering(this.DG_MXB);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.EnableDoubleBuffering(this.SpacerPara);// 打开双缓冲区，使得datagridview刷新速度更快
            // 创建右键菜单
            ContextMenuStrip contextMenu = new ContextMenuStrip();
            // 添加菜单项
            ToolStripMenuItem importItem = new ToolStripMenuItem("导入MXB");
            ToolStripMenuItem checkItem = new ToolStripMenuItem("检查MXB");
            ToolStripMenuItem exportItem = new ToolStripMenuItem("导出MXB");
            ToolStripMenuItem deleteItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem saveItem = new ToolStripMenuItem("保存");
            // 将菜单项添加到菜单中
            contextMenu.Items.AddRange(new ToolStripItem[] {importItem, checkItem, exportItem, deleteItem, saveItem });            
            DG_MXB.ContextMenuStrip = contextMenu;// 为DataGridView分配右键菜单

            importItem.Click += (sender, e) => 
            {
                bool isOK = ImportMXB(DG_MXB);
                if (isOK)
                { 
                    bool isDataValid = CheckMXB();
                    if (!isDataValid)
                    {
                        MessageBox.Show("校验通过");
                    }
                }
            };// 这里添加导入逻辑

            checkItem.Click += (sender, e) => 
            {
                bool isDataValid = CheckMXB();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
                Remark.Visible = true;
            };// 这里添加检查逻辑
            exportItem.Click += (sender, e) => 
            {
                DataGridViewHelper.PutOutExcel("MXB", DG_MXB);// 这里添加导出逻辑
            };
            deleteItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(DG_MXB);// 这里添加删除逻辑
            };
            saveItem.Click += (sender, e) => {
                DataGridViewHelper.BulkInsertDataGridToAccess(DG_MXB, "form_mxb", Global.LocalConnectionString);
                MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
            };//添加保存逻辑


        }
        private bool isInitializing = false;//防止触发其他方法
        private void MXB_Load(object sender, EventArgs e)
        {
            isInitializing = true; // 标记初始化开始，防止触发其他方法
            this.Text = OverHLDesign.Tablename;//给窗体命名
            DataGridViewHelper.BindColumnTooltips(DG_MXB, MXBPrompt);//给DataGridView每一列设置注释提醒
            this.Text = OverHLDesign.Tablename;
            string query;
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
            SpacerAvgSpan.Text = Global.Config.AVHammer.SpacerAvgSpan.ToString();//间隔棒平均次档距

            WireSpan01.Text = Global.Config.AVHammer.WireSpan01.ToString();//导线1档距
            WireSpan02.Text = Global.Config.AVHammer.WireSpan02.ToString();//导线2档距
            WireSpan03.Text = Global.Config.AVHammer.WireSpan03.ToString();//导线3档距
            WireSpan04.Text = Global.Config.AVHammer.WireSpan04.ToString();//导线4档距
            WireSpan05.Text = Global.Config.AVHammer.WireSpan05.ToString();//导线5档距
            BWireSpan01.Text = Global.Config.AVHammer.BWireSpan01.ToString();//地线1档距
            BWireSpan02.Text = Global.Config.AVHammer.BWireSpan02.ToString();//地线2档距
            BWireSpan03.Text = Global.Config.AVHammer.BWireSpan03.ToString();//地线3档距
            BWireSpan04.Text = Global.Config.AVHammer.BWireSpan04.ToString();//地线4档距
            BWireSpan05.Text = Global.Config.AVHammer.BWireSpan05.ToString();//地线5档距
            OWireSpan01.Text = Global.Config.AVHammer.OWireSpan01.ToString();//光缆1档距
            OWireSpan02.Text = Global.Config.AVHammer.OWireSpan02.ToString();//光缆2档距
            OWireSpan03.Text = Global.Config.AVHammer.OWireSpan03.ToString();//光缆3档距
            OWireSpan04.Text = Global.Config.AVHammer.OWireSpan04.ToString();//光缆4档距
            OWireSpan05.Text = Global.Config.AVHammer.OWireSpan05.ToString();//光缆5档距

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
            SpacerAvgSpan.Enabled = false;

            InsNzMaterial.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件不能写入，但能选择
            InsXcMaterial.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件不能写入，但能选择
            InsTxMaterial.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件不能写入，但能选择
            TxYesno01.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件不能写入，但能选择
            TxYesno02.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件不能写入，但能选择
            WireSpan01.Enabled = false;
            WireSpan02.Enabled = false;
            WireSpan03.Enabled = false;
            WireSpan04.Enabled = false;
            WireSpan05.Enabled = false;
            BWireSpan01.Enabled = false;
            BWireSpan02.Enabled = false;
            BWireSpan03.Enabled = false;
            BWireSpan04.Enabled = false;
            BWireSpan05.Enabled = false;
            OWireSpan01.Enabled = false;
            OWireSpan02.Enabled = false;
            OWireSpan03.Enabled = false;
            OWireSpan04.Enabled = false;
            OWireSpan05.Enabled = false;

            TxYesno01.Items.Add("是");
            TxYesno01.Items.Add("否");
            TxYesno02.Items.Add("是");
            TxYesno02.Items.Add("否");

            TxNum01.Maximum = 8;//设置跳线串1最大最小值
            TxNum01.Minimum = 0;
            TxNum02.Maximum = 8;//设置跳线串2最大最小值
            TxNum02.Minimum = 0;

            query = $"SELECT DISTINCT Material FROM insulator";
            Common.MySqlHelper.FillComboBoxFromMySql(query, InsNzMaterial, "Material", Global.SQLConnectionString);// 连接云端数据库insulator表，为ComboBox：InsNzMaterial下拉选项赋Material值
            Common.MySqlHelper.FillComboBoxFromMySql(query, InsXcMaterial, "Material", Global.SQLConnectionString);// 连接云端数据库insulator表，为ComboBox：InsXcMaterial下拉选项赋Material值
            Common.MySqlHelper.FillComboBoxFromMySql(query, InsTxMaterial, "Material", Global.SQLConnectionString);// 连接云端数据库insulator表，为ComboBox：InsTxMaterial下拉选项赋Material值

            // 连接云端数据库绝缘子“insulator_string”表，将其中跳线金具串型号赋值给tx_type01和 tx_type02 的Combox下拉列表
            string voltageValue = ProjVoltage.Text?.Trim() ?? string.Empty;
            if (string.IsNullOrEmpty(voltageValue))
            {
                MessageBox.Show("请选择有效的电压等级！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            // 2. 防注入核心：参数化SQL（@Voltage占位符，去掉所有拼接），保留原有业务查询逻辑
            query = "SELECT DISTINCT Model FROM insulator_string WHERE voltage = @Voltage AND (Type LIKE '%跳线串%')";
            // 3. 构造参数字典：Key对应SQL中的@占位符，Value为处理后的实际值
            var paramDict = new List<MySqlParameter> { new MySqlParameter("@Voltage", voltageValue )}; // 键必须和SQL中的@占位符完全一致
            Common.MySqlHelper.FillComboBoxFromMySql(query, TxType01, "Model", Global.SQLConnectionString, paramDict.ToArray());// 连接云端数据库insulator表，为ComboBox：TxType01下拉选项赋Model值
            Common.MySqlHelper.FillComboBoxFromMySql(query, TxType02, "Model", Global.SQLConnectionString, paramDict.ToArray());// 连接云端数据库insulator表，为ComboBox：TxType02下拉选项赋Model值

            //// 连接云端数据库jiangbaz表，填写导线间隔棒次档距相关参数
            //query = string.Format(@"SELECT N1,N2,N3,N4,N5,N6,N7,N8,N9,N10,N11,N12,N13,N14,N15,N16,N17,N18,N19,N20,N21,N22,N23,N24,N25,N26,N27,remark FROM spacer WHERE averageSubspan={0}", SpacerAvgSpan.Text);
            //DataGridViewHelper.CloudToDGV(query, "spacer", SpacerPara);

            string avgSpanText = SpacerAvgSpan.Text?.Trim() ?? string.Empty;
            if (string.IsNullOrEmpty(avgSpanText))
            {
                MessageBox.Show("请先输入间隔棒平均次档距值！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            // 2. 数值合法性校验：必须是数字（匹配averageSubspan数值字段），非数字直接提示
            if (!double.TryParse(avgSpanText, out double avgSpanValue))
            {
                MessageBox.Show("平均次档距必须输入有效数字！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            // 3. 防注入核心：参数化SQL（@AvgSpan占位符），去掉所有string.Format拼接
            query = @"SELECT N1,N2,N3,N4,N5,N6,N7,N8,N9,N10,N11,N12,N13,N14,N15,N16,N17,N18,N19,N20,N21,N22,N23,N24,N25,N26,N27,remark 
                FROM spacer WHERE averageSubspan = @AvgSpan";

            // 4. 构造MySQL参数：显式指定Double类型（匹配数据库数值字段，避免类型转换问题）
            MySqlParameter[] sqlParams = new[]{ new MySqlParameter("@AvgSpan", MySqlDbType.Double) { Value = avgSpanValue }};

            // 5. 调用改造后的CloudToDGV，传递参数数组实现防注入
            DataGridViewHelper.CloudToDGV(query, "spacer", SpacerPara, sqlParams);

            // 【新增1】加载数据后立即禁用自动列生成，防止后续操作覆盖列配置
            SpacerPara.AutoGenerateColumns = false;

            // 【新增2】防护：判断是否有数据，再设置行头
            if (SpacerPara.Rows.Count > 0)
            {
                SpacerPara.Rows[0].HeaderCell.Value = "该档最小线长m";
            }
            SpacerPara.TopLeftHeaderCell.Value = "安装个数";
            // 【新增3】扩大行头宽度，确保文字显示
            SpacerPara.RowHeadersWidth = 120;
            // 原代码：设置列HeaderText（保留）
            List<string> myStringArray = new List<string> { "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "备注" };
            // 【新增4】防护：列数匹配才设置HeaderText
            if (SpacerPara.Columns.Count == myStringArray.Count)
            {
                for (int i = 0; i < myStringArray.Count; i++)
                {
                    SpacerPara.Columns[i].HeaderText = myStringArray[i];
                }
            }

            // 【调整】列宽和排序模式：先设最小宽度+禁止排序，再自动调整
            foreach (DataGridViewColumn column in SpacerPara.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.NotSortable; // 先禁止排序
                column.Width = Math.Max(column.Width, 30); // 先设最小宽度30
            }
            SpacerPara.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells); // 再自动适配内容

            // 原代码：清除选中（保留）
            SpacerPara.ClearSelection(); //清除蓝色选中行
            // 2. 防注入核心：参数化SQL（@Voltage占位符，去掉所有拼接），保留原有业务查询逻辑
            // 1. 加载InsNzType：根据InsNzMaterial.Text筛选
            string queryNz = "SELECT Model FROM insulator WHERE Material = @material"; // 参占位符?material
            var paramNz = new List<MySqlParameter> { new MySqlParameter("@material", InsNzMaterial.Text ) }; // 键必须和SQL中的@占位符完全一致
            Common.MySqlHelper.FillComboBoxFromMySql(queryNz, InsNzType, "Model", Global.SQLConnectionString, paramNz.ToArray());

            // 2. 加载InsXcType：根据InsXcMaterial.Text筛选
            string queryXc = "SELECT Model FROM insulator WHERE Material = @material";
            var paramXc = new List<MySqlParameter> { new MySqlParameter("@material", InsXcMaterial.Text) }; // 键必须和SQL中的@占位符完全一致
            Common.MySqlHelper.FillComboBoxFromMySql(queryXc, InsXcType, "Model", Global.SQLConnectionString, paramXc.ToArray());

            // 3. 加载InsTxType：根据InsTxMaterial.Text筛选
            string queryTx = "SELECT Model FROM insulator WHERE Material = @material";
            var paramTx = new List<MySqlParameter> { new MySqlParameter("@material", InsTxMaterial.Text) }; // 键必须和SQL中的@占位符完全一致
            Common.MySqlHelper.FillComboBoxFromMySql(queryTx, InsTxType, "Model", Global.SQLConnectionString, paramTx.ToArray());

            // 4连接本地数据库form_insulator表，填写绝缘子相关参数
            query = $"SELECT * FROM form_insulator_and_str WHERE ID = 2";
            InsulatorAndStr insulatorandstr = Global.dbProject.GetDataTable(query, null).ToSingleModel<InsulatorAndStr>();

            InsNzMaterial.Text = insulatorandstr.InsNzMaterial.ToString(); //耐张串绝缘子材质
            InsNzType.Text = insulatorandstr.InsNzType.ToString();//耐张串绝缘子型号
            InsNzNum.Text = insulatorandstr.InsNzNum.ToString();//耐张串每肢片数

            InsXcMaterial.Text = insulatorandstr.InsXcMaterial.ToString();//悬垂串绝缘子材质
            InsXcType.Text = insulatorandstr.InsXcType.ToString();//悬垂串绝缘子型号
            InsXcNum.Text = insulatorandstr.InsXcNum.ToString();//悬垂串每肢片数

            InsTxMaterial.Text = insulatorandstr.InsTxMaterial.ToString();//跳线串绝缘子材质
            InsTxType.Text = insulatorandstr.InsTxType.ToString();//跳线串绝缘子型号
            InsTxNum.Text = insulatorandstr.InsTxNum.ToString();//跳线串每肢片数

            TxYesno01.Text = insulatorandstr.TxYesno01.ToString();//是否要跳线串1
            TxType01.Text = insulatorandstr.TxType01.ToString();//跳线串1的型号
            TxNum01.Text = insulatorandstr.TxNum01.ToString();//每塔跳线串1的数量

            TxYesno02.Text = insulatorandstr.TxYesno02.ToString();//是否要跳线串2
            TxType02.Text = insulatorandstr.TxType02.ToString();//跳线串2的型号
            TxNum02.Text = insulatorandstr.TxNum02.ToString();//每塔跳线串2的数量


            //当材质变化时，计算绝缘子串的爬电距离
            InsNzCreepageDis.Text = Creepage(InsNzMaterial.Text, InsNzType.Text, ProjVoltage.Text, InsNzNum.Text);
            InsXcCreepageDis.Text = Creepage(InsXcMaterial.Text, InsXcType.Text, ProjVoltage.Text, InsXcNum.Text);
            InsTxCreepageDis.Text = Creepage(InsTxMaterial.Text, InsTxType.Text, ProjVoltage.Text, InsTxNum.Text);

            Span.Maximum = 5000;
            Span.Minimum = 100;
            Span.Value = 800;

            LV1.Maximum = 5000;
            LV1.Minimum = 100;
            LV1.Value = 700;

            HightDfferenceAng.Maximum = 90;
            HightDfferenceAng.Minimum = 5;
            HightDfferenceAng.Value = 20;

            LV.Maximum = 5000;
            LV.Minimum = 100;
            LV.Value = 900;

            spanRatio.Maximum = 10;
            spanRatio.Minimum = 1;
            spanRatio.Value = 2.5M;
            spanRatio.Increment = 0.1M;//每次增减0.1
            
            // 5 连接本地数据库，填写杆塔明细表相关参数
            query = "SELECT * FROM form_mxb";
            List<string> DG_MXBHeader = new List<string> { "杆塔编号", "塔位里程", "测量桩号", "杆位高程", "杆位移动", "杆塔型式", "杆塔标高", "塔全高", "档距", "档内导线长"
                , "档地线根数", "水平档距", "垂直档距", "施工基面","气象区","导线型号" ,"地线型号" ,"地线2型号" ,"连续档个数" ,"转角线"
                ,"耐张段长" ,"间隔线2" ,"代表档距" ,"转角左右" ,"转角度","转角分" ,"转角秒" ,"中心桩位移" ,"接地型式" ,"后绝串型号" 
                ,"后绝串数量","前绝串型号" ,"前绝串数量" ,"跳线串型号" ,"跳线串数量","后地金型号" ,"后地金数量" ,"前地金型号" ,"前地金数量" ,"导与地接头" 
                ,"导重锤片数","间隔棒" ,"后导防振数" ,"前导防振数" ,"后地防振数","前地防振数" ,"后侧LV" ,"前侧LV" ,"交叉跨越" ,"导安全系数" 
                ,"地安全系数" }; 
            int Col = 51;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, DG_MXBHeader, Col, DG_MXB);            
            foreach (DataGridViewColumn column in DG_MXB.Columns)//不允许按列排序
            {column.SortMode = DataGridViewColumnSortMode.NotSortable;}
            isInitializing = false; // 标记初始化完成
            Remark.Visible = false;
        }
       
        public static bool WorksheetExists(Excel.Workbook workbook, string sheetName)
        {
            foreach (Excel.Worksheet sheet in workbook.Sheets)
            {
                if (sheet.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }
  
        public static void releaseObject(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {Marshal.ReleaseComObject(obj);}
            obj = null;
        }
        private void 导入MXB_Click(object sender, EventArgs e)//明细表MXB导入
        {
            bool isOK = ImportMXB(DG_MXB);
            if (isOK)
            {
                bool isDataValid = CheckMXB();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            }
        }
        private void GTMXB_01_Click(object sender, EventArgs e)
        {
            firstGTMXB();
            Program.UpdateLoginCount("生成杆塔明细表");
        }
        /// <summary>
        /// 初步生成杆塔明细表，已做COM 资源释放修改
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void 第1步初步生成杆塔明细表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            firstGTMXB();
            Program.UpdateLoginCount("生成杆塔明细表");
        }

        private void firstGTMXB()
        {
            bool isDataValid = CheckMXB();
            if (isDataValid)
            {
                return;
            }
            set_span = Convert.ToDouble(Span.Value);//公共变量，档距
            set_lv = Convert.ToDouble(LV.Value);//公共变量，垂直档距
            set_lv1 = Convert.ToDouble(LV1.Value);//公共变量，单侧垂直档距
            set_angle = Convert.ToDouble(HightDfferenceAng.Value);//公共变量，高差角度
            set_spanR = Convert.ToDouble(spanRatio.Value);//公共变量，档距比

            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Sheets xlWorkSheets = null;
            Excel.Range tempRange = null;
            Excel.Range mergeRange = null;
            try
            {
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    return;
                }
                int lastrowMXB = DG_MXB.Rows.Count;//确定MXB的行数 
                bool jud_Span = false;
                if (lastrowMXB == 0)
                {
                    MessageBox.Show("请先导入MXB！");
                    return;
                }
                else
                {
                    // 禁用视觉样式以确保自定义颜色生效
                    DG_MXB.EnableHeadersVisualStyles = false;
                    for (int i = 0; i < lastrowMXB - 1; i++)
                    {
                        object cellValue = DG_MXB.Rows[i].Cells[8].Value;//档距，如果不是数字（为空已包含在内）
                        if (!TowerLoad.IsNumeric(cellValue.ToString()))
                        {
                            DG_MXB.Rows[i].Cells[8].Style.BackColor = Color.Red;
                            jud_Span = true;
                        }
                        else
                        { DG_MXB.Rows[i].Cells[8].Style.BackColor = Color.White; }
                    }
                }
                if (jud_Span)
                {
                    DG_MXB.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                    MessageBox.Show("请先将界面上MXB中的档距修正为数字！");
                    return;
                }
                else
                {
                    DG_MXB.Columns[8].HeaderCell.Style.BackColor = Color.White;
                }
                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();
                progressForm.Text = $"请稍等……";

                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);//创建工作簿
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
                xlWorkSheet.Name = "封面";
                ExcelCoverSet(xlWorkSheet);//调用表格的格式处理和不变化内容填写
                ExcelCoverPageSet(xlApp, xlWorkSheet);//调用表格的打印格式处理和变化内容填写

                //2 添加"MXB"
                ExcelHelper.AddWorksheet(xlWorkSheets, 2, "MXB");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["MXB"];
                ExcelHelper.SetRangeValue(
                    xlWorkSheet,                  // 目标工作表
                    1,                            // 起始行：第1行
                    1,                            // 起始列：第1列
                    DG_MXB.Rows.Count + 1,        // 行数：DataGridView行数+1（含表头）
                    51,                           // 列数：51列
                    DataGridViewHelper.PutOutArr(DG_MXB, 51) //将二维数组中的数据导入到Excel工作表中，这样速度最快
                );

                //3添加“参数设置”表
                ExcelHelper.AddWorksheet(xlWorkSheets, 3, "参数设置");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["参数设置"];
                OverHLDesign.ExcelUnchangingParaSet(xlApp, xlWorkSheet);//表格的格式处理和不变化内容填写
                OverHLDesign.ExcelBasicParaSet(xlWorkSheet);//工程基本参数内容填写

                int[,] arrCANS4 = new int[3, 2] { { (int)WireSpan01.Value, (int)WireSpan01.Value }, { (int)BWireSpan01.Value, (int)BWireSpan01.Value }, { (int)OWireSpan01.Value, (int)OWireSpan01.Value } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 7, 3, 2, arrCANS4);

                arrCANS4 = new int[3, 2] { { (int)WireSpan02.Value, (int)WireSpan02.Value }, { (int)BWireSpan02.Value, (int)BWireSpan02.Value }, { (int)OWireSpan02.Value, (int)OWireSpan02.Value } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 10, 3, 2, arrCANS4);

                arrCANS4 = new int[3, 2] { { (int)WireSpan03.Value, (int)WireSpan03.Value }, { (int)BWireSpan03.Value, (int)BWireSpan03.Value }, { (int)OWireSpan03.Value, (int)OWireSpan03.Value } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 13, 3, 2, arrCANS4);

                arrCANS4 = new int[3, 2] { { (int)WireSpan04.Value, (int)WireSpan04.Value }, { (int)BWireSpan04.Value, (int)BWireSpan04.Value }, { (int)OWireSpan04.Value, (int)OWireSpan04.Value } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 16, 3, 2, arrCANS4);

                arrCANS4 = new int[3, 2] { { (int)WireSpan05.Value, (int)WireSpan05.Value }, { (int)BWireSpan05.Value, (int)BWireSpan05.Value }, { (int)OWireSpan05.Value, (int)OWireSpan05.Value } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 3, 19, 3, 2, arrCANS4);
                ExcelHelper.SetCellValue(xlWorkSheet, 7, 7, SpacerAvgSpan.Text);//导线间隔棒平均档距
                if (ProjSpacer.Text == "是")//导线间隔棒参数
                {
                    ExcelHelper.SetRangeValue(xlWorkSheet, 8, 5, SpacerPara.Rows.Count + 1, 27, DataGridViewHelper.PutOutArr(SpacerPara, 27));
                }

                // 4 添加“结构专业杆塔统计表”
                ExcelHelper.AddWorksheet(xlWorkSheets, 4, "结构专业杆塔统计表");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["结构专业杆塔统计表"];
                List<string> TowerHeader = new List<string> { "序号", "杆塔编号", "塔位高程(m)", "杆塔型式", "电气呼高(m)", "桩号", "转角度数(°)", "气象区", "电气地形", "结构呼高(m)", "地质区段", "地质地形", "备注" };
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, TowerHeader.Count, TowerHeader.ToArray());
                ExcelHelper.SetColumnWidth(xlWorkSheet, "D:H", 25);//设置列宽

                object[,] towerdata = new object[lastrowMXB, 13];

                for (int i = 0; i < lastrowMXB; i++)//0到11列、13到14列，30到33列、36到45列合并单元格
                {
                    if (lastrowMXB <= 0) continue;
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (lastrowMXB)));
                    progressForm.Text = $"正在处理excel表格格式，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新

                    //1先处理第一行就有数据的
                    towerdata[i, 0] = i + 1;//杆塔编号
                    towerdata[i, 1] = DG_MXB.Rows[i].Cells[0].Value;//杆塔编号
                    towerdata[i, 2] = DG_MXB.Rows[i].Cells[3].Value;//塔位高程m
                    towerdata[i, 3] = DG_MXB.Rows[i].Cells[5].Value;//杆塔型式
                    towerdata[i, 4] = DG_MXB.Rows[i].Cells[6].Value;//杆塔呼高m
                    towerdata[i, 5] = DG_MXB.Rows[i].Cells[2].Value;//桩号
                    towerdata[i, 7] = DG_MXB.Rows[i].Cells[14].Value;//气象区

                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[24].Value))//转角度数
                    {
                        towerdata[i, 6] = Convert.ToString(DG_MXB.Rows[i].Cells[24].Value)
                                            + Convert.ToString(DG_MXB.Rows[i].Cells[25].Value)
                                            + Convert.ToString(DG_MXB.Rows[i].Cells[26].Value);
                    }
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[19].Value))
                    {
                        ExcelHelper.SetCellBackColor(xlWorkSheet, i + 2, 4, Color.LightGreen);//绝缘子底色改为浅绿色
                    }//绝缘子底色改为浅绿色
                }
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, lastrowMXB, 13, towerdata);//从第2行第1列单元格开始，给其后方的lastrowMXB行、13列单元格赋值二维数组towerdata。
                ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "A:M", Excel.XlHAlign.xlHAlignCenter);//水平居中
                ExcelHelper.SetBordersLine(xlWorkSheet, "A1:M" + (lastrowMXB + 1), Excel.XlLineStyle.xlContinuous);// 设置边框
                ExcelHelper.SetCellValue(xlWorkSheet, 1, 14, DateTime.Now.ToString("生成时间"));
                ExcelHelper.SetCellValue(xlWorkSheet, 2, 14, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));// 输出当前日期和时间

                // 5添加“本工程杆塔明细表中间成果”
                object[,] mxbdata = new object[lastrowMXB * 2 + 1, col_GTMXBHeader];
                string weatherArea = DG_MXB.Rows[0].Cells[14].Value.ToString();//气象区名称;
                string wire = DG_MXB.Rows[0].Cells[15].Value.ToString();//导线型号;
                string Bwire = DG_MXB.Rows[0].Cells[16].Value.ToString();//地线型号;
                string wiresafty = DG_MXB.Rows[0].Cells[49].Value.ToString();//导线安全系数;
                string Bwiresafty = DG_MXB.Rows[0].Cells[50].Value.ToString();//导线安全系数;
                object[,] jgb = DataGridViewHelper.PutOutArr(SpacerPara, 26);//间隔棒表导出二维数组

                for (int i = 0; i < lastrowMXB; i++)
                {
                    if (lastrowMXB <= 0) continue;
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (lastrowMXB)));
                    progressForm.Text = $"正在处理数据，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新
                    int targetRow = 2 * i;

                    //1先处理第一行就有数据的
                    mxbdata[targetRow, 0] = DG_MXB.Rows[i].Cells[0].Value;//杆塔编号
                    mxbdata[targetRow, 1] = DG_MXB.Rows[i].Cells[1].Value;//塔位里程m
                    mxbdata[targetRow, 2] = DG_MXB.Rows[i].Cells[3].Value;//塔位高程m
                    mxbdata[targetRow, 3] = DG_MXB.Rows[i].Cells[5].Value;//杆塔型式
                    mxbdata[targetRow, 4] = DG_MXB.Rows[i].Cells[6].Value;//杆塔呼高m
                    mxbdata[targetRow, 5] = DG_MXB.Rows[i].Cells[2].Value;//桩号
                    mxbdata[targetRow, 9] = DG_MXB.Rows[i].Cells[11].Value;//水平档距m
                    mxbdata[targetRow, 10] = DG_MXB.Rows[i].Cells[12].Value;//垂直档距m
                    mxbdata[targetRow, 11] = DG_MXB.Rows[i].Cells[13].Value;//施工基面m
                    mxbdata[targetRow, 13] = DG_MXB.Rows[i].Cells[23].Value.ToString() + DG_MXB.Rows[i].Cells[24].Value.ToString() + DG_MXB.Rows[i].Cells[25].Value.ToString() + DG_MXB.Rows[i].Cells[26].Value.ToString();//转角度数
                    mxbdata[targetRow, 14] = DG_MXB.Rows[i].Cells[28].Value;//接地型式
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[24].Value))//转角度
                    { mxbdata[targetRow, 41] = (DG_MXB.Rows[i].Cells[24].Value.ToString()).Replace("°", ""); }
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[25].Value))//转角分
                    { mxbdata[targetRow, 42] = (DG_MXB.Rows[i].Cells[25].Value.ToString()).Replace("′", ""); }
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[26].Value))//转角秒
                    { mxbdata[targetRow, 43] = (DG_MXB.Rows[i].Cells[26].Value.ToString()).Replace("″", ""); }

                    //2再处理第一行没数据但第二行有数据的，且数据不用特殊处理的
                    mxbdata[targetRow + 1, 6] = DG_MXB.Rows[i].Cells[8].Value;//档距
                    mxbdata[targetRow + 1, 7] = DG_MXB.Rows[i].Cells[9].Value;//参考线长
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[20].Value))
                    {
                        mxbdata[targetRow + 1, 12] = Convert.ToString(DG_MXB.Rows[i].Cells[20].Value)+ "/"+ Convert.ToString(DG_MXB.Rows[i].Cells[22].Value);
                    }

                    if (i == lastrowMXB - 1)
                    { mxbdata[targetRow + 1, 12] = "/"; }//最后一行代表档距m
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[39].Value) && Convert.ToString(DG_MXB.Rows[i].Cells[39].Value) == "不允许")
                    { mxbdata[targetRow + 1, 32] = DG_MXB.Rows[i].Cells[39].Value; }//导地线接头
                    mxbdata[targetRow + 1, 36] = DG_MXB.Rows[i].Cells[48].Value;//交叉跨越
                    if (i < lastrowMXB - 1)
                    { mxbdata[targetRow + 1, 40] = ProjPhase; }//总相数

                    //3再处理第一行没数据但第二行有数据的，且数据需要特殊处理的
                    if (i == 0)//如果是第一行数据，则直接赋值，如果是最后一行数据，则不赋值
                    {
                        mxbdata[targetRow + 1, 37] = weatherArea; //气象区
                        mxbdata[targetRow + 1, 38] = wire; //导线型号
                        mxbdata[targetRow + 1, 39] = Bwire; //地线型号
                        mxbdata[targetRow + 1, 44] = wiresafty; //导线安全系数
                        mxbdata[targetRow + 1, 45] = Bwiresafty; //地线安全系数
                    }
                    else
                    {
                        if (i < lastrowMXB - 1)
                        {
                            if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[14].Value) && Convert.ToString(DG_MXB.Rows[i].Cells[14].Value) != weatherArea)//气象区
                            {
                                mxbdata[targetRow + 1, 37] = DG_MXB.Rows[i].Cells[14].Value;
                                weatherArea = Convert.ToString(DG_MXB.Rows[i].Cells[14].Value);
                            }
                            else
                            { mxbdata[targetRow + 1, 37] = weatherArea; }

                            if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[15].Value) && Convert.ToString(DG_MXB.Rows[i].Cells[15].Value) != wire)//导线型号
                            {
                                mxbdata[targetRow + 1, 38] = DG_MXB.Rows[i].Cells[15].Value;
                                wire = Convert.ToString(DG_MXB.Rows[i].Cells[15].Value);
                            }
                            else
                            { mxbdata[targetRow + 1, 38] = wire; }

                            if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[16].Value) && Convert.ToString(DG_MXB.Rows[i].Cells[16].Value) != Bwire)//地线型号
                            {
                                mxbdata[targetRow + 1, 39] = DG_MXB.Rows[i].Cells[16].Value;
                                Bwire = Convert.ToString(DG_MXB.Rows[i].Cells[16].Value);
                            }
                            else
                            { mxbdata[targetRow + 1, 39] = Bwire; }

                            if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[49].Value) && Convert.ToString(DG_MXB.Rows[i].Cells[49].Value) != wiresafty)//导线安全系数
                            {
                                mxbdata[targetRow + 1, 44] = Convert.ToString(DG_MXB.Rows[i].Cells[49].Value);
                                wiresafty = Convert.ToString(DG_MXB.Rows[i].Cells[49].Value);
                            }
                            else
                            { mxbdata[targetRow + 1, 44] = wiresafty; }

                            if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[50].Value) && Convert.ToString(DG_MXB.Rows[i].Cells[50].Value) != Bwiresafty)//地线安全系数
                            {
                                mxbdata[targetRow + 1, 45] = DG_MXB.Rows[i].Cells[50].Value;
                                Bwiresafty = Convert.ToString(DG_MXB.Rows[i].Cells[50].Value);
                            }
                            else
                            { mxbdata[targetRow + 1, 45] = Bwiresafty; }
                        }
                    }
                    //4再处理两行都有数据的，且数据需要特殊处理的
                    mxbdata[targetRow, 15] = DG_MXB.Rows[i].Cells[29].Value;//导线金具串
                    mxbdata[targetRow + 1, 15] = DG_MXB.Rows[i].Cells[31].Value;//导线金具串

                    mxbdata[targetRow, 16] = DG_MXB.Rows[i].Cells[30].Value;//导线金具串数量
                    mxbdata[targetRow + 1, 16] = DG_MXB.Rows[i].Cells[32].Value;//导线金具串数量

                    mxbdata[targetRow, 46] = DG_MXB.Rows[i].Cells[46].Value;//后侧垂直档距
                    mxbdata[targetRow + 1, 46] = DG_MXB.Rows[i].Cells[47].Value;//前侧垂直档距

                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[18].Value))//如果是耐张塔
                    {
                        if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[29].Value))//后侧耐张串的绝缘子参数
                        {
                            mxbdata[targetRow, 17] = InsNzMaterial.Text;    //绝缘子材质
                            mxbdata[targetRow, 18] = InsNzType.Text;    //绝缘子型号
                            mxbdata[targetRow, 19] = InsNzNum.Text;    //绝缘子数量
                        }
                        if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[31].Value))//前侧耐张串的绝缘子参数
                        {
                            mxbdata[targetRow + 1, 17] = InsNzMaterial.Text;    //绝缘子材质
                            mxbdata[targetRow + 1, 18] = InsNzType.Text;    //绝缘子型号
                            mxbdata[targetRow + 1, 19] = InsNzNum.Text;    //绝缘子型号
                        }

                        if (TxYesno01.Text == "是")//第一种跳线串参数及其绝缘子参数
                        {
                            mxbdata[targetRow, 20] = TxType01.Text;    //跳线串型号
                            mxbdata[targetRow, 21] = TxNum01.Text;    //跳线串数量
                            mxbdata[targetRow, 22] = InsTxMaterial.Text;    //跳线绝缘子材质
                            mxbdata[targetRow, 23] = InsTxType.Text;    //跳线绝缘子型号
                            mxbdata[targetRow, 24] = InsTxNum.Text;    //跳线绝缘子型号

                            if (TxYesno02.Text == "是")//第二种跳线串参数及其绝缘子参数
                            {
                                mxbdata[targetRow + 1, 20] = TxType02.Text;    //跳线串型号
                                mxbdata[targetRow + 1, 21] = TxNum02.Text;    //跳线串数量
                                mxbdata[targetRow + 1, 22] = InsTxMaterial.Text;    //跳线绝缘子材质
                                mxbdata[targetRow + 1, 23] = InsTxType.Text;    //跳线绝缘子型号
                                mxbdata[targetRow + 1, 24] = InsTxNum.Text;    //跳线绝缘子型号
                            }
                        }
                        else//假如不填写，
                        {
                            mxbdata[targetRow, 20] = DG_MXB.Rows[i].Cells[33].Value;    //跳线串型号
                            mxbdata[targetRow, 21] = DG_MXB.Rows[i].Cells[34].Value;    //跳线串数量

                            if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[33].Value))//有跳线串才填写材质
                            {
                                mxbdata[targetRow, 22] = InsTxMaterial.Text;    //跳线绝缘子材质
                                mxbdata[targetRow, 23] = InsTxType.Text;    //跳线绝缘子型号
                                mxbdata[targetRow, 24] = InsTxNum.Text;    //跳线绝缘子型号
                            }
                        }
                    }
                    else//如果是直线塔
                    {
                        if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[29].Value))
                        {
                            mxbdata[targetRow, 17] = InsXcMaterial.Text;    //绝缘子材质                        
                            mxbdata[targetRow, 18] = InsXcType.Text;    //绝缘子型号
                            mxbdata[targetRow, 19] = InsXcNum.Text;    //绝缘子型号
                        }
                    }
                    mxbdata[targetRow, 25] = DG_MXB.Rows[i].Cells[35].Value;//地线金具串
                    mxbdata[targetRow + 1, 25] = DG_MXB.Rows[i].Cells[37].Value;//地线金具串

                    mxbdata[targetRow, 26] = DG_MXB.Rows[i].Cells[36].Value;//地线金具串数量
                    mxbdata[targetRow + 1, 26] = DG_MXB.Rows[i].Cells[38].Value;//地线金具串数量

                    double ham = 0;
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[8].Value))
                    { ham = Convert.ToDouble(DG_MXB.Rows[i].Cells[8].Value); }//导线防振锤

                    if (Convert.ToDouble(WireSpan01.Value) <= ham && ham < Convert.ToDouble(WireSpan02.Value))//
                    { mxbdata[targetRow + 1, 34] = "1*" + ProjPhase.Value; }
                    else
                    {
                        if (Convert.ToDouble(WireSpan02.Value) <= ham && ham < Convert.ToDouble(WireSpan03.Value))//
                        { mxbdata[targetRow + 1, 34] = "2*" + ProjPhase.Value; }
                        else
                        {
                            if (Convert.ToDouble(WireSpan03.Value) <= ham && ham < Convert.ToDouble(WireSpan04.Value))//
                            { mxbdata[targetRow + 1, 34] = "3*" + ProjPhase.Value; }
                            else
                            {
                                if (Convert.ToDouble(WireSpan04.Value) <= ham && ham < Convert.ToDouble(WireSpan05.Value))//
                                { mxbdata[targetRow + 1, 34] = "4*" + ProjPhase.Value; }
                                else
                                {
                                    if (ham >= Convert.ToDouble(WireSpan05.Value))//
                                    { mxbdata[targetRow + 1, 34] = "5*" + ProjPhase.Value; }
                                }
                            }
                        }
                    }
                    mxbdata[targetRow + 2, 34] = mxbdata[targetRow + 1, 34];
                    if (Convert.ToInt16(ProjGroundwire.Value) != 0)//地线防振锤
                    {
                        if (Convert.ToDouble(BWireSpan01.Value) <= ham && ham < Convert.ToDouble(BWireSpan02.Value))//
                        { mxbdata[targetRow + 1, 35] = "1*" + ProjGroundwire.Value; }
                        else
                        {
                            if (Convert.ToDouble(BWireSpan02.Value) <= ham && ham < Convert.ToDouble(BWireSpan03.Value))//
                            { mxbdata[targetRow + 1, 35] = "2*" + ProjGroundwire.Value; }
                            else
                            {
                                if (Convert.ToDouble(BWireSpan03.Value) <= ham && ham < Convert.ToDouble(BWireSpan04.Value))//
                                { mxbdata[targetRow + 1, 35] = "3*" + ProjGroundwire.Value; }
                                else
                                {
                                    if (Convert.ToDouble(BWireSpan04.Value) <= ham && ham < Convert.ToDouble(BWireSpan05.Value))//
                                    { mxbdata[targetRow + 1, 35] = "4*" + ProjGroundwire.Value; }
                                    else
                                    {
                                        if (ham >= Convert.ToDouble(BWireSpan05.Value))//
                                        { mxbdata[targetRow + 1, 35] = "5*" + ProjGroundwire.Value; }
                                    }
                                }
                            }
                        }
                        mxbdata[targetRow + 2, 35] = mxbdata[targetRow + 1, 35];

                        //5最后处理最复杂的，导线间隔棒
                        if (ProjSpacer.Text == "是" && i < lastrowMXB - 1)
                        {
                            double value = Convert.ToDouble(DG_MXB.Rows[i].Cells[8].Value);//档距
                            string cellValue = null;
                            // 1. 封装安全转换Int16的方法
                            Func<object, short?> SafeConvertToInt16 = (obj) =>
                            {
                                // 用 MathLibrary.IsNullOrEmpty 替换所有空判断
                                if (MathLibrary.IsNullOrEmpty(obj))
                                    return null; // 为空则返回null

                                return Convert.ToInt16(obj);
                            };
                            // 2. 循环处理区间（替代大量else if）
                            bool isMatched = false;                            
                            for (int col = 0; col <= 25; col++)// 遍历jgb的列（从0到25）
                            {
                                short? lower = col == 0 ? (short?)0 : SafeConvertToInt16(jgb[1, col - 1]);// 获取当前区间的上下限（先安全转换）
                                short? upper = SafeConvertToInt16(jgb[1, col]);                                
                                if (lower == null || upper == null)// 检查上下限是否有效（非null）
                                    break; // 后续列都是空的，直接跳出循环                                
                                if (value >= lower && value <= upper)// 判断当前value是否在[lower, upper]区间内
                                {
                                    if (col == 0)
                                    {
                                        cellValue = "";
                                    }
                                    else
                                    {
                                        // 检查jgb[0, col-1]是否为空
                                        if (jgb[0, col - 1] != null && jgb[0, col - 1] != DBNull.Value)
                                        {
                                            cellValue = $"{jgb[0, col - 1]}*{ProjPhase.Value}";
                                        }
                                        else
                                        {
                                            cellValue = "数据无效"; // 或其他默认值
                                        }
                                    }
                                    isMatched = true;
                                    break;
                                }
                            }
                            // 3. 处理未匹配/超出范围的情况
                            if (!isMatched)
                            {
                                cellValue = "线长超范围";
                            }
                            mxbdata[targetRow + 1, 33] = cellValue;
                        }
                    }
                }
                string sheetName = "本工程杆塔明细表中间成果";
                ExcelHelper.AddWorksheet(xlWorkSheets, 5, sheetName);
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets[sheetName];         

                // 1）第一段循环：合并 7,8,9,33,34... 列
                int[] targetColumns1 = { 7, 8, 9, 33, 34, 37, 38, 39, 40, 41, 45, 46 };
                for (int i = 0; i < lastrowMXB - 1; i++)
                {
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (lastrowMXB - 1)));
                    progressForm.Text = $"正在处理excel表格格式，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新
                    foreach (int col in targetColumns1)
                    {
                        ExcelHelper.MergeCells(xlWorkSheet, i * 2 + 3, col, 2, 1);
                    }
                }

                // 2）合并耐张段长度 & 代表档距
                int krow = 1;
                for (int i = 2; i <= lastrowMXB + 1; i++)
                {
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i - 2].Cells[19].Value))
                    {
                        if (i > 2)
                        {
                            mergeRange = xlWorkSheet.Cells[1, 13].Resize(2 * (i - krow), 1).Offset(2 * (krow - 1), 0);
                            mergeRange.Merge(Type.Missing);
                            ExcelHelper.ReleaseObject(mergeRange);
                        }
                        krow = i;
                    }
                }

                // 3）第三段大循环：批量合并
                int[] targetColumns0 = { 1, 2, 3, 4, 5, 6, 10, 11, 12, 14, 15, 31, 32, 42, 43, 44 };
                for (int i = 0; i < lastrowMXB; i++)
                {
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (lastrowMXB - 1)));
                    progressForm.Text = $"正在处理excel表格格式，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新
                    // 批量合并列
                    foreach (int col in targetColumns0)
                    {
                        ExcelHelper.MergeCells(xlWorkSheet, i * 2 + 2, col, 2, 1);
                    }
                    int targetRow = 2 * i;
                    bool isStraightTower = MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[18].Value);

                    // 直线塔：整串合并
                    if (isStraightTower)
                    {
                        for (int j = 16; j < 31; j++)
                        {
                            ExcelHelper.MergeCells(xlWorkSheet, targetRow + 2, j, 2, 1);
                        }
                    }
                    // 耐张塔 + 单跳线
                    else if (!(TxYesno01.Text == "是" && TxYesno02.Text == "是"))
                    {
                        for (int j = 21; j < 26; j++)
                        {
                            ExcelHelper.MergeCells(xlWorkSheet, targetRow + 2, j, 2, 1);
                        }
                    }
                }
                //表头和内容填入excel
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, GTMXBHeader.Count, GTMXBHeader.ToArray());//表头行
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, lastrowMXB * 2, col_GTMXBHeader, mxbdata);//二维数组批量导入
                      
                //为判断是否需要加装预绞丝护线条做准备
                tempRange = xlWorkSheet.Cells[1, 1].Resize(lastrowMXB * 2 + 1, col_GTMXBHeader);                
                object[,] mxbdata_1Based = (object[,])tempRange.Value;
                ExcelHelper.ReleaseObject(tempRange);
                PreformedArmorRod(xlWorkSheet, lastrowMXB * 2 + 1, mxbdata_1Based, set_span, set_lv, set_lv1, set_angle, set_spanR);
                
                GTMXBSet(xlWorkSheet, lastrowMXB);//设置GTMXB表格的格式 
                GTMXBPageSet(xlApp, xlWorkSheet, lastrowMXB);//设置GTMXB打印区域格式

                progressForm.Close();
                MessageBox.Show("已生成“本工程杆塔明细表中间成果”。\r\n1、总相数为批量设置值，如部分耐张段需调整请修改“本工程杆塔明细表中间成果”中(AO列)。\r\n2、绝缘子参数为批量设置值，如需调整请修改“本工程杆塔明细表中间成果”中(R~T、W~Y、AB~AD列)\r\n3、修改完毕后，请进入第2步扣除耐张串长后重新计算 完成最终生成！");
                Remark.Visible = true;
                Remark.Text = "注：总相数为批量设置值，如部分耐张段需调整请修改“本工程杆塔明细表中间成果”中(AO列)。\r\n2、绝缘子参数为批量设置值，如需调整请修改“本工程杆塔明细表中间成果”中(R~T、W~Y、AB~AD列)\r\n3、修改完毕后，请进入第2步扣除耐张串长后重新计算 完成最终生成！";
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
                    ExcelHelper.ReleaseObject(tempRange);
                    ExcelHelper.ReleaseObject(mergeRange);
                    ExcelHelper.ReleaseObject(xlWorkSheet);
                    ExcelHelper.ReleaseObject(xlWorkSheets);   // 你漏掉的，必须加

                    // 全部置空
                    tempRange = null;
                    mergeRange = null;
                    xlWorkSheet = null;
                    xlWorkSheets = null;
                    xlWorkBook = null;
                    xlApp = null;
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"释放COM出错：{ex.Message}");
                }
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        private void GTMXBPageSet(Excel.Application xlApp, Excel.Worksheet xlWorkSheet, int lastrowMXB)
        {
            Excel.PageSetup pageSetup = null;
            Excel.Window activeWindow = null;

            try
            {
                // 统一获取 PageSetup，避免重复调用产生COM对象
                pageSetup = xlWorkSheet.PageSetup;

                // 设置打印区域和页面方向
                pageSetup.PrintArea = "$A$1:$AK$" + (lastrowMXB * 2 + 1); // 设置打印区域
                pageSetup.PrintTitleRows = "$1:$1"; // 第一行重复打印标题行
                pageSetup.Orientation = Excel.XlPageOrientation.xlLandscape; // 横向
                pageSetup.PaperSize = Excel.XlPaperSize.xlPaperA3; // A3纸张
                pageSetup.CenterHorizontally = true; // 水平居中

                // 核心：关闭缩放，启用自动适应一页宽
                pageSetup.Zoom = false;
                pageSetup.FitToPagesWide = 1;   // ✅ 所有列缩放到一页（你要的效果）
                pageSetup.FitToPagesTall = false; // ✅ 行不限制，自动分页（不报错）

                // 页边距
                pageSetup.LeftMargin = xlApp.InchesToPoints(0.25);
                pageSetup.RightMargin = xlApp.InchesToPoints(0.25);
                pageSetup.TopMargin = xlApp.InchesToPoints(0.5);
                pageSetup.BottomMargin = xlApp.InchesToPoints(0.5);
                pageSetup.HeaderMargin = xlApp.InchesToPoints(0.3);
                pageSetup.FooterMargin = xlApp.InchesToPoints(0.3);

                // 视图设置
                activeWindow = xlWorkSheet.Application.ActiveWindow;
                activeWindow.View = Excel.XlWindowView.xlPageBreakPreview;
                activeWindow.Zoom = 75;

                // 页码（修正了多余拼接，标准写法）
                int offset = Convert.ToInt16(ProjPage.Value);
                pageSetup.RightHeader = ProjName.Text + $"  杆塔明细表    第&[PAGE]+{offset}页(共&[TOTALPAGES]+{offset}页)";

                pageSetup.LeftFooter = "";
                pageSetup.CenterFooter = "";
                pageSetup.RightFooter = "";
            }
            finally
            {
                if (activeWindow != null)
                {
                    Marshal.ReleaseComObject(activeWindow);
                }
                if (pageSetup != null)
                {
                    Marshal.ReleaseComObject(pageSetup);
                }
            }
        }

        private static void GTMXBSet(Excel.Worksheet xlWorkSheet, int lastrowMXB)
        {
            ExcelHelper.SetRowHeight(xlWorkSheet, "1:1", 45);//第1行行高
            ExcelHelper.SetRangeFontSize(xlWorkSheet, 2, 37, (lastrowMXB * 2 + 1), 1, 7);// 交叉跨越列字体调小第2行第37列单元格之后的(lastrowMXB * 2 + 1)行1列，设置字体大小8
            ExcelHelper.SetWrapText(xlWorkSheet, "1:1", true);//// 第1行自动换行
            ExcelHelper.SetWrapText(xlWorkSheet, "AK:AK", true);// 交叉跨越列自动换行
            // 所有列宽按照6搞，除了下面的
            ExcelHelper.SetColumnWidth(xlWorkSheet, "A:AJ", 6);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "B:B", 8);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "D:D", 15);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "M:M", 8);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "N:N", 10);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "P:P", 24);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "S:S", 20);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "U:U", 20);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "X:X", 20);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "Z:Z", 20);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "AK:AK", 22);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "AL:AT", 15);//设置列宽
            ExcelHelper.SetColumnWidth(xlWorkSheet, "AV:AV", 12);//设置列宽                
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "A:AJ", Excel.XlHAlign.xlHAlignCenter);// A:AJ水平居中
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "AL:AU", Excel.XlHAlign.xlHAlignCenter);//水平居中// AL:AU水平居中
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 1, "程序:\n导线悬垂串需要加装预绞丝护线条的塔号已标注灰色");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 31, "程序:\n如需加装重锤片，仅需填写每个悬垂串加装的重锤片数量，程序会自动计算全塔重锤片数量");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 32, "程序:\n如需加装重锤片，仅需填写每个跳线串加装的重锤片数量，程序会自动计算全塔重锤片数量");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 32, "程序:\n如需加装导线间隔棒，格式必须为“数量*相数”，且数量和相数不能颠倒");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 35, "程序:\n如需加装防振锤，格式必须为“数量*导线根数”，且数量和导线根数不能颠倒");
            ExcelHelper.AddCellComment(xlWorkSheet, 1, 36, "程序:\n如需加装防振锤，格式必须为“数量*地线根数”，且数量和地线根数不能颠倒");

            // 绝缘子底色改为浅绿色
            ExcelHelper.SetRangeBackColor(xlWorkSheet, $"R:T", Color.LightGreen);
            ExcelHelper.SetRangeBackColor(xlWorkSheet, $"W:Y", Color.LightGreen);
            ExcelHelper.SetRangeBackColor(xlWorkSheet, $"AB:AD", Color.LightGreen);
            ExcelHelper.SetRangeBackColor(xlWorkSheet, $"1:1", Color.Yellow);//表头行黄色
            ExcelHelper.SetBordersLine(xlWorkSheet, $"A1:AU{lastrowMXB * 2 + 1}", Excel.XlLineStyle.xlContinuous);// 设置边框
            // 绝缘子材质数据验证（R列\W列\AB列）
            ExcelHelper.SetRangeValidation(xlWorkSheet, $"R2:R{lastrowMXB * 2 + 1}", new List<string> { "复合", "瓷", "玻璃" });
            ExcelHelper.SetRangeValidation(xlWorkSheet, $"W2:W{lastrowMXB * 2 + 1}", new List<string> { "复合", "瓷", "玻璃" });
            ExcelHelper.SetRangeValidation(xlWorkSheet, $"AB2:AB{lastrowMXB * 2 + 1}", new List<string> { "复合", "瓷", "玻璃" });
        }

        /// <summary>
        /// 第2步扣除耐张串长完成杆塔明细表,已做COM 资源释放修改
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>

        private void 第2步扣除耐张串长完成杆塔明细表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            secondGTMXB();
        }
        private void GTMXB_02_Click(object sender, EventArgs e)
        {
            secondGTMXB();
        }
        private void secondGTMXB()
        {
            set_span = Convert.ToDouble(Span.Value);//公共变量，档距
            set_lv = Convert.ToDouble(LV.Value);//公共变量，垂直档距
            set_lv1 = Convert.ToDouble(LV1.Value);//公共变量，单侧垂直档距
            set_angle = Convert.ToDouble(HightDfferenceAng.Value);//公共变量，高差角度
            set_spanR = Convert.ToDouble(spanRatio.Value);//公共变量，档距比
            string sheetName = "本工程杆塔明细表中间成果";

            // 1. 先弹出确认提示框（有确定/取消按钮）
            DialogResult confirmResult = MessageBox.Show(
                $"本操作不依赖界面上的任何参数，仅需导入包含【{sheetName}】的excel表。\r\n请注意，【{sheetName}】表最后一个塔下方所有行不允许写入内容！\r\n请确保导线耐张串型号、绝缘子型号为数据库标准型号！",
                "导入确认",
                MessageBoxButtons.OKCancel,
                MessageBoxIcon.Warning);

            // 点击取消或关闭提示框，直接终止流程
            if (confirmResult != DialogResult.OK)
            {
                label1.Text = "取消导入";
                return;
            }

            // 2. 确认后，才初始化并显示文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Excel files (*.xls,*.xlsx,*.xlsm)|*.xls;*.xlsx;*.xlsm",
                Title = $"请选择“{sheetName}” excel文件",
                FilterIndex = 1,
                DefaultExt = "xlsx",
                Multiselect = false,
                RestoreDirectory = true, // 记住上次选择的目录
                CheckFileExists = true,  // 检查文件是否存在
                CheckPathExists = true   // 检查路径是否存在
            };
            ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
            progressForm.Show();
            progressForm.Text = $"请稍等，正在检查表格格式……";
            // 3. 显示文件选择对话框：点击取消/×，直接终止
            if (openFileDialog.ShowDialog() != DialogResult.OK)
            {
                label1.Text = "未选择任何文件";
                progressForm.Close(); // 优化：提前关闭进度条
                return;
            }

            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;            
            Excel.Sheets xlWorkSheets = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Worksheet MidGTMXB = null;
            Excel.Worksheet GTMXBsheet = null;

            string excelFilePath = openFileDialog.FileName;// 获取选中的文件路径
            try
            {
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Exce1，可能没有安装Excel或者安装不正确。");
                    progressForm.Close();
                    return;
                }
                xlApp.Visible = false; // ☆☆☆检查阶段隐藏Excel，最后再显示
                xlApp.DisplayAlerts = false; // ☆☆☆关闭Excel提示框，减少交互

                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                xlWorkSheets = xlWorkBook.Sheets;

                bool judgement01 = false;//作为是否有“本工程杆塔明细表中间成果”的判断
                bool judgement02 = false;//作为是否有“本工程杆塔明细表”的判断
                try
                {
                    // 直接查找工作表，不存在则抛异常，比循环快10倍+
                    MidGTMXB = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;
                    judgement01 = true;
                }
                catch { judgement01 = false; }

                try
                {
                    Excel.Worksheet tempSheet = xlWorkBook.Sheets["本工程杆塔明细表"] as Excel.Worksheet;
                    judgement02 = true;
                    ExcelHelper.ReleaseObject(tempSheet); // 释放临时对象
                }
                catch { judgement02 = false; }

                // 完全保留你原有的弹窗提醒+终止逻辑，一行不改
                if (judgement01 == false)
                {
                    MessageBox.Show($"表里缺少名为“{sheetName}”的工作表，本操作终止");
                    progressForm.Close();
                    xlApp.Visible = true;
                    return;
                }
                if (judgement02 == true)
                {
                    MessageBox.Show("表里已有“本工程杆塔明细表”的工作表，本操作终止");
                    progressForm.Close();
                    xlApp.Visible = true;
                    return;
                }

                //1、Excel表的格式校验，各列是不是对

                object[,] arrMXB;
                int rowMXB = 0;//导入了多少行数据 
                (arrMXB, rowMXB) = ExcelHelper.LoadExcelData(excelFilePath, sheetName, col_GTMXBHeader);//将excel表中工程数据，导入二维数组ProjArr中
                string[] arr = GTMXBHeader.ToArray();
                bool jud_TableHead = false;
                for (int i = 1; i <= col_GTMXBHeader; i++)
                {
                    string cellText = Convert.ToString(arrMXB[1, i]).Trim();
                    if (!cellText.Contains(arr[i - 1]))
                    {
                        jud_TableHead = true;
                        ExcelHelper.SetCellBackColor(MidGTMXB, i, 16, Color.Red);                        
                        continue;
                    }
                }
                if (jud_TableHead == true)
                {
                    MessageBox.Show(sheetName + "中的表头行与 安徽院通用版本 表头行不一致（列数、表头行文字均不允许修改），请检查！");
                    progressForm.Close();
                    xlApp.Visible = true;
                    return;
                }

                //2、数据校验，包括： 1、导线金具串型（只校验耐张串）2、参考线长。3、绝缘子型号4、每肢片数5、总相数
               
                if (rowMXB <= 3)//最少要有两个塔才做计算，行数小于等于3，说明表里没有数据或只有一行数据，则终止操作
                {
                    MessageBox.Show($"“{sheetName}”工作表为空或只有一行数据，本操作终止");
                    progressForm.Close();
                    xlApp.Visible = true;
                    return;
                }
                object[] ARR1 = ArrayHelper.GetDistinctColumnARR(16, arrMXB);//获取第16列所有不重复的值,注意这里二维数组是从1开始编号的
                object[] ARR2 = DataGridViewHelper.FilterNonDatabaseElements(ARR1, Global.SQLConnectionString, "insulator_string", "Model");//过滤出数据库中不存在的值

                object[,] ARR3 = GetDistinctTwoColumnsARR(18, 19, arrMXB);//获取第18+19列所有不重复的值,注意这里二维数组是从1开始编号的
                string[] columnNames = { "Material", "Model" };
                object[,] ARR4 = FilterNonDatabaseElements2V(ARR3, Global.SQLConnectionString, "insulator", columnNames);//过滤出数据库中不存在的值

                bool jud_H = false;//作为H列是否为数字的判断
                bool jud_T = false;//作为T列是否为数字的判断
                bool jud_AO = false;//作为AO列是否为数字的判断
                bool jud_P = false;//作为P列在数据库中是否有该串的判断
                bool jud_R = false;//作为R列是否有这个串的判断
                bool jud_S = false;//作为S列是否有这个串的判断

                int FirstNzTowerRow = 0;//判断第一个耐张塔
                for (int i = 3; i <= rowMXB; i++)//先判断是不是有耐张塔，如果没有耐张塔直接退出程序。
                {
                    object cellValue = arrMXB[i, 13];
                    if (cellValue != null && cellValue.ToString() != "")
                    {
                        FirstNzTowerRow = i;
                        break;
                    }
                }
                if (FirstNzTowerRow == 0)
                {
                    MessageBox.Show($"“{sheetName}”工作表中没有耐张塔，不需要进行本操作");
                    progressForm.Close();
                    xlApp.Visible = true;
                    return;
                }

                for (int i = 3; i <= rowMXB; i++)//必须得到最后一行rowMXB，因为我要根据第13列的"/"来确定其是耐张塔，从而判断其上一行为耐张串
                {
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (rowMXB)));
                    progressForm.Text = $"正在检查数据内容，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新

                    object cellValue = arrMXB[i, 13];
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    //说明第i-1行是耐张串，要判断其第i-1行和第i行的金具串是不是为数据库中已有的串，对应该金具串的绝缘子是不是为数据库有的绝缘子，对应该串的单联绝缘子片数是不是存在。
                    {
                        if (i == 3)//如果第一个塔就是耐张塔(通常都是如此，但也不排除明细表从直线塔开始的特殊情况)，其后侧允许没有耐张串，即便有串，由于不参与计算，不需要管它的正确性
                        {
                            for (int j = 0; j < ARR2.Length; j++)//必须从0开始循环，因为是表头行，可保证循环必然运行至少一次，这样重新校验的时候能保证运行一次使红色的单元格变回白色
                            {
                                if (Convert.ToString(arrMXB[i, 16]) != Convert.ToString(ARR2[j]))
                                { ExcelHelper.SetCellBackColor(MidGTMXB, i, 16, Color.LightGreen); }//表格底色改为绿色
                                else
                                {
                                    ExcelHelper.SetCellBackColor(MidGTMXB, i, 16, Color.Red);//表格底色改为红色
                                    jud_P = true;
                                    break;
                                }
                            }

                            for (int j = 0; j < ARR4.Length / 2; j++)//必须从0开始循环，因为是表头行，可保证循环必然运行至少一次，这样重新校验的时候能保证运行一次使红色的单元格变回白色
                            {
                                if ((Convert.ToString(arrMXB[i, 18]) + Convert.ToString(arrMXB[i, 19])) != (Convert.ToString(ARR4[j, 0]) + Convert.ToString(ARR4[j, 1])))
                                { ExcelHelper.SetCellBackColor(MidGTMXB, i, 19, Color.White); }//表格底色改为白色
                                else
                                {
                                    ExcelHelper.SetCellBackColor(MidGTMXB, i, 19, Color.Red);//表格底色改为红色
                                    jud_S = true;
                                    break;
                                }
                            }
                            object cellValue01 = arrMXB[i, 18];//R列,绝缘子类型，如果不是瓷、复合、玻璃（为空已包含在内）
                            if (Convert.ToString(cellValue01) != "瓷" && Convert.ToString(cellValue01) != "玻璃" && Convert.ToString(cellValue01) != "复合")
                            {
                                ExcelHelper.SetCellBackColor(MidGTMXB, i, 18, Color.Red);
                                jud_R = true;
                            }
                            else
                            { ExcelHelper.SetCellBackColor(MidGTMXB, i, 18, Color.White); }

                            object cellValue02 = arrMXB[i, 20];//T列,每肢片数，如果不是数字（为空已包含在内）
                            if (MathLibrary.IsNullOrEmpty(cellValue02) || !TowerLoad.IsNumeric(Convert.ToString(cellValue02)))//最后一行没有数字也是对的
                            {
                                ExcelHelper.SetCellBackColor(MidGTMXB, i, 20, Color.Red);
                                jud_T = true;
                            }
                            else
                            { ExcelHelper.SetCellBackColor(MidGTMXB, i, 20, Color.White); }
                        }
                        else if (i == rowMXB)//如果最后一个塔是耐张塔，其前侧允许没有耐张串，即便有串，由于不参与计算，不需要管它的正确性
                        {
                            for (int j = 0; j < ARR2.Length; j++)//必须从0开始循环，因为是表头行，可保证
                            {
                                if (Convert.ToString(arrMXB[i - 1, 16]) != Convert.ToString(ARR2[j]))
                                { ExcelHelper.SetCellBackColor(MidGTMXB, (i - 1), 16, Color.LightGreen); }//表格底色改为
                                else
                                {
                                    ExcelHelper.SetCellBackColor(MidGTMXB, (i - 1), 16, Color.Red);//表格底色改为
                                    jud_P = true;
                                    break;
                                }
                            }
                            for (int j = 0; j < ARR4.Length / 2; j++)//必须从0开始循环，因为是表头行
                            {
                                if ((Convert.ToString(arrMXB[i - 1, 18]) + Convert.ToString(arrMXB[i - 1, 19])) !=
                                    (Convert.ToString(ARR4[j, 0]) + Convert.ToString(ARR4[j, 1])))
                                { ExcelHelper.SetCellBackColor(MidGTMXB, (i - 1), 19, Color.White); }//表格底色改为
                                else
                                {
                                    ExcelHelper.SetCellBackColor(MidGTMXB, (i - 1), 19, Color.Red);//表格底色改为
                                    jud_S = true;
                                    break;
                                }
                            }
                            object cellValue01 = arrMXB[(i - 1), 18];//R列,绝缘子类型，如果不是瓷、复合、玻璃（为空已包含在内）
                            if (Convert.ToString(cellValue01) != "瓷" && Convert.ToString(cellValue01) != "玻璃" && Convert.ToString(cellValue01) != "复合")
                            {
                                ExcelHelper.SetCellBackColor(MidGTMXB, (i - 1), 18, Color.Red);
                                jud_R = true;
                            }
                            else
                            { ExcelHelper.SetCellBackColor(MidGTMXB, (i - 1), 18, Color.White); }

                            object cellValue02 = arrMXB[(i - 1), 20];//T列,每肢片数，如果不是数字（为空已包含在内）
                            if ((MathLibrary.IsNullOrEmpty(cellValue02) || !TowerLoad.IsNumeric(Convert.ToString(cellValue02))))//最后一行没有数字也是对的
                            {
                                ExcelHelper.SetCellBackColor(MidGTMXB, (i - 1), 20, Color.Red);
                                jud_T = true;
                            }
                            else
                            { ExcelHelper.SetCellBackColor(MidGTMXB, (i - 1), 20, Color.White); }

                        }
                        else//既不是第一基塔，也是不是最后一基塔，则中间的耐张塔前后都必须有耐张串
                        {
                            for(int k=0; k<=1;k++)
                            { 
                                for (int j = 0; j < ARR2.Length; j++)//必须从0开始循环，因为是表头行，可保证循环必然运行至少一次，这样重新校验的时候能保证运行一次使红色的单元格变回白色
                                {
                                    if (Convert.ToString(arrMXB[i - k, 16]) != Convert.ToString(ARR2[j]))
                                    {
                                        ExcelHelper.SetCellBackColor(MidGTMXB, (i - k), 16, Color.LightGreen);//表格底色改为白色
                                    }
                                    else
                                    {
                                        ExcelHelper.SetCellBackColor(MidGTMXB, (i - k), 16, Color.Red);//表格底色改为红色
                                        jud_P = true;
                                        break;
                                    }
                                }

                                for (int j = 0; j < ARR4.Length / 2; j++)//必须从0开始循环，因为是表头行，可保证循环必然运行至少一次，这样重新校验的时候能保证运行一次使红色的单元格变回白色
                                {

                                    if ((Convert.ToString(arrMXB[i - k, 18]) + Convert.ToString(arrMXB[i - k, 19])) != (Convert.ToString(ARR4[j, 0]) + Convert.ToString(ARR4[j, 1])))
                                    {
                                        ExcelHelper.SetCellBackColor(MidGTMXB, (i - k), 19, Color.White);//表格底色改为白色
                                    }
                                    else
                                    {
                                        ExcelHelper.SetCellBackColor(MidGTMXB, (i - k), 19, Color.Red); //表格底色改为红色
                                        jud_S = true;
                                        break;
                                    }
                                }

                                object cellValue01 = arrMXB[i - k, 20];//T列,每肢片数，如果不是数字（为空已包含在内）
                                if ((MathLibrary.IsNullOrEmpty(cellValue01) || !TowerLoad.IsNumeric(Convert.ToString(cellValue01))))//最后一行没有数字也是对的
                                {
                                    ExcelHelper.SetCellBackColor(MidGTMXB, i - k, 20, Color.Red);
                                    jud_T = true;
                                }
                                else
                                { ExcelHelper.SetCellBackColor(MidGTMXB, i - k, 20, Color.White); }

                                object cellValue02 = arrMXB[i - k, 20];//T列,每肢片数，如果不是数字（为空已包含在内）
                                if (MathLibrary.IsNullOrEmpty(cellValue02) || !TowerLoad.IsNumeric(Convert.ToString(cellValue02)))
                                {
                                    ExcelHelper.SetCellBackColor(MidGTMXB, (i - k), 20, Color.Red);
                                    jud_T = true;
                                }
                                else
                                { ExcelHelper.SetCellBackColor(MidGTMXB, (i - k), 20, Color.White); }
                            }
                        }
                    }
                }
                
                for (int i = 3; i < rowMXB; i += 2)
                {
                    object cellValue = arrMXB[i, 8];//H列,参考线长m，如果不是数字（为空已包含在内）
                    string cellText = Convert.ToString(cellValue);
                    if (TowerLoad.IsNumeric(cellText))
                    {
                        // 如果是数字，尝试转换为数值类型并判断是否为正数
                        if (double.TryParse(cellText, out double numValue) && numValue > 0)
                        {
                            ExcelHelper.SetCellBackColor(MidGTMXB, i, 8, Color.White); // 是数字且为正数 - 标白色
                        }
                        else
                        {
                            ExcelHelper.SetCellBackColor(MidGTMXB, i, 8, Color.Red);// 是数字但不是正数（0或负数） - 标红色
                            jud_H = true;
                        }
                    }
                    else
                    {
                        ExcelHelper.SetCellBackColor(MidGTMXB, i, 8, Color.Red);
                        jud_H = true;
                    }

                    cellValue = arrMXB[i, 41];//AO列,总相数，如果不是数字（为空已包含在内）
                    cellText = Convert.ToString(cellValue);
                    if (TowerLoad.IsNumeric(cellText))
                    {
                        // 如果是数字，尝试转换为数值类型并判断是否为正数
                        if (double.TryParse(cellText, out double numValue) && numValue > 0)
                        {
                            ExcelHelper.SetCellBackColor(MidGTMXB, i, 41, Color.White); // 是数字且为正数 - 标白色
                        }
                        else
                        {
                            ExcelHelper.SetCellBackColor(MidGTMXB, i, 41, Color.Red);// 是数字但不是正数（0或负数） - 标红色
                            jud_H = true;
                        }
                    }
                    else
                    {
                        ExcelHelper.SetCellBackColor(MidGTMXB, i, 41, Color.Red);
                        jud_AO = true;
                    }
                }

                if (jud_H == true)
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 8, Color.Red); } // 设置背景颜色为红色                    
                else
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 8, Color.Yellow); }  // 设置背景颜色为黄色

                if (jud_P == true)
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 16, Color.Red); } // 设置背景颜色为红色                    
                else
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 16, Color.Yellow); }  // 设置背景颜色为黄色

                if (jud_R == true)
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 18, Color.Red); } // 设置背景颜色为红色                    
                else
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 18, Color.Yellow); }  // 设置背景颜色为黄色

                if (jud_S == true)
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 19, Color.Red); } // 设置背景颜色为红色                    
                else
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 19, Color.Yellow); }  // 设置背景颜色为黄色

                if (jud_T == true)
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 20, Color.Red); } // 设置背景颜色为红色                    
                else
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 20, Color.Yellow); }  // 设置背景颜色为黄色

                if (jud_AO == true)
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 41, Color.Red); } // 设置背景颜色为红色                    
                else
                { ExcelHelper.SetCellBackColor(MidGTMXB, 1, 41, Color.Yellow); }  // 设置背景颜色为黄色

                if (jud_H || jud_P || jud_S || jud_T || jud_AO)//只要有错误就显示excel并跳出工作
                {
                    progressForm.Close();
                    MessageBox.Show("未成功生成，请对【本工程杆塔明细表中间成果】的如下问题重点检查：\r\nH列、P列、R列、S列、T列、AO列如有涂红部分则数据不正确\r\nH列、T列、AO列必须有数字\r\nP列必须为数据库中包含的金具串\r\nR列只能是瓷、复合、玻璃\r\nS列必须为数据库中包含的绝缘子型号\r\n请修改后重新导入！");
                    progressForm.Close();
                    xlApp.Visible = true;
                    return;
                }
                //开始进行excel表的处理
                for (int i = 3; i < rowMXB - 1; i += 2)
                {
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (rowMXB - 1)));
                    progressForm.Text = $"正在生成杆塔明细表，请稍等...已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新

                    if (MathLibrary.IsNullOrEmpty(Convert.ToString(arrMXB[i, 13]))
                        && MathLibrary.IsNullOrEmpty(Convert.ToString(arrMXB[i + 2, 13])))
                    { arrMXB[i, 9] = arrMXB[i, 8]; }

                    if (!MathLibrary.IsNullOrEmpty(Convert.ToString(arrMXB[i, 13]))
                        && MathLibrary.IsNullOrEmpty(Convert.ToString(arrMXB[i + 2, 13])))
                    {
                        short num20_1 = arrMXB[i, 20] != null ? Convert.ToInt16(arrMXB[i, 20]) : (short)0;// 安全转换数值
                        // 确保所有参数不为null
                        string param16_1 = Convert.ToString(arrMXB[i, 16]) ?? "";
                        string param18_1 = Convert.ToString(arrMXB[i, 18]) ?? "";
                        string param19_1 = Convert.ToString(arrMXB[i, 19]) ?? "";
                        double length01 = new StrPara().StrLength(param16_1, param18_1, param19_1, num20_1);
                        if (Convert.ToDouble(arrMXB[i, 8]) <= length01)//不排除选择错误，选的绝缘子过多，导致长度超出整个线长
                        {
                            MessageBox.Show("“杆塔明细表中间成果”第" + i + "行数据不正确\r\n耐张金具串长度超出了所在档的线长，请修改后重新计算！");
                            xlApp.Visible = true;
                            return;
                        }
                        else
                            arrMXB[i, 9] = Convert.ToDouble(arrMXB[i, 8]) - length01;
                    }
                    if (MathLibrary.IsNullOrEmpty(arrMXB[i, 13]) && !MathLibrary.IsNullOrEmpty(arrMXB[i + 2, 13]))
                    {
                        short num20_2 = arrMXB[i + 1, 20] != null ? Convert.ToInt16(arrMXB[i + 1, 20]) : (short)0;// 安全转换数值
                        // 确保所有参数不为null
                        string param16_2 = Convert.ToString(arrMXB[i + 1, 16]) ?? "";
                        string param18_2 = Convert.ToString(arrMXB[i + 1, 18]) ?? "";
                        string param19_2 = Convert.ToString(arrMXB[i + 1, 19]) ?? "";
                        double length02 = new StrPara().StrLength(param16_2, param18_2, param19_2, num20_2);
                        if (Convert.ToDouble(arrMXB[i, 8]) <= length02)//不排除选择错误，选的绝缘子过多，导致长度超出整个线长
                        {
                            MessageBox.Show("“杆塔明细表中间成果”第" + i + "行数据不正确\r\n耐张金具串长度超出了所在档的线长，请修改后重新计算！");
                            xlApp.Visible = true;
                            return;
                        }
                        else
                            arrMXB[i, 9] = Convert.ToDouble(arrMXB[i, 8]) - length02;
                    }
                    if (!MathLibrary.IsNullOrEmpty(arrMXB[i, 13]) && !MathLibrary.IsNullOrEmpty(arrMXB[i + 2, 13]))
                    {
                        short num20_1 = arrMXB[i, 20] != null ? Convert.ToInt16(arrMXB[i, 20]) : (short)0;// 安全转换数值
                        // 确保所有参数不为null
                        string param16_1 = Convert.ToString(arrMXB[i, 16]) ?? "";
                        string param18_1 = Convert.ToString(arrMXB[i, 18]) ?? "";
                        string param19_1 = Convert.ToString(arrMXB[i, 19]) ?? "";
                        double length01 = new StrPara().StrLength(param16_1, param18_1, param19_1, num20_1);
                        short num20_2 = arrMXB[i + 1, 20] != null ? Convert.ToInt16(arrMXB[i + 1, 20]) : (short)0;// 安全转换数值
                        // 确保所有参数不为null
                        string param16_2 = Convert.ToString(arrMXB[i + 1, 16]) ?? "";
                        string param18_2 = Convert.ToString(arrMXB[i + 1, 18]) ?? "";
                        string param19_2 = Convert.ToString(arrMXB[i + 1, 19]) ?? "";
                        double length02 = new StrPara().StrLength(param16_2, param18_2, param19_2, num20_2);
                        if (Convert.ToDouble(arrMXB[i, 8]) <= length01 + length02)//不排除选择错误，选的绝缘子过多，导致长度超出整个线长
                        {
                            MessageBox.Show("“杆塔明细表中间成果”第" + i + "行数据不正确\r\n两端耐张金具串长度之和超出了所在档的线长，请修改后重新计算！");
                            xlApp.Visible = true;
                            return;
                        }
                        else
                            arrMXB[i, 9] = Convert.ToDouble(arrMXB[i, 8]) - length01 - length02;
                    }
                }
                object[,] jgb = DataGridViewHelper.PutOutArr(SpacerPara, 26);//间隔棒表导出二维数组

                for (int i = 3; i < rowMXB; i += 2)
                {
                    double ham = 0;
                    if (!MathLibrary.IsNullOrEmpty(arrMXB[i, 8]))
                    { ham = Convert.ToDouble(arrMXB[i, 8]); }//导线防振锤

                    if (Convert.ToDouble(WireSpan01.Value) <= ham && ham < Convert.ToDouble(WireSpan02.Value))//
                    { arrMXB[i, 35] = "1*" + ProjPhase.Value; }
                    else
                    {
                        if (Convert.ToDouble(WireSpan02.Value) <= ham && ham < Convert.ToDouble(WireSpan03.Value))//
                        { arrMXB[i, 35] = "2*" + ProjPhase.Value; }
                        else
                        {
                            if (Convert.ToDouble(WireSpan03.Value) <= ham && ham < Convert.ToDouble(WireSpan04.Value))//
                            { arrMXB[i, 35] = "3*" + ProjPhase.Value; }
                            else
                            {
                                if (Convert.ToDouble(WireSpan04.Value) <= ham && ham < Convert.ToDouble(WireSpan05.Value))//
                                { arrMXB[i, 35] = "4*" + ProjPhase.Value; }
                                else
                                {
                                    if (ham >= Convert.ToDouble(WireSpan05.Value))//
                                    { arrMXB[i, 35] = "5*" + ProjPhase.Value; }
                                }
                            }
                        }
                    }
                    arrMXB[i + 1, 35] = arrMXB[i, 35];

                    if (Convert.ToInt16(ProjGroundwire.Value) != 0)//地线防振锤
                    {
                        if (Convert.ToDouble(BWireSpan01.Value) <= ham && ham < Convert.ToDouble(BWireSpan02.Value))//
                        { arrMXB[i, 36] = "1*" + ProjGroundwire.Value; }
                        else
                        {
                            if (Convert.ToDouble(BWireSpan02.Value) <= ham && ham < Convert.ToDouble(BWireSpan03.Value))//
                            { arrMXB[i, 36] = "2*" + ProjGroundwire.Value; }
                            else
                            {
                                if (Convert.ToDouble(BWireSpan03.Value) <= ham && ham < Convert.ToDouble(BWireSpan04.Value))//
                                { arrMXB[i, 36] = "3*" + ProjGroundwire.Value; }
                                else
                                {
                                    if (Convert.ToDouble(BWireSpan04.Value) <= ham && ham < Convert.ToDouble(BWireSpan05.Value))//
                                    { arrMXB[i, 36] = "4*" + ProjGroundwire.Value; }
                                    else
                                    {
                                        if (ham >= Convert.ToDouble(BWireSpan05.Value))//
                                        { arrMXB[i, 36] = "5*" + ProjGroundwire.Value; }
                                    }
                                }
                            }
                        }
                    }
                    arrMXB[i + 1, 36] = arrMXB[i, 36];

                    //5最后处理最复杂的，导线间隔棒
                    if (ProjSpacer.Text == "是")
                    {
                        double value = Convert.ToDouble(arrMXB[i, 9]);//档距
                        string cellValue = null;
                        // 1. 封装安全转换Int16的方法
                        Func<object, short?> SafeConvertToInt16 = (obj) =>
                        {
                            // 安全判断空值（用你已有的工具类）
                            if (MathLibrary.IsNullOrEmpty(obj))
                                return null;                            
                            return Convert.ToInt16(obj);// 不为空才转换
                        };
                        // 2. 循环处理区间（替代大量else if）
                        bool isMatched = false;
                        // 遍历jgb的列（从0到25）
                        for (int col = 0; col <= 25; col++)
                        {
                            // 获取当前区间的上下限（先安全转换）
                            short? lower = col == 0 ? (short?)0 : SafeConvertToInt16(jgb[1, col - 1]);
                            short? upper = SafeConvertToInt16(jgb[1, col]);

                            // 检查上下限是否有效（非null）
                            if (lower == null || upper == null)
                                break; // 后续列都是空的，直接跳出循环

                            // 判断当前value是否在[lower, upper]区间内
                            if (value >= lower && value <= upper)
                            {
                                if (col == 0)
                                {
                                    cellValue = "";
                                }
                                else
                                {
                                    // 检查jgb[0, col-1]是否为空
                                    if (jgb[0, col - 1] != null && jgb[0, col - 1] != DBNull.Value)
                                    {
                                        cellValue = $"{jgb[0, col - 1]}*{arrMXB[i, 41]}";
                                    }
                                    else
                                    {
                                        cellValue = "数据无效"; // 或其他默认值
                                    }
                                }
                                isMatched = true;
                                break;
                            }
                        }

                        // 3. 处理未匹配/超出范围的情况
                        if (!isMatched)
                        {
                            cellValue = "线长超范围";
                        }
                        arrMXB[i, 34] = cellValue;
                    }
                }

                PreformedArmorRod(MidGTMXB, rowMXB, arrMXB, set_span, set_lv, set_lv1, set_angle, set_spanR);

                // 3. 获取刚复制的新工作表（复制后新表会成为最后一个工作表）
                MidGTMXB.Copy(After: xlWorkBook.Sheets[xlWorkBook.Sheets.Count]);
                try
                {
                    GTMXBsheet = xlWorkBook.Sheets[xlWorkBook.Sheets.Count] as Excel.Worksheet;
                    // 4. 给新工作表重命名
                    GTMXBsheet.Name = "本工程杆塔明细表";
                    // 改用封装方法赋值，自动释放Range
                    ExcelHelper.SetRangeValue(GTMXBsheet, 1, 1, rowMXB, col_GTMXBHeader, arrMXB);
                }
                finally
                {
                    // 释放新工作表对象
                    ExcelHelper.ReleaseObject(GTMXBsheet);
                }

                progressForm.Close();
                MessageBox.Show("已完成“本工程杆塔明细表”\r\n导线悬垂串需要加装预绞丝护线条的塔位已标注灰色\r\n请根据工程具体情况手动修改");
                xlApp.DisplayAlerts = true;
                xlApp.Visible = true;
            }
            catch (Exception ex)
            {
                // 输出错误信息
                Console.WriteLine("Error: " + ex.Message);
                CustomMessageBox.Show($"操作失败：{ex.Message}\r\n详细信息：{ex.StackTrace}", "错误提示", 11,MessageBoxButtons.OK, MessageBoxIcon.Error);

                // 恢复Excel提示
                if (xlApp != null)
                {
                    try { xlApp.DisplayAlerts = true; }
                    catch { }
                }
            }
            finally
            {
                try
                {
                    // 1. 释放所有工作表对象
                    ExcelHelper.ReleaseObject(GTMXBsheet);
                    ExcelHelper.ReleaseObject(MidGTMXB);
                    ExcelHelper.ReleaseObject(xlWorkSheet);

                    // 2. 释放工作表集合
                    ExcelHelper.ReleaseObject(xlWorkSheets);

                    // 3. 释放工作簿（不关闭，仅释放COM引用）
                    ExcelHelper.ReleaseObject(xlWorkBook);

                    // 4. 释放Excel应用（不退出，仅释放COM引用）
                    ExcelHelper.ReleaseObject(xlApp);
                }
                catch { }

                // 5. 强制GC清理残留（关键！不影响Excel打开）
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();

                // 6. 全部置空切断引用
                GTMXBsheet = null;
                MidGTMXB = null;
                xlWorkSheet = null;
                xlWorkSheets = null;
                xlWorkBook = null;
                xlApp = null;
            }
        }
        /// <summary>
        /// 判断直线塔是否需要加装预绞丝护线条
        /// </summary>
        /// <param name="MidGTMXB">excel工作表，起始行从1开始的</param>
        /// <param name="rowMXB">工作表行数</param>
        /// <param name="arrMXB">工作表内容存入二维数组</param>
        /// <param name="Bspan">档距</param>
        /// <param name="Blv">垂直档距</param>
        /// <param name="Blv1">单侧垂直档距</param>
        /// <param name="Bangle">夹角</param>
        /// <param name="BspanR"></param>
        private static void PreformedArmorRod(Excel.Worksheet MidGTMXB, int rowMXB, object[,] arrMXB, double Bspan, double Blv, double Blv1, double Bangle, double BspanR)
        {
            for (int i = 2; i < rowMXB; i += 2)
            {
                if (rowMXB <= 2) continue;
                bool jud = false;
                if (MathLibrary.IsNullOrEmpty(arrMXB[i + 1, 13]))//先确保必然是直线塔
                {
                    //1该塔前后侧档距超条件
                    if (i == 2)
                    {
                        if ((double.TryParse(Convert.ToString(arrMXB[i + 1, 7]), out double valueI7) && valueI7 > Bspan) ||
                            (double.TryParse(Convert.ToString(arrMXB[2, 7]), out double valueI27) && valueI27 > Bspan))
                        {
                            // 封装方法设置字体颜色，自动释放Range
                            ExcelHelper.SetCellFontColor(MidGTMXB, i + 1, 7, Color.Red);
                            jud = true;
                        }
                    }
                    else
                    {
                        if ((double.TryParse(Convert.ToString(arrMXB[i + 1, 7]), out double valueI7) && valueI7 > Bspan))
                        {
                            ExcelHelper.SetCellFontColor(MidGTMXB, i + 1, 7, Color.Red);
                            jud = true;
                        }
                        if (double.TryParse(Convert.ToString(arrMXB[i - 1, 7]), out double valueI27) && valueI27 > Bspan)
                        {
                            ExcelHelper.SetCellFontColor(MidGTMXB, i + 1, 7, Color.Red);
                            jud = true;
                        }
                    }
                    //2该塔单侧垂直档距超条件
                    if ((double.TryParse(Convert.ToString(arrMXB[i, 46]), out double valueI46) && valueI46 > Blv1))
                    {
                        ExcelHelper.SetCellFontColor(MidGTMXB, i, 47, Color.Red);
                        jud = true;
                    }
                    if ((double.TryParse(Convert.ToString(arrMXB[i + 1, 46]), out double valueI462) && valueI462 > Blv1))
                    {
                        ExcelHelper.SetCellFontColor(MidGTMXB, i + 1, 47, Color.Red);
                        jud = true;
                    }

                    //3该塔前后侧高差角超条件
                    double Ang = 0;
                    if (i <= rowMXB - 2)//算该塔前侧高差角
                    {
                        double H1 = Convert.ToDouble(arrMXB[i, 3]) + Convert.ToDouble(arrMXB[i, 5]);
                        double H2 = Convert.ToDouble(arrMXB[i + 2, 3]) + Convert.ToDouble(arrMXB[i + 2, 5]);
                        double span1 = Convert.ToDouble(arrMXB[i + 1, 7]);
                        Ang = CalculateAngle(H1, H2, span1);
                    }
                    if (Ang >= Bangle)
                    {
                        ExcelHelper.SetCellFontColor(MidGTMXB, i, 3, Color.Red);
                        ExcelHelper.SetCellFontColor(MidGTMXB, i + 2, 3, Color.Red);
                        jud = true;
                    }

                    if (i > 2)//算该塔后侧高差角
                    {
                        double H1 = Convert.ToDouble(arrMXB[i - 2, 3]) + Convert.ToDouble(arrMXB[i - 2, 5]);
                        double H2 = Convert.ToDouble(arrMXB[i, 3]) + Convert.ToDouble(arrMXB[i, 5]);
                        double span2 = Convert.ToDouble(arrMXB[i - 1, 7]);
                        Ang = CalculateAngle(H1, H2, span2);
                    }
                    if (Ang > Bangle)
                    {
                        ExcelHelper.SetCellFontColor(MidGTMXB, i, 3, Color.Red);
                        ExcelHelper.SetCellFontColor(MidGTMXB, i - 2, 3, Color.Red);
                        jud = true;
                    }

                    //4该塔总的垂直档距超条件
                    if (double.TryParse(Convert.ToString(arrMXB[i, 11]), out double valueI11) && Convert.ToDouble(arrMXB[i, 11]) > Blv)
                    {
                        ExcelHelper.SetCellFontColor(MidGTMXB, i, 11, Color.Red);
                        jud = true;
                    }

                    //5 该塔前后侧档距的比值超条件
                    if (i == 2)
                    {
                        if (double.TryParse(Convert.ToString(arrMXB[i + 1, 7]), out double valueI7) && double.TryParse(Convert.ToString(arrMXB[2, 7]), out double valueI27))
                        {
                            if (valueI7 != 0 && valueI27 != 0)
                            {
                                if (valueI7 / valueI27 > BspanR || valueI27 / valueI7 > BspanR)
                                {
                                    ExcelHelper.SetCellFontColor(MidGTMXB, i + 1, 7, Color.Red);
                                    ExcelHelper.SetCellFontColor(MidGTMXB, 2, 7, Color.Red);
                                    jud = true;
                                }
                            }
                        }
                    }
                    else
                    {
                        if (double.TryParse(Convert.ToString(arrMXB[i + 1, 7]), out double valueI7) && double.TryParse(Convert.ToString(arrMXB[i - 1, 7]), out double valueI27))
                        {
                            if (valueI7 != 0 && valueI27 != 0)
                            {
                                if (valueI7 / valueI27 > BspanR || valueI27 / valueI7 > BspanR)
                                {
                                    ExcelHelper.SetCellFontColor(MidGTMXB, i + 1, 7, Color.Red);
                                    ExcelHelper.SetCellFontColor(MidGTMXB, i - 1, 7, Color.Red);
                                    jud = true;
                                }
                            }
                        }
                    }
                }
                if (jud == true)
                {
                    // 封装方法设置单元格背景色，自动释放Range
                    ExcelHelper.SetCellBackColor(MidGTMXB, i, 1, Color.LightGray);
                }
            }
        }
        /// <summary>
        /// 生成结构专业提资表
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void GtTable_Click(object sender, EventArgs e)
        {

            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Sheets xlWorkSheets = null; // 新增：声明Sheets集合，便于释放
            try
            {
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    return;
                }
                int lastrowMXB = DG_MXB.Rows.Count;//确定MXB的行数 
                if (lastrowMXB == 0)
                {
                    MessageBox.Show("请先导入MXB！");
                    return;
                }
                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);//创建工作簿              
                xlApp.Visible = false;//不显示Excel界面
                xlApp.DisplayAlerts = false; // 禁用警告提示
                xlWorkSheets = xlWorkBook.Sheets;//获取工作表集合

                // 删除多余工作表（保留第一个）
                while (xlWorkSheets.Count > 1)
                {
                    Excel.Worksheet lastSheet = null;
                    try
                    {
                        lastSheet = xlWorkSheets[xlWorkSheets.Count] as Excel.Worksheet;
                        lastSheet.Delete();
                    }
                    finally
                    {
                        if (lastSheet != null)
                        {
                            ExcelHelper.ReleaseObject(lastSheet); // 改用统一的释放方法
                        }
                    }
                }

                // 1设置第一个工作表为封面页
                // 1设置第一个工作表为封面页
                Excel.Worksheet coverSheet = null;
                try
                {
                    coverSheet = xlWorkSheets[1] as Excel.Worksheet;
                    coverSheet.Name = "参数设置";
                    OverHLDesign.ExcelUnchangingParaSet(xlApp, coverSheet);//表格的格式处理和不变化内容填写
                    OverHLDesign.ExcelBasicParaSet(coverSheet);//工程基本参数内容填写
                }
                finally
                {
                    if (coverSheet != null)
                    {
                        ExcelHelper.ReleaseObject(coverSheet); // 释放封面页工作表
                    }
                }
                // 2添加“结构专业杆塔统计表”
                ExcelHelper.AddWorksheet(xlWorkSheets, 2, "结构专业杆塔统计表");
                xlWorkSheet = xlWorkSheets["结构专业杆塔统计表"] as Excel.Worksheet;
                List<string> TowerHeader = new List<string> { "序号", "杆塔编号", "塔位高程(m)", "杆塔型式", "电气呼高(m)", "桩号", "转角度数(°)", "气象区", "电气地形", "结构呼高(m)", "地质区段", "地质地形", "备注" };
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, TowerHeader.Count, TowerHeader.ToArray());
                ExcelHelper.SetColumnWidth(xlWorkSheet, "D:H", 25);//气象区列，需要填写的内容较多，增加了宽度

                object[,] towerdata = new object[lastrowMXB, 13];

                for (int i = 0; i < lastrowMXB; i++)//0到11列、13到14列，30到33列、36到45列合并单元格
                {
                    //1先处理第一行就有数据的
                    towerdata[i, 0] = i + 1;//杆塔编号
                    towerdata[i, 1] = DG_MXB.Rows[i].Cells[0].Value;//杆塔编号
                    towerdata[i, 2] = DG_MXB.Rows[i].Cells[3].Value;//塔位高程m
                    towerdata[i, 3] = DG_MXB.Rows[i].Cells[5].Value;//杆塔型式
                    towerdata[i, 4] = DG_MXB.Rows[i].Cells[6].Value;//杆塔呼高m
                    towerdata[i, 5] = DG_MXB.Rows[i].Cells[2].Value;//桩号
                    towerdata[i, 7] = DG_MXB.Rows[i].Cells[14].Value;//气象区

                    // 转角度数 —— 不为空才拼接
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[24].Value))
                    {
                        towerdata[i, 6] = Convert.ToString(DG_MXB.Rows[i].Cells[24].Value)
                                        + Convert.ToString(DG_MXB.Rows[i].Cells[25].Value)
                                        + Convert.ToString(DG_MXB.Rows[i].Cells[26].Value);
                    }
                    // 绝缘子 —— 不为空才标浅绿色
                    if (!MathLibrary.IsNullOrEmpty(DG_MXB.Rows[i].Cells[19].Value))
                    {
                        ExcelHelper.SetCellBackColor(xlWorkSheet, i + 2, 4, Color.LightGreen);
                    }
                }
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, lastrowMXB, 13, towerdata);//从第2行第1列单元格开始，给其后方的lastrowMXB行、13列单元格赋值二维数组towerdata。
                ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "A:M", Excel.XlHAlign.xlHAlignCenter);//列水平居中
                ExcelHelper.SetBordersLine(xlWorkSheet, $"A1:M{lastrowMXB + 1}", Excel.XlLineStyle.xlContinuous);// 设置边框
                ExcelHelper.SetCellValue(xlWorkSheet, 1, TowerHeader.Count + 1, DateTime.Now.ToString("生成时间"));
                ExcelHelper.SetCellValue(xlWorkSheet, 2, TowerHeader.Count + 1, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                Program.UpdateLoginCount("生成结构专业杆塔统计表");//生成结构专业杆塔统计表的次数统计
                xlApp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导出出错：{ex.Message}");
                CleanupExcelResources(xlWorkSheet, xlWorkSheets, xlWorkBook, xlApp);
            }
            finally
            {
                // 最终兜底释放所有资源（只释放引用，不关闭Excel）
                ExcelHelper.ReleaseObject(xlWorkSheet);
                ExcelHelper.ReleaseObject(xlWorkSheets);
                ExcelHelper.ReleaseObject(xlWorkBook);
                ExcelHelper.ReleaseObject(xlApp);   // <-- 只需要加这一句！

                // 强制GC清理残留COM（关键）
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
        private void CleanupExcelResources(Excel.Worksheet sheet, Excel.Sheets sheets, Excel.Workbook book, Excel.Application app)
        {
            if (sheet != null) ExcelHelper.ReleaseObject(sheet);
            if (sheets != null) ExcelHelper.ReleaseObject(sheets);

            if (book != null)
            {
                try { book.Close(false); } catch { }
                ExcelHelper.ReleaseObject(book);
            }

            if (app != null)
            {
                try { app.Quit(); } catch { }
                ExcelHelper.ReleaseObject(app);
            }
        }


        /// <summary>
        /// 导出MXB
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void 导出MXB_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("导出MXB", DG_MXB);
        }

        private void InsNzMaterial_SelectedIndexChanged_1(object sender, EventArgs e)//假如耐张串绝缘子材质变化
        {
            if (isInitializing)
                return; // 初始化阶段直接返回，不执行后续逻辑
            InsNzType.Items.Clear();//清空绝缘子型号的下拉选项，建立新的下拉选项
            string queryNz = "SELECT Model FROM insulator WHERE Material = @material"; // 参占位符?material
            var paramNz = new List<MySqlParameter> { new MySqlParameter("@material", InsNzMaterial.Text) }; // 键必须和SQL中的@占位符完全一致
            Common.MySqlHelper.FillComboBoxFromMySql(queryNz, InsNzType, "Model", Global.SQLConnectionString, paramNz.ToArray());// 连接云端数据库insulator表，为ComboBox：InsNzMaterial下拉选项赋Material值
            InsNzCreepageDis.Text = Creepage(InsNzMaterial.Text, InsNzType.Text, ProjVoltage.Text, InsNzNum.Text);//当材质变化时，计算绝缘子串的爬电距离
        }
        private void InsXcMaterial_SelectedIndexChanged_1(object sender, EventArgs e)//悬垂串绝缘子材质变化
        {
            if (isInitializing)
                return; // 初始化阶段直接返回，不执行后续逻辑
            InsXcType.Items.Clear();//清空绝缘子型号的下拉选项，建立新的下拉选项
            string queryXc = "SELECT Model FROM insulator WHERE Material = @material";
            var paramXc = new List<MySqlParameter> { new MySqlParameter("@material", InsXcMaterial.Text) } ; // 键必须和SQL中的@占位符完全一致
            Common.MySqlHelper.FillComboBoxFromMySql(queryXc, InsXcType, "Model", Global.SQLConnectionString, paramXc.ToArray());// 连接云端数据库insulator表，为ComboBox：InsNzMaterial下拉选项赋Material值            
            InsXcCreepageDis.Text = Creepage(InsXcMaterial.Text, InsXcType.Text, ProjVoltage.Text, InsXcNum.Text);//当材质变化时，计算绝缘子串的爬电距离
        }

        private void InsTxMaterial_SelectedIndexChanged(object sender, EventArgs e)//跳线串绝缘子材质变化
        {
            if (isInitializing)
                return; // 初始化阶段直接返回，不执行后续逻辑
            InsTxType.Items.Clear();//清空绝缘子型号的下拉选项，建立新的下拉选项
            string queryTx = "SELECT Model FROM insulator WHERE Material = @material";
            var paramTx = new List<MySqlParameter>{new MySqlParameter("@material", InsTxMaterial.Text)};
            Common.MySqlHelper.FillComboBoxFromMySql(queryTx, InsTxType, "Model", Global.SQLConnectionString, paramTx.ToArray());//当材质变化时，计算绝缘子串的爬电距离

        }
        private void InsNzType_SelectedIndexChanged_1(object sender, EventArgs e)//当型号变化时，计算绝缘子串的爬电距离，耐张串
        {
            InsNzCreepageDis.Text = Creepage(InsNzMaterial.Text, InsNzType.Text, ProjVoltage.Text, InsNzNum.Value.ToString());
        }
        private void InsXcType_SelectedIndexChanged(object sender, EventArgs e)//当型号变化时，计算绝缘子串的爬电距离，悬垂串
        {
            InsXcCreepageDis.Text = Creepage(InsXcMaterial.Text, InsXcType.Text, ProjVoltage.Text, InsXcNum.Value.ToString());
        }
        private void InsTxType_SelectedIndexChanged(object sender, EventArgs e)//当型号变化时，计算绝缘子串的爬电距离，跳线串
        {
            InsTxCreepageDis.Text = Creepage(InsTxMaterial.Text, InsTxType.Text, ProjVoltage.Text, InsTxNum.Value.ToString());
        }
        private void InsNzNum_ValueChanged(object sender, EventArgs e)
        {
            InsNzCreepageDis.Text = Creepage(InsNzMaterial.Text, InsNzType.Text, ProjVoltage.Text, InsNzNum.Value.ToString());
        }
        private void InsXcNum_ValueChanged(object sender, EventArgs e)
        {
            InsXcCreepageDis.Text = Creepage(InsXcMaterial.Text, InsXcType.Text, ProjVoltage.Text, InsXcNum.Value.ToString());
        }
        private void InsTxNum_ValueChanged(object sender, EventArgs e)
        {
            InsTxCreepageDis.Text = Creepage(InsTxMaterial.Text, InsTxType.Text, ProjVoltage.Text, InsTxNum.Value.ToString());
        }
        private void TxYesno01_SelectedIndexChanged(object sender, EventArgs e)//当显示“否”，则后面两个combox为不可编辑。
        {
            if (TxYesno01.Text == "否")
            {
                TxType01.Enabled = false;
                TxNum01.Enabled = false;
                TxYesno02.Text = "否";
                TxYesno02.Enabled = false;//第一个跳线为否，则第二个跳线不可选
            }
            else
            {
                TxType01.Enabled = true;
                TxNum01.Enabled = true;
                TxYesno02.Enabled = true;
            }
        }
        private void TxYesno02_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (TxYesno02.Text == "否")
            {
                TxType02.Enabled = false;
                TxNum02.Enabled = false;
            }
            else
            {
                TxType02.Enabled = true;
                TxNum02.Enabled = true;
            }
        }
        private void MXB_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中

        {
            // 弹出确认对话框
            DialogResult result01 = MessageBox.Show("是否保存界面上的数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            switch (result01)
            {
                case DialogResult.Yes:
                    // 执行保存操作

                    string query = $"UPDATE form_insulator_and_str SET " +
                        "InsNzMaterial = @ins_nzmaterial,InsNzType = @ins_nztype,InsNzNum = @ins_nznum," +
                        "InsXcMaterial = @ins_xcmaterial,InsXcType = @ins_xctype,InsXcNum = @ins_xcnum," +
                        "InsTxMaterial = @ins_txmaterial,InsTxType = @ins_txtype,InsTxNum = @ins_txnum," +
                        "TxYesno01 = @tx_yesno1,TxType01 = @tx_type1,TxNum01 = @tx_num1," +
                        "TxYesno02 = @tx_yesno2,TxType02 = @tx_type2,TxNum02 = @tx_num2 WHERE ID = 2";//载入工程数据中的绝缘子信息到本地数据库
                    using (OleDbConnection conn2 = new OleDbConnection(Global.LocalConnectionString))
                    {
                        OleDbCommand cmd = new OleDbCommand(query, conn2);

                        cmd.Parameters.AddWithValue("@ins_nzmaterial", InsNzMaterial.Text);//耐张串绝缘子材质
                        cmd.Parameters.AddWithValue("@ins_nztype", InsNzType.Text);//耐张串绝缘子型号
                        cmd.Parameters.AddWithValue("@ins_nznum", InsNzNum.Value);//耐张串每肢片数

                        cmd.Parameters.AddWithValue("@ins_xcmaterial", InsXcMaterial.Text);//悬垂串绝缘子材质
                        cmd.Parameters.AddWithValue("@ins_xctype", InsXcType.Text);//悬垂串绝缘子型号
                        cmd.Parameters.AddWithValue("@ins_xcnum", InsXcNum.Value);//悬垂串每肢片数

                        cmd.Parameters.AddWithValue("@ins_txmaterial", InsTxMaterial.Text);//跳线串绝缘子材质
                        cmd.Parameters.AddWithValue("@ins_txtype", InsTxType.Text);//跳线串绝缘子型号
                        cmd.Parameters.AddWithValue("@ins_txnum", InsTxNum.Value);//跳线串每肢片数

                        cmd.Parameters.AddWithValue("@tx_yesno1", TxYesno01.Text);//是否要跳线串1
                        cmd.Parameters.AddWithValue("@tx_type1", TxType01.Text);//跳线串1的型号
                        cmd.Parameters.AddWithValue("@tx_num1", TxNum01.Value);//每塔跳线串1的数量

                        cmd.Parameters.AddWithValue("@tx_yesno2", TxYesno02.Text);//是否要跳线串2
                        cmd.Parameters.AddWithValue("@tx_type2", TxType02.Text);//跳线串2的型号
                        cmd.Parameters.AddWithValue("@tx_num2", TxNum02.Value);//每塔跳线串2的数量

                        conn2.Open(); // 打开ACCESS数据库
                        int result = cmd.ExecuteNonQuery();
                        conn2.Close();
                    }

                    Global.Config.InsStr.InsNzMaterial = InsNzMaterial.Text.ToString();//绝缘子材质，耐张串
                    Global.Config.InsStr.InsNzType = InsNzType.Text.ToString();//绝缘子型号，耐张串
                    Global.Config.InsStr.InsNzNum = Convert.ToInt16(InsNzNum.Value);//绝缘子片数，耐张串

                    Global.Config.InsStr.InsXcMaterial = InsXcMaterial.Text.ToString();//绝缘子材质，悬垂串
                    Global.Config.InsStr.InsXcType = InsXcType.Text.ToString();//绝缘子型号，悬垂串
                    Global.Config.InsStr.InsXcNum = Convert.ToUInt16(InsXcNum.Value);//绝缘子片数，悬垂串

                    Global.Config.InsStr.InsTxMaterial = InsTxMaterial.Text.ToString();//绝缘子材质，跳线串
                    Global.Config.InsStr.InsTxType = InsTxType.Text.ToString();//绝缘子型号，跳线串
                    Global.Config.InsStr.InsTxNum = Convert.ToUInt16(InsTxNum.Value);//绝缘子片数，跳线串

                    Global.Config.InsStr.TxYesno01 = TxYesno01.Text.ToString(); //界面参数,是否需要跳线串1
                    Global.Config.InsStr.TxYesno02 = TxYesno02.Text.ToString();//界面参数,是否需要跳线串2
                    Global.Config.InsStr.TxType01 = TxType01.Text.ToString();//界面参数,跳线串1型号
                    Global.Config.InsStr.TxType02 = TxType02.Text.ToString();//界面参数,跳线串2型号
                    Global.Config.InsStr.TxNum01 = Convert.ToUInt16(TxNum01.Value);//界面参数,跳线串1每塔串数
                    Global.Config.InsStr.TxNum02 = Convert.ToUInt16(TxNum02.Value);//界面参数,跳线串2每塔串数

                    // 执行保存操作
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_MXB, "form_mxb", Global.LocalConnectionString);
                    MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;

                case DialogResult.Cancel:
                    // 取消关闭操作
                    e.Cancel = true;
                    return;
            }
        }
        /// <summary>
        /// 设置表格格式
        /// </summary>
        /// <param name="xlApp"></param>
        /// <param name="xlWorkSheet"></param>
        private void ExcelCoverPageSet(Excel.Application xlApp, Excel.Worksheet coverSheet)
        {
            // 声明局部COM对象，必须手动释放
            Excel.PageSetup pageSetup = null;
            Excel.Window activeWindow = null;

            try
            {
                ExcelHelper.SetCellValue(coverSheet, 1, 1, ProjNum.Text + "-D0201");
                ExcelHelper.SetCellValue(coverSheet, 3, 2, ProjName.Text);

                // 显示获取 PageSetup 对象（关键！）
                pageSetup = coverSheet.PageSetup;

                pageSetup.PrintArea = "$A$1:$L$18";
                pageSetup.Orientation = Excel.XlPageOrientation.xlLandscape;
                pageSetup.PaperSize = Excel.XlPaperSize.xlPaperA3;
                pageSetup.CenterHorizontally = true;
                pageSetup.Zoom = false;
                pageSetup.LeftMargin = xlApp.InchesToPoints(0.25);
                pageSetup.RightMargin = xlApp.InchesToPoints(0.25);
                pageSetup.TopMargin = xlApp.InchesToPoints(0.5);
                pageSetup.BottomMargin = xlApp.InchesToPoints(0.5);
                pageSetup.HeaderMargin = xlApp.InchesToPoints(0.3);
                pageSetup.FooterMargin = xlApp.InchesToPoints(0.3);
                pageSetup.FitToPagesWide = 1;
                pageSetup.FitToPagesTall = 1;

                // 显示获取 ActiveWindow 对象
                activeWindow = coverSheet.Application.ActiveWindow;
                activeWindow.View = Excel.XlWindowView.xlPageBreakPreview;
                activeWindow.Zoom = 75;
            }
            finally
            {
                // 【必须】释放局部COM对象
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
            }
        }
        /// <summary>
        /// 封面页表格的格式处理和不变化内容填写，已经进行了释放com资源处理
        /// </summary>
        /// <param name="xlWorkSheet"></param>
        /// <param name="coverSheet"></param>
        public static void ExcelCoverSet(Excel.Worksheet coverSheet)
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
            ExcelHelper.SetBordersLine(coverSheet, "J17:L18", Excel.XlLineStyle.xlContinuous);// 设置边框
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

            ExcelHelper.SetRangeValue(coverSheet, 4, 3, 4, 1, new string[4, 1] { { "施工图设计" }, { "第2卷 第1册 含封面共X页" }, { "" }, { "杆塔明细表" } });
            ExcelHelper.SetRangeValue(coverSheet, 9, 5, 4, 1, new string[4, 1] { { "批    准：" }, { "审    核：" }, { "校    核：" }, { "设    计：" } });
            ExcelHelper.SetCellValue(coverSheet, 12, 6, Global.Username);
            ExcelHelper.SetRangeValue(coverSheet, 14, 3, 2, 1, new string[2, 1] { { "中国能源建设集团安徽省电力设计院有限公司" }, { DateTime.Now.ToString("yyyy-MM-dd") } });
            ExcelHelper.SetRangeValue(coverSheet, 17, 10, 2, 3, new string[2, 3] { { "结构", "", DateTime.Now.ToString("yyyy-MM-dd") }, { "专业", "会签", "日期" } });
        }

        /// <summary>
        /// 绝缘子串爬距的计算
        /// </summary>
        /// <param name="material"></param>绝缘子材质
        /// <param name="type"></param>绝缘子型号
        /// <param name="voltage"></param>工程电压等级
        /// <param name="number"></param>绝缘子片数
        public string Creepage(string material, string type, string voltage, string number)
        {
            string Creepage01;
            string query = "SELECT CreepDistance FROM insulator WHERE Material = @material AND Model = @type";
            var param = new List<MySqlParameter> { new MySqlParameter("@material", material), new MySqlParameter("@type", type) }; // 键必须和SQL中的@占位符完全一致
            InsulatorX insulatorX = Global.dbSystem.GetDataTable(query, param.ToArray()).ToSingleModel<InsulatorX>();
           

            string string1 = voltage;//如果是直流线路，则需要把电压等级中的±去掉，才能计算爬电距离
            if (string1.IndexOf('±') != -1)
            { string1 = string1.Remove(string1.IndexOf('±'), 1); }
            Creepage01 = Convert.ToString(Math.Round(Convert.ToInt16(number) * insulatorX.CreepDistance / Convert.ToInt16(string1) / 10, 2));
            return Creepage01;
        }
 
        private void 检查MXBToolStripMenuItem_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckMXB();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
            Remark.Visible = true;
        }
        /// <summary>
        /// 检查MXB,+自动释放COM对象的方法
        /// </summary>
        public static bool ImportMXB(DataGridView DG_MXB)//MXB导入。就这个不能用通用方法，
        {
            // 1. 先弹出确认提示框（有确定/取消按钮）
            DialogResult confirmResult = MessageBox.Show(
                $"请注意，导入后界面上已有的数据将会被替换！\r\n请准备【MXB】文件\r\n是否继续选择文件？",
                "导入确认",
                MessageBoxButtons.OKCancel,
                MessageBoxIcon.Warning);

            // 点击取消或关闭提示框，直接终止流程
            if (confirmResult != DialogResult.OK)
            {
                return false; // ❌ 取消
            }

            // 2. 确认后，才初始化并显示文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Excel files (*.xls,*.xlsx,*.xlsm)|*.xls;*.xlsx;*.xlsm",
                Title = "请选择包含【MXB】的excel文件",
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
                return false; // ❌ 取消
            }
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet targetWorksheet = null;
            Excel.Range tempRange = null; // 管理LoadExcelData外的Range（若有）    
            bool isImportSuccess = false; // 标记是否导入成功
            bool isExcelOpenedForUser = false; // 标记是否为用户打开了Excel
            bool isWaitFormOpened = false;
                
            // 定义需要匹配的表头数组
            string[] targetHeaders = new string[]
            {
                "杆塔编号", "塔位里程", "测量桩号", "杆位高程", "杆位移动", "杆塔型式", "杆塔标高", "塔全高",
                "档距", "档内导线长", "档地线根数", "水平档距", "垂直档距", "施工基面", "气象区", "导线型号",
                "地线型号", "地线2型号", "连续档个数", "转角线", "耐张段长", "间隔线2", "代表档距", "转角左右",
                "转角度", "转角分", "转角秒", "中心桩位移", "接地型式", "后绝串型号", "后绝串数量", "前绝串型号",
                "前绝串数量", "跳线串型号", "跳线串数量", "后地金型号", "后地金数量", "前地金型号", "前地金数量",
                "导与地接头", "导重锤片数", "间隔棒", "后导防振数", "前导防振数", "后地防振数", "前地防振数",
                "后侧LV", "前侧LV", "交叉跨越", "导安全系数", "地安全系数"
            };

            try
            {
                FormHelper.ShowWaitForm();
                isWaitFormOpened = true;
                string excelFilePath = openFileDialog.FileName;
                xlApp = new Excel.Application();
                xlApp.Visible = false; // 默认后台运行
                xlApp.DisplayAlerts = false; // 禁用弹窗
                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);

                // 定义要查找的工作表名称（按优先级排序）
                List<string> sheetNamesToFind = new List<string>()
                {
                    xlWorkBook.Sheets[1].Name, // 第一个工作表
                    "MXB",
                };

                // 1. 按顺序查找目标工作表
                foreach (string sheetName in sheetNamesToFind)
                {
                    if (string.IsNullOrEmpty(sheetName)) continue;
                    // 检查工作表是否存在
                    if (!MXB.WorksheetExists(xlWorkBook, sheetName)) continue;

                    // 2. 获取工作表并加载数据
                    targetWorksheet = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;
                    int cols = targetHeaders.Length;

                    (object[,] dataArr, int rowproj) = ExcelHelper.LoadExcelData(excelFilePath, sheetName, cols);

                    // 新增：先判断 dataArr 是否为空，避免空引用
                    if (dataArr == null || rowproj < 2)
                    {
                        // 数据为空，释放当前工作表，继续下一个表
                        if (targetWorksheet != null) ExcelHelper.ReleaseObject(targetWorksheet);
                        targetWorksheet = null;
                        continue;
                    }
                    // 3. 校验表头是否完全一致
                    bool isHeaderMatch = true;
                    for (int i = 0; i < cols; i++)
                    {
                        string excelHeader = Convert.ToString(dataArr[1, i + 1])?.Trim() ?? "";
                        string targetHeader = targetHeaders[i].Trim();
                        if (!string.Equals(excelHeader, targetHeader, StringComparison.Ordinal))
                        {
                            isHeaderMatch = false;
                            break;
                        }
                    }

                    // 4. 表头匹配成功，导入数据
                    if (isHeaderMatch)
                    {
                        // 构建DataTable
                        DataTable ProjDt = new DataTable();
                        for (int j = 1; j <= cols; j++)
                        {
                            ProjDt.Columns.Add(Convert.ToString(dataArr[1, j]), typeof(object));
                        }

                        // 导入数据行
                        for (int i = 1; i < rowproj; i++)
                        {
                            var row = ProjDt.NewRow();
                            for (int j = 0; j < cols; j++)
                            {
                                row[j] = dataArr[i + 1, j + 1] ?? DBNull.Value;
                            }
                            ProjDt.Rows.Add(row);
                        }

                        // 绑定到DataGridView
                        DG_MXB.DataSource = ProjDt;
                        DG_MXB.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                        DG_MXB.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

                        // 禁用列排序
                        foreach (DataGridViewColumn column in DG_MXB.Columns)
                        {
                            column.SortMode = DataGridViewColumnSortMode.NotSortable;
                        }              

                        FormHelper.CloseWaitForm();
                        isWaitFormOpened = false;
                        MessageBox.Show($"已成功导入【{sheetName}】工作表数据！");
                        isImportSuccess = true;
                        
                        break; // 找到匹配表，终止查找

                    }
                    else
                    {

                        // 表头不匹配：释放当前工作表资源，继续下一个表
                        if (targetWorksheet != null)
                        {
                            ExcelHelper.ReleaseObject(targetWorksheet);
                            targetWorksheet = null;
                        }
                        continue;
                    }
                    
                }

                // 5. 处理查找结果
                if (!isImportSuccess)
                {
                    FormHelper.CloseWaitForm();
                    isWaitFormOpened = false;
                    MessageBox.Show("未导入成功！已依次查找：第一个工作表、MXB，其表头文字均与界面上表头行不完全一致，请检查！");
                    if (xlApp != null)
                    {
                        xlApp.Visible = true;
                        xlApp.DisplayAlerts = true;
                        isExcelOpenedForUser = true; // 标记：Excel为用户打开，不自动关闭
                    }
                }
                else
                {
                    // 导入成功：立即彻底关闭Excel
                    MXB.ReleaseExcelResources(true, targetWorksheet, xlWorkBook, xlApp);
                    tempRange = null;
                    targetWorksheet = null;
                    xlWorkBook = null;
                    xlApp = null;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导入失败: {ex.Message}\n{ex.StackTrace}", "程序异常", MessageBoxButtons.OK, MessageBoxIcon.Error);
                FormHelper.CloseWaitForm();
                isWaitFormOpened = false;
                // 异常时打开Excel供用户排查
                if (xlApp != null)
                {
                    xlApp.Visible = true;
                    xlApp.DisplayAlerts = true;
                    isExcelOpenedForUser = true; // 标记：Excel为用户打开
                }
                if (tempRange != null)
                {
                    Marshal.ReleaseComObject(tempRange);
                    tempRange = null; // 释放后置空，避免二次释放
                }
            }
            finally
            {
                // 关闭等待提示（如果有对应的关闭方法）
                    FormHelper.CloseWaitForm();
                // 兜底释放逻辑：
                if (tempRange != null)
                {
                    Marshal.ReleaseComObject(tempRange);
                    tempRange = null; // 释放后置空，避免二次释放
                }


                if (xlApp != null)
                {
                    xlApp.DisplayAlerts = true; // 恢复默认配置
                    if (isImportSuccess || !isExcelOpenedForUser)
                    {
                        // 仅当对象未被释放时，才执行兜底释放
                        if (targetWorksheet != null) ExcelHelper.ReleaseObject(targetWorksheet);
                        if (xlWorkBook != null) ExcelHelper.ReleaseObject(xlWorkBook);
                        if (xlApp != null)
                        {
                            xlApp.Quit();
                            ExcelHelper.ReleaseObject(xlApp);
                        }
                    }
                    else
                    {
                        // 为用户打开Excel时，仅释放工作表（避免关闭Excel）
                        if (targetWorksheet != null) ExcelHelper.ReleaseObject(targetWorksheet);
                    }
                }

                // 3. 强制GC回收（仅在彻底释放后执行）
                if (isImportSuccess)
                {
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                }

                // 4. 手动置空，帮助GC
                tempRange = null;
                targetWorksheet = null;
                xlWorkBook = null;
                xlApp = null;
            }
            return isImportSuccess; // ✅ 最终返回成功/失败
        }

        /// <summary>
        /// 释放Excel资源，已经进行了释放com资源处理
        /// </summary>
        /// <param name="isForceClose">是否彻底关闭Excel（true=关闭，false=仅释放工作表）</param>
        /// <param name="comObjects">待释放的COM对象</param>
        public static void ReleaseExcelResources(bool isForceClose, params object[] comObjects)
        {
            foreach (var obj in comObjects)
            {
                if (obj == null) continue;

                try
                {
                    // 1. 释放工作表（无论是否关闭，都要释放）
                    if (obj is Excel.Worksheet sheet)
                    {
                        ExcelHelper.ReleaseObject(sheet); // 调用通用释放方法，确保释放彻底
                    }
                    // 补充：释放工作表集合（易遗漏的COM对象）
                    else if (obj is Excel.Sheets sheets)
                    {
                        ExcelHelper.ReleaseObject(sheets);
                    }
                    // 2. 仅强制关闭时，才关闭工作簿和Excel应用
                    else if (isForceClose)
                    {
                        if (obj is Excel.Workbook workbook)
                        {
                            workbook.Close(SaveChanges: false);
                            ExcelHelper.ReleaseObject(workbook); // 彻底释放
                        }
                        else if (obj is Excel.Application app)
                        {
                            // 恢复Excel默认配置，避免影响后续操作
                            app.DisplayAlerts = true;
                            app.Visible = true; // 若之前隐藏，恢复可见（非必须，提升兼容性）
                            app.Quit();
                            ExcelHelper.ReleaseObject(app); // 彻底释放
                        }
                    }
                    // 3. 非强制关闭时，仅释放通用COM对象（不关闭工作簿/应用）
                    else if (Marshal.IsComObject(obj)
                             && !(obj is Excel.Workbook)
                             && !(obj is Excel.Application)
                             && !(obj is Excel.Sheets)) // 排除工作表集合
                    {
                        ExcelHelper.ReleaseObject(obj); // 彻底释放
                    }
                }
                catch (Exception ex)
                {
                    // 捕获释放异常，避免影响主流程（日志可根据需要添加）
                    System.Diagnostics.Debug.WriteLine($"释放COM对象失败：{ex.Message}");
                }
            }

            // 仅强制关闭时，执行GC回收（分两次回收，确保彻底）
            if (isForceClose)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        /// <summary>
        /// 检查MXB表
        /// </summary>
        private bool CheckMXB( )
        {
            bool jud_TowerNum = false;//杆塔编号
            bool jud_TowerMileage = false;//塔位里程
            bool jud_TowerPileNum = false;//桩号
            bool jud_TowerElevation = false;//杆位高程
            bool jud_TowerModel = false;//杆塔型式
            bool jud_PracticalH = false;//呼高m
            bool jud_Span = false;//档距
            bool jud_WireLength = false;//导线线长

            bool jud_Hs = false;//水平档距m
            bool jud_Vs = false;//垂直档距m
            bool jud_Vs_Rear = false;//后侧垂直档距
            bool jud_Vs_Front = false;//前侧垂直档距
            bool jud_Wirefsafety = false;//导线安全系数
            bool jud_BWirefsafety = false;//地线安全系数

            // 禁用视觉样式以确保自定义颜色生效
            DG_MXB.EnableHeadersVisualStyles = false;

            for (int i = 0; i < DG_MXB.Rows.Count; i++)//全部行都需要检查
            {
                object cellValue = DG_MXB.Rows[i].Cells[0].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 杆塔编号，如果为空
                {
                    DG_MXB.Rows[i].Cells[0].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerNum = true;
                }
                else
                { DG_MXB.Rows[i].Cells[0].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的

                cellValue = DG_MXB.Rows[i].Cells[1].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 里程，如果为空
                {
                    DG_MXB.Rows[i].Cells[1].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerMileage = true;
                }
                else
                { DG_MXB.Rows[i].Cells[1].Style.BackColor = Color.White; }

                cellValue = DG_MXB.Rows[i].Cells[2].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 测量桩号，如果为空
                {
                    DG_MXB.Rows[i].Cells[2].Style.BackColor = Color.Red;
                    jud_TowerPileNum = true;
                }
                else
                { DG_MXB.Rows[i].Cells[2].Style.BackColor = Color.White; }

                cellValue = DG_MXB.Rows[i].Cells[3].Value;//杆位高程，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_MXB.Rows[i].Cells[3].Style.BackColor = Color.Red;
                    jud_TowerElevation = true;
                }
                else
                { DG_MXB.Rows[i].Cells[3].Style.BackColor = Color.White; }

                cellValue = DG_MXB.Rows[i].Cells[5].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 杆塔型式，如果为空
                {
                    DG_MXB.Rows[i].Cells[5].Style.BackColor = Color.Red;
                    jud_TowerModel = true;
                }
                else
                { DG_MXB.Rows[i].Cells[5].Style.BackColor = Color.White; }

                cellValue = DG_MXB.Rows[i].Cells[6].Value;//杆塔呼高，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_MXB.Rows[i].Cells[6].Style.BackColor = Color.Red;
                    jud_PracticalH = true;
                }
                else
                {
                    if (Convert.ToDouble(cellValue) <= 0)//杆塔呼高，如果是负数也不行
                    {
                        DG_MXB.Rows[i].Cells[6].Style.BackColor = Color.Red;
                        jud_PracticalH = true;
                    }
                    else
                        DG_MXB.Rows[i].Cells[6].Style.BackColor = Color.White; 
                }

                cellValue = DG_MXB.Rows[i].Cells[11].Value;//水平档距，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_MXB.Rows[i].Cells[11].Style.BackColor = Color.Red;
                    jud_Hs = true;
                }
                else
                { DG_MXB.Rows[i].Cells[11].Style.BackColor = Color.White; }

                cellValue = DG_MXB.Rows[i].Cells[12].Value;//垂直档距，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_MXB.Rows[i].Cells[12].Style.BackColor = Color.Red;
                    jud_Vs = true;
                }
                else
                { DG_MXB.Rows[i].Cells[12].Style.BackColor = Color.White; }

                cellValue = DG_MXB.Rows[i].Cells[46].Value;//后侧LV，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_MXB.Rows[i].Cells[46].Style.BackColor = Color.Red;
                    jud_Vs_Rear = true;
                }
                else
                { DG_MXB.Rows[i].Cells[46].Style.BackColor = Color.White; }

                cellValue = DG_MXB.Rows[i].Cells[47].Value;//前侧LV，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_MXB.Rows[i].Cells[47].Style.BackColor = Color.Red;
                    jud_Vs_Front = true;
                }
                else
                { DG_MXB.Rows[i].Cells[47].Style.BackColor = Color.White; }

                cellValue = DG_MXB.Rows[i].Cells[49].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue) || TowerLoad.IsNumeric(cellValue.ToString()))// 导线安全系数，如果为空或数字
                {
                    DG_MXB.Rows[i].Cells[49].Style.BackColor = Color.White;
                }
                else
                {
                    DG_MXB.Rows[i].Cells[49].Style.BackColor = Color.Red;
                    jud_Wirefsafety = true;
                }
                cellValue = DG_MXB.Rows[i].Cells[50].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue) || TowerLoad.IsNumeric(cellValue.ToString()))// 地线安全系数，如果为空或数字
                {
                    DG_MXB.Rows[i].Cells[50].Style.BackColor = Color.White;
                }
                else
                {
                    DG_MXB.Rows[i].Cells[50].Style.BackColor = Color.Red;
                    jud_BWirefsafety = true;
                }

                if(i!= DG_MXB.Rows.Count-1)//8、9两列最后一行可以为空
                {
                    cellValue = DG_MXB.Rows[i].Cells[8].Value;
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))//档距，如果不是数字（为空已包含在内）
                    {
                        DG_MXB.Rows[i].Cells[8].Style.BackColor = Color.Red;
                        jud_Span = true;
                    }
                    else
                    {
                        if (Convert.ToDouble(cellValue) <= 0)//档距，如果是负数也不行
                        {
                            DG_MXB.Rows[i].Cells[8].Style.BackColor = Color.Red;
                            jud_Span = true;
                        }
                        else
                            DG_MXB.Rows[i].Cells[8].Style.BackColor = Color.White;
                    }

                    cellValue = DG_MXB.Rows[i].Cells[9].Value;
                    if (!TowerLoad.IsNumeric(cellValue.ToString()))//导线线长，如果不是数字（为空已包含在内）
                    {
                        DG_MXB.Rows[i].Cells[9].Style.BackColor = Color.Red;
                        jud_WireLength = true;
                    }
                    else
                    {
                        if (Convert.ToDouble(cellValue) <= 0)//导线线长，如果是负数也不行
                        {
                            DG_MXB.Rows[i].Cells[9].Style.BackColor = Color.Red;
                            jud_WireLength = true;
                        }
                        else
                            DG_MXB.Rows[i].Cells[9].Style.BackColor = Color.White;
                    }
                }
                else
                {
                    DG_MXB.Rows[i].Cells[8].Style.BackColor = Color.White;
                    DG_MXB.Rows[i].Cells[9].Style.BackColor = Color.White;
                }

            }

            if (jud_TowerNum)
            {
                DG_MXB.Columns[0].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else// 设置背景颜色为绿色
            { 
                DG_MXB.Columns[0].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[0].DefaultCellStyle.BackColor = Color.White;
            }

            if (jud_TowerMileage)
            {
                DG_MXB.Columns[1].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[1].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[1].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_TowerPileNum)
            {
                DG_MXB.Columns[2].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[2].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[2].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_TowerElevation)
            {
                DG_MXB.Columns[3].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[3].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[3].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_TowerModel)
            {
                DG_MXB.Columns[5].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[5].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[5].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_PracticalH)
            {
                DG_MXB.Columns[6].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[6].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[6].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_Span)
            {
                DG_MXB.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[8].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[8].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_WireLength)
            {
                DG_MXB.Columns[9].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[9].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[9].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_Hs)
            {
                DG_MXB.Columns[11].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[11].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[11].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_Vs)
            {
                DG_MXB.Columns[12].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[12].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[12].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_Vs_Rear)
            {
                DG_MXB.Columns[46].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[46].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[46].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_Vs_Front)
            {
                DG_MXB.Columns[47].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[47].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[47].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_Wirefsafety)
            {
                DG_MXB.Columns[49].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[49].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[49].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            if (jud_BWirefsafety)
            {
                DG_MXB.Columns[50].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { 
                DG_MXB.Columns[50].HeaderCell.Style.BackColor = Color.LightGreen;
                DG_MXB.Columns[50].DefaultCellStyle.BackColor = Color.White;
            }  // 设置背景颜色为绿色

            bool isAllValid = jud_TowerNum || jud_TowerMileage || jud_TowerPileNum || jud_TowerElevation || jud_TowerModel 
                || jud_PracticalH|| jud_Span || jud_WireLength || jud_Hs || jud_Vs 
                || jud_Vs_Rear || jud_Vs_Front || jud_Wirefsafety|| jud_BWirefsafety;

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
        /// 获取二维数组object[,] dataARR(注意这里源数据是二维数组)第cols01列和第cols02的值，并去除重复项，返回一个object二维数组
        /// </summary>
        /// <param name="arr"></param>
        /// <returns></returns>
        public static object[,] GetDistinctTwoColumnsARR(int cols1, int cols2, object[,] dataARR)
        {
            int rows = dataARR.GetLength(0);
            int columns = dataARR.GetLength(1);

            if (rows <= 1 || columns <= 1 || cols1 >= columns || cols2 >= columns)
            {return new object[0, 2];}

            HashSet<Tuple<object, object>> uniquePairs = new HashSet<Tuple<object, object>>();

            for (int i = 1; i <= rows; i++)
            {
                object value1 = dataARR[i, cols1];
                object value2 = dataARR[i, cols2];
                uniquePairs.Add(new Tuple<object, object>(value1, value2));
            }

            object[,] result = new object[uniquePairs.Count, 2];
            int index = 0;
            foreach (var pair in uniquePairs)
            {
                result[index, 0] = pair.Item1;
                result[index, 1] = pair.Item2;
                index++;
            }
            return result;
        }
        /// <summary>
        /// 根据value1和value2的值，在数据库中查找符合columnNames[0]} = @Value1 AND {columnNames[1]} = @Value2
        /// </summary>
        /// <param name="arr1"></param>
        /// <param name="connectionString"></param>
        /// <param name="tableName"></param>
        /// <param name="columnNames"></param>
        /// <returns></returns>
        public static object[,] FilterNonDatabaseElements2V(object[,] arr1, string connectionString, string tableName, string[] columnNames)
        {
            List<object[]> resultList = new List<object[]>();
            int rows = arr1.GetLength(0);
            int cols = arr1.GetLength(1);
            for (int i = 0; i < rows; i++)
            {
                object value1 = arr1[i, 0];
                object value2 = arr1[i, 1];
                if (!IsElementPairInDatabase2V(value1, value2, connectionString, tableName, columnNames))
                {resultList.Add(new object[] { value1, value2 });}
            }            
            object[,] result = new object[resultList.Count, 2];// 转换为二维数组
            for (int i = 0; i < resultList.Count; i++)
            {
                result[i, 0] = resultList[i][0];
                result[i, 1] = resultList[i][1];
            }
            return result;
        }


        private static bool IsElementPairInDatabase2V(object value1, object value2, string connectionString, string tableName, string[] columnNames)
        {
            // 【修复1：基础校验】防止空值/空数组导致的语法错误，同时拦截空的表名/列名
            if (string.IsNullOrWhiteSpace(tableName) || columnNames == null || columnNames.Length < 2
                || string.IsNullOrWhiteSpace(columnNames[0]) || string.IsNullOrWhiteSpace(columnNames[1]))
            {
                throw new ArgumentException("表名和列名不能为空，列名数组至少包含2个有效元素");
            }

            // 【修复2：MySQL标识符转义】用反引号`包裹表名/列名，避免特殊字符/关键字冲突，同时拦截部分注入
            // MySQL的合法标识符转义符是反引号`，不是单引号'
            string safeTableName = $"`{tableName.Trim()}`";
            string safeCol1 = $"`{columnNames[0].Trim()}`";
            string safeCol2 = $"`{columnNames[1].Trim()}`";


            using (MySqlConnection connection = new MySqlConnection(connectionString))
            {
                connection.Open();
                // 使用转义后的安全表名/列名拼接SQL
                string query = $"SELECT COUNT(1) FROM {safeTableName} WHERE {safeCol1} = @Value1 AND {safeCol2} = @Value2";
                using (MySqlCommand command = new MySqlCommand(query, connection)) // 增加using释放command资源
                {
                    // 原值参数化部分保留，继续防注入
                    command.Parameters.AddWithValue("@Value1", value1 ?? DBNull.Value); // 修复：处理value1为null的情况
                    command.Parameters.AddWithValue("@Value2", value2 ?? DBNull.Value); // 修复：处理value2为null的情况
                    int count = Convert.ToInt32(command.ExecuteScalar() ?? 0); // 修复：处理ExecuteScalar返回null的情况
                    return count > 0;
                }
            }
        }
        private void tabControl1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabControl1.SelectedIndex == 1)
            {
                // 执行列宽/格式设置
                SetSpacerParaFormat();
            }
        }
        /// <summary>
        /// 
        /// </summary>
        private void SetSpacerParaFormat()
        {
            if (SpacerPara.Columns.Count == 0) return; // 无数据时跳过

            SpacerPara.TopLeftHeaderCell.Value = "安装个数";
            SpacerPara.RowHeadersWidth = 120;
            if (SpacerPara.Rows.Count > 0)
            {
                SpacerPara.Rows[0].HeaderCell.Value = "该档最小线长m";
            }

            List<string> myStringArray = new List<string> { "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "备注" };
            // 【新增4】防护：列数匹配才设置HeaderText
            if (SpacerPara.Columns.Count == myStringArray.Count)
            {
                for (int i = 0; i < myStringArray.Count; i++)
                {
                    SpacerPara.Columns[i].HeaderText = myStringArray[i];
                }
            }

            // 强制设置列宽（关闭自动适配）
            SpacerPara.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            foreach (DataGridViewColumn column in SpacerPara.Columns)
            {
                column.SortMode = DataGridViewColumnSortMode.NotSortable; // 先禁止排序
                column.Width = Math.Max(column.Width, 30); // 先设最小宽度30
            }
            SpacerPara.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells); // 再自动适配内容
            SpacerPara.ClearSelection();
        }
        public static double CalculateAngle(double H1, double H2, double span)
        {
            double h = Math.Abs(H1 - H2);            
            double tangent = h / span;// 计算正切值（对边/邻边）            
            double angleInRadians = Math.Atan(tangent);// 计算反正切值（弧度），再转换为角度
            double angleInDegrees = angleInRadians * (180 / Math.PI);
            return angleInDegrees;
        }


        private void 关于操作流程ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            
            string processFormName = "操作流程与注意事项";
            string lblProcess =
                $"1.第1步需向界面中【MXB】导入标准的MXB文件(.xls格式)，其表头行内容必须与本界面中MXB表头行完全一致。该MXB文件可从道亨排杆软件选择“安徽院（安全系数）”模板生成。" +
                $"\r\n" +
                $"\r\n2.如无标准的MXB文件，则请右键导出界面中的【MXB】内容，手动填写后再导入。" +
                $"\r\n" +
                $"\r\n3.导入MXB文件时，程序逻辑为优先检查第一个工作表，再查找是否有名为“MXB”的工作表，如其表头行与本界面中【MXB】表头行完全一致，则将数据导入【MXB】界面，否则弹出提醒。" +
                $"\r\n" +
                $"\r\n4.MXB导入成功后程序会自动检查数据格式，表头行变绿则说明该列无格式错误(但不代表内容一定没有错误)；表头行变红则说明该列有错误；表头行颜色不变则说明未检查该列。" +
                $"\r\n" +
                $"\r\n5.本程序提供批量设置绝缘子参数和跳线串参数的功能，建议选择最常用型号，请注意所有的耐张塔(包括构架)都统一按照界面数据设置了跳线串，如有部分特殊型号的绝缘子或跳线串设置，可在生成的“本工程杆塔明细表中间成果”中修改。" +
                $"\r\n" +
                $"\r\n6.本程序具有标注导线悬垂串需加装预绞丝护线条的塔位的功能，可通过修改【工程参数】右侧“预绞丝护线条加装原则”实现。" +
                $"\r\n" +
                $"\r\n7.生成“本工程杆塔明细表中间成果”后，请检查所有耐张串必须为数据库中标准串型方可进入生成明细表的第2步，实现扣除耐张串长后的导线间隔棒精确计算。" +
                $"\r\n" +
                $"\r\n8.本界面【工程参数】的“基本参数”、“防振锤安装方案”无法修改，需回到软件主界面中修改后再打开本界面。" +
                $"\r\n" +
                $"\r\n9.为便于计算和统计，强烈建议排杆时全部导地线、金具串、绝缘子均使用数据库标准型号。";
            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }

        private void 关于MXB的导入ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "MXB注意事项";
            string lblProcess =
                $"1.向界面中【MXB】导入的文件必须是excel，且其表头行内容必须与本界面中MXB表头行完全一致。" +
                $"\r\n" +
                $"\r\n2.界面中【MXB】允许右键【删除】删除整行，但考虑明细表的连续性，请慎用删除键，尤其不建议删除中间某行。" +
                $"\r\n" +
                $"\r\n3.界面中【MXB】允许右键保存数据，以备再次打开软件时使用。" ;
            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }

    }
}
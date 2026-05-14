using DevExpress.XtraEditors;
using MySql.Data.MySqlClient;
using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.IO;
using System.Reflection;
using System.Data.OleDb;//连接本地access数据库需要使用这个命名空间
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;
using OHLD.Common;
using OHLD.UI;
using OHLD.Model;
using OHLD.Model.Structure;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.ComponentModel;
using System.Threading;

namespace OHLD

{
    public partial class OverHLDesign : XtraForm
    {
        public static List<string> GTMXBHeader = new List<string> {"杆塔编号", "塔位里程m", "塔位高程m", "杆塔型式", "杆塔呼高m", "桩号", "档距m", "参考线长m", "不含耐张串线长m", "水平档距m",
                        "垂直档距m", "施工基面m", "耐张段长度/代表档距m", "转角度数", "接地型式", "导线金具串型", "导线金具串数", "导线绝缘子材质", "导线绝缘子型号", "导线绝缘子每肢片数",
                        "跳线金具串型", "跳线金具串数量", "跳线绝缘子材质", "跳线绝缘子型号", "跳线绝缘子每肢片数", "地线金具串型", "地线金具串数量", "地线绝缘子材质", "地线绝缘子型号", "地线绝缘子每肢片数",
                        "悬垂串重锤片数", "跳线串重锤片数", "导地线接头", "导线间隔棒数", "导线防振锤数", "地线防振锤数", "交叉跨越物", "气象区", "导线型号", "地线型号",
                        "总相数", "转角/度", "转角/分", "转角/秒", "导线安全系数", "地线安全系数","单侧垂直档距m"};
        public int col_GTMXBHeader = GTMXBHeader.Count;

        public static List<string> OPGWMXBHeader = new List<string> 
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
        public int col_OPGWMXBHeader = OPGWMXBHeader.Count;



        //表格工具
        private OleExcel excelUtil = new OleExcel();
        public static string Cloud { get; set; }//定义一个字符串变量，用于存放云数据库中表名
        //private OHLD.UI.ProgressBarForm progressForm = new OHLD.UI.ProgressBarForm();
        public static string Tablename = "";
        public OverHLDesign()
        {
            InitializeComponent();
        }
        private DataGridView dgvGoldTool;//定义一个全局变量，因为两个地方都要用
        // 等待提示框对象（全局，方便跨方法关闭）
 
        private bool isInitializing = false;//防止触发其他方法
        private void zhuangtailan()//下方状态栏
        {
            StatusStrip statusBar = new StatusStrip();
            statusBar.Dock = DockStyle.Bottom;
            statusBar.Font = new Font("Microsoft Sans Serif", 10f, FontStyle.Regular);  

            // 第一栏：日期时间（左对齐）
            ToolStripStatusLabel lblDateTime = new ToolStripStatusLabel();
            lblDateTime.Text = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
            lblDateTime.TextAlign = ContentAlignment.MiddleLeft;

            // 第二栏：公司名称（居中）
            ToolStripStatusLabel lblCompany = new ToolStripStatusLabel();
            lblCompany.Text = "电网工程数字化中心";
            lblCompany.TextAlign = ContentAlignment.MiddleCenter;
            lblCompany.Spring = true; // 自动扩展

            // 第三栏：设计人（右对齐）
            ToolStripStatusLabel lblDesigner = new ToolStripStatusLabel();
            lblDesigner.Text = $"设计人: {Global.Username}";
            lblDesigner.TextAlign = ContentAlignment.MiddleRight;

            // 添加所有标签
            statusBar.Items.AddRange(new ToolStripItem[] {
            lblDateTime, lblCompany, lblDesigner
            });

                // 添加到窗体
                this.Controls.Add(statusBar);

                // 定时刷新时间
                System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
                timer.Interval = 1000;
                timer.Tick += (s, e) => lblDateTime.Text = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                timer.Start();
            }

        private void OverHLDesignForm_Load(object sender, EventArgs e)//界面打开时需要加载的内容
        {
            DataGridViewHelper.EnableDoubleBuffering(this.SpacerPara);// 打开双缓冲区，使得datagridview刷新速度更快
            //designer.Text = Global.Username; //显示管理员名字，以便上传的时候把名字放到数据库里，好知道到底是谁上传的
            zhuangtailan(); //下方状态栏
            if(Global.AdministratorOrNot==1|| Global.AdministratorOrNot == 2)
                DatabaseManagement.Visible= true;
            else
                DatabaseManagement.Visible = false;

            ProjPhase.Maximum = 12;
            ProjPhase.Minimum = 1;

            ProjWire.Maximum = 8;//设置分裂数最大最小值
            ProjWire.Minimum = 1;
            ProjGroundwire.Maximum = 4;//设置地线最大最小值
            ProjGroundwire.Minimum = 0;
            ProjOpgw.Maximum = 4;//设置光缆数最大最小值
            ProjOpgw.Minimum = 0;

            ProjWiremargin.Minimum = 1;//设置线长裕度最大最小值
            ProjWiremargin.Maximum = 2;
            ProjWiremargin.Increment = 0.001M;//每次增减0.001
            ProjWiremargin.DecimalPlaces = 3;//3位小数

            ProjPage.Maximum = 20;//设置明细表页数最大最小值
            ProjPage.Minimum = 1;

            ProjSpacer.Items.Add("是");
            ProjSpacer.Items.Add("否");

            ProjStrmargin.Minimum = 1;//设置绝缘子重量裕度最大最小值
            ProjStrmargin.Maximum = 3;
            ProjStrmargin.Increment = 0.1M;//每次增减0.1
            ProjStrmargin.DecimalPlaces = 1;//一位小数

            OpgwStrainsection.Minimum = 2000;//设置光缆耐张段最大最小值，不能太小，万一比某档距还小就可能会出错
            OpgwStrainsection.Maximum = 8000;

            OpgwClamp.Minimum = 1;//设置光缆夹具最大最小值
            OpgwClamp.Maximum = 2;
            OpgwClamp.Increment = 0.5M;//每次增减0.001
            OpgwClamp.DecimalPlaces = 1;//3位小数

            OpgwMargin.Minimum = 1;//设置光缆线长裕度最大最小值
            OpgwMargin.Maximum = 2;
            OpgwMargin.Increment = 0.001M;//每次增减0.001
            OpgwMargin.DecimalPlaces = 3;//3位小数

            isInitializing = true; // 标记初始化开始，防止触发其他方法
            string query = "SELECT DISTINCT Voltage FROM voltageid";
            Common.MySqlHelper.FillComboBoxFromMySql(query, ProjVoltage, "Voltage",Global.SQLConnectionString);// 连接云端数据库voltageid表，将其中电压等级赋值给ComboBox：ProjVoltage

            query = "SELECT DISTINCT averageSubspan FROM spacer ORDER BY averageSubspan ASC";
            Common.MySqlHelper.FillComboBoxFromMySql(query, SpacerAvgSpan, "averageSubspan", Global.SQLConnectionString);// 连接云端数据库voltageid表，将其中跳线长度赋值给ComboBox：ProjTx

            // 1连接本地数据库form_projectinform表填，写入工程基本参数
            query = "SELECT * FROM form_projinform WHERE ID = 2";
            ProjInform projinform = Global.dbProject.GetDataTable(query, null).ToSingleModel<ProjInform>();

            ProjName.Text = projinform.ProjName;
            ProjNum.Text = projinform.ProjNum;//工程号
            ProjVoltage.Text = projinform.ProjVoltage.ToString();//工程电压等级

            query = "SELECT DISTINCT Circuit FROM voltageid WHERE Voltage = @Voltage ORDER BY Circuit ASC";
            var parameters = new List<MySqlParameter> { new MySqlParameter("@Voltage", ProjVoltage.Text.Trim()) };
            Common.MySqlHelper.FillComboBoxFromMySql(query, ProjCircuit, "Circuit", Global.SQLConnectionString, parameters.ToArray());// 连接云端数据库voltageid表，将其中回路数赋值给ComboBox：ProjCircuit
            ProjCircuit.Text = projinform.ProjCircuit.ToString();//工程回路数

            query = "SELECT DISTINCT TxLength FROM voltageid ORDER BY TxLength ASC";
            Common.MySqlHelper.FillComboBoxFromMySql(query, ProjTx, "TxLength", Global.SQLConnectionString);// 连接云端数据库voltageid表，将其中跳线长度赋值给ComboBox：ProjTx
            ProjWire.Text = projinform.ProjWire.ToString();//工程导线分裂数
            isInitializing = false; // 标记初始化完成

            ProjPhase.Text = projinform.ProjPhase.ToString();//工程总相极数            
            ProjGroundwire.Text = projinform.ProjGroundwire.ToString();//工程地线根数
            ProjOpgw.Text = projinform.ProjOpgw.ToString();//工程光缆根数
            ProjWiremargin.Text = projinform.ProjWiremargin.ToString();//工程线长损耗裕度
            ProjTx.Text = projinform.ProjTx.ToString();//工程跳线长度
            ProjSpacer.Text = projinform.ProjSpacer.ToString();//是否安装间隔棒
            ProjPage.Text = projinform.ProjPage.ToString();//明细表说明页数
            ProjStrmargin.Text = projinform.ProjStrmargin.ToString();//工程金具串重裕度
            ProjAbstract.Text = projinform.ProjAbstract.ToString();//工程概况

            // 2连接本地数据库form_anti_vibration_hammer表，填写防振锤参数
            query = "SELECT * FROM form_anti_vibration_hammer WHERE ID = 2"; // 连接本地数据库form_anti_vibration_hammer表，填写防振锤参数
            AntiVibrationHammer antivibrationhammer = Global.dbProject.GetDataTable(query, null).ToSingleModel<AntiVibrationHammer>();

            WireSpan01.Text = antivibrationhammer.WireSpan01.ToString();//导线档距1
            WireSpan02.Text = antivibrationhammer.WireSpan02.ToString();//导线档距2
            WireSpan03.Text = antivibrationhammer.WireSpan03.ToString();//导线档距3
            WireSpan04.Text = antivibrationhammer.WireSpan04.ToString();//导线档距4
            WireSpan05.Text = antivibrationhammer.WireSpan05.ToString();//导线档距5

            BWireSpan01.Text = antivibrationhammer.BWireSpan01.ToString();//地线档距1
            BWireSpan02.Text = antivibrationhammer.BWireSpan02.ToString();//地线档距2
            BWireSpan03.Text = antivibrationhammer.BWireSpan03.ToString();//地线档距3
            BWireSpan04.Text = antivibrationhammer.BWireSpan04.ToString();//地线档距4
            BWireSpan05.Text = antivibrationhammer.BWireSpan05.ToString();//地线档距5

            OWireSpan01.Text = antivibrationhammer.OWireSpan01.ToString();//光缆档距1
            OWireSpan02.Text = antivibrationhammer.OWireSpan02.ToString();//光缆档距2
            OWireSpan03.Text = antivibrationhammer.OWireSpan03.ToString();//光缆档距3
            OWireSpan04.Text = antivibrationhammer.OWireSpan04.ToString();//光缆档距4
            OWireSpan05.Text = antivibrationhammer.OWireSpan05.ToString();//光缆档距5
            SpacerAvgSpan.Text = antivibrationhammer.SpacerAvgSpan.ToString();//间隔棒平均次档距

            //// 连接云端数据库jiangbaz表，填写导线间隔棒次档距相关参数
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
            MySqlParameter[] sqlParams = new[] { new MySqlParameter("@AvgSpan", MySqlDbType.Double) { Value = avgSpanValue } };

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
            SpacerPara.RowHeadersWidth = 130;

            List<string> myStringArray = new List<string> { "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "备注" };
            for (int i = 0; i < myStringArray.Count; i++)
            {SpacerPara.Columns[i].HeaderText = myStringArray[i];}
            SpacerPara.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells);// 先自动调整列宽
            foreach (DataGridViewColumn column in SpacerPara.Columns)//不允许按列排序
            {
                column.Width = Math.Max(column.Width, 30); // 设置最小宽度为30
                column.SortMode = DataGridViewColumnSortMode.NotSortable; 
            }
            SpacerPara.ClearSelection(); //清除蓝色选中行

            // 3连接本地数据库form_opgw表，填写光缆相关参数
            query = "SELECT * FROM form_opgw WHERE ID = 2"; // 连接本地数据库form_opgw表，填写光缆相关参数
            Opgw opgw = Global.dbProject.GetDataTable(query, null).ToSingleModel<Opgw>();
            OpgwStrainsection.Text = opgw.OpgwStrainsection.ToString();
            OpgwGroundarm.Text = opgw.OpgwGroundarm.ToString();
            OpgwClamp.Text = opgw.OpgwClamp.ToString();
            OpgwMargin.Text = opgw.OpgwMargin.ToString();
            OpgwName.Text = opgw.OpgwName.ToString();

            ProjVoltage.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            ProjCircuit.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            ProjSpacer.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            SpacerAvgSpan.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
        }

        private void ProjVoltage_SelectedIndexChanged(object sender, EventArgs e)// 电压等级按钮的改变，需要改变总相\极数、常用导线分裂数、跳线长度、最大耐张塔头高度、单侧地线横担长度、爬电距离。
        {
            if (isInitializing) return; // 忽略加载时的触发
            Global.Config.ProInf.ProjVoltage = ProjVoltage.Text;//参数变化，则需要重新调整全局变量数值
            ProjCircuit.Items.Clear();//清空下拉选项，建立新的下拉选项
            string query = "SELECT DISTINCT Circuit FROM voltageid WHERE Voltage = @voltage ORDER BY Circuit ASC";
            using (MySqlConnection connection01 = new MySqlConnection(Global.SQLConnectionString))
            {
                MySqlCommand comm01 = new MySqlCommand(query, connection01);
                try
                {
                    connection01.Open();
                    comm01.Parameters.AddWithValue("@voltage", ProjVoltage.Text);
                    using (MySqlDataReader dr1 = comm01.ExecuteReader())
                    {
                        while (dr1.Read())
                        {                            
                            // 输出查询结果
                            ProjCircuit.Items.Add(dr1["Circuit"]);
                            ProjCircuit.Text = ProjCircuit.Items[0].ToString();
                            Global.Config.ProInf.ProjCircuit = Convert.ToByte(ProjCircuit.Text);//参数变化，则需要重新调整全局变量数值
                        }
                    }
                }
                catch (MySqlException ex01)
                {
                    MessageBox.Show($"回路数出错：{ex01.Message}");
                }
                finally
                {
                    comm01.Cancel(); // 在close前调用cancel,防止数据库连接超时报错！！！
                }
            }
            query = $"SELECT PhaseOfCircuit,WireSplitsNumber,TxLength,TowerHead,GroundArmLeng FROM voltageid WHERE Voltage = @Voltage AND Circuit = @Circuit";
            var parameters01 = new List<MySqlParameter>
            {
                new MySqlParameter("@Voltage", ProjVoltage.Text.Trim()),
                new MySqlParameter("@Circuit", ProjCircuit.Text.Trim())
            };
            Voltageid voltageid = Global.dbSystem.GetDataTable(query, parameters01.ToArray()).ToSingleModel<Voltageid>();
            ProjPhase.Value = Convert.ToInt16(voltageid.PhaseOfCircuit.ToString()) * Convert.ToInt16(ProjCircuit.Text);
            ProjWire.Value = Convert.ToByte(voltageid.WireSplitsNumber.ToString());
            ProjTx.Text = voltageid.TxLength.ToString();
            OpgwGroundarm.Text = voltageid.GroundArmLeng.ToString();

            Global.Config.ProInf.ProjPhase = Convert.ToInt16(ProjPhase.Value);//参数变化，则需要重新调整全局变量数值
            Global.Config.ProInf.ProjWire = Convert.ToInt16(ProjWire.Value);//参数变化，则需要重新调整全局变量数值
            Global.Config.ProInf.ProjTx = Convert.ToInt16(ProjTx.Text);//参数变化，则需要重新调整全局变量数值
            Global.Config.OPGW.OpgwGroundarm = Convert.ToDouble(OpgwGroundarm.Text);//参数变化，则需要重新调整全局变量数值
        }
        private void ProjCircuit_SelectedIndexChanged(object sender, EventArgs e)// 回路数按钮的改变，需要改变总相\极数、最大耐张塔头高度、单侧地线横担长度。
        {
            if (isInitializing) return; // 忽略加载时的触发
            string query = $"SELECT PhaseOfCircuit,TowerHead,GroundArmLeng FROM voltageid WHERE Voltage = @Voltage AND Circuit = @Circuit";
            var parameters01 = new List<MySqlParameter>
            {
                new MySqlParameter("@Voltage", ProjVoltage.Text.Trim()),
                new MySqlParameter("@Circuit", ProjCircuit.Text.Trim())
            };
            Voltageid voltageid = Global.dbSystem.GetDataTable(query, parameters01.ToArray()).ToSingleModel<Voltageid>();
            ProjPhase.Value = Convert.ToInt16(voltageid.PhaseOfCircuit.ToString()) * Convert.ToInt16(ProjCircuit.Text);
            OpgwGroundarm.Text = voltageid.GroundArmLeng.ToString();
        }

        private void ProjWire_ValueChanged(object sender, EventArgs e)// 导线分裂数的改变，需要改变是否安装间隔棒。
        {
            if (isInitializing) return; // 忽略加载时的触发
            if (ProjWire.Value == 1)
            {ProjSpacer.Text = "否";}
            else
            {ProjSpacer.Text = "是";}
        }

        private void SpacerAvgSpan_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isInitializing) return; // 忽略加载时的触发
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
            string query = @"SELECT N1,N2,N3,N4,N5,N6,N7,N8,N9,N10,N11,N12,N13,N14,N15,N16,N17,N18,N19,N20,N21,N22,N23,N24,N25,N26,N27,remark 
                 FROM spacer WHERE averageSubspan = @AvgSpan";

            // 4. 构造MySQL参数：显式指定Double类型（匹配数据库数值字段，避免类型转换问题）
            MySqlParameter[] sqlParams = new[] { new MySqlParameter("@AvgSpan", MySqlDbType.Double) { Value = avgSpanValue } };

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
            SpacerPara.RowHeadersWidth = 130;
            List<string> myStringArray = new List<string> { "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11", "12", "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24", "25", "26", "27", "备注" };
            for (int i = 0; i < myStringArray.Count; i++)
            { SpacerPara.Columns[i].HeaderText = myStringArray[i]; }
        }

        private void OverHLDesign_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中
        {
            // 弹出确认对话框
            DialogResult result01 = MessageBox.Show("退出前是否保存界面上的数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            
            switch (result01)
            {
                case DialogResult.Yes:
                    // 执行保存操作
                string query = @"UPDATE form_projinform 
                                SET projAbstract = @pabstract,ProjName = @pname,ProjNum = @pnum,
                                ProjVoltage = @pvoltage,ProjCircuit = @pcircuit,ProjPhase = @pph,
                                ProjWire = @pwire,ProjGroundwire = @pgroundwire,ProjOpgw = @popgw,
                                ProjWiremargin = @pwireyd,ProjTx = @ptx,ProjSpacer = @pspacer,
                                ProjPage = @ProjPage,ProjStrmargin = @ProjStrmargin 
                                WHERE ID = 2";//载入工程数据到本地数据库。
                using (OleDbConnection conn2 = new OleDbConnection(Global.LocalConnectionString))
                {
                    OleDbCommand cmd = new OleDbCommand(query, conn2);

                    cmd.Parameters.AddWithValue("@pabstract", ProjAbstract.Text); 
                    cmd.Parameters.AddWithValue("@pname", ProjName.Text);
                    cmd.Parameters.AddWithValue("@pname", ProjNum.Text);
                    cmd.Parameters.AddWithValue("@pvoltage", ProjVoltage.Text);
                    cmd.Parameters.AddWithValue("@pcircuit", ProjCircuit.Text);
                    cmd.Parameters.AddWithValue("@pph", ProjPhase.Text);
                    cmd.Parameters.AddWithValue("@pwire", ProjWire.Value);
                    cmd.Parameters.AddWithValue("@pgroundwire", ProjGroundwire.Value);
                    cmd.Parameters.AddWithValue("@popgw", ProjOpgw.Value);
                    cmd.Parameters.AddWithValue("@pwireyd", ProjWiremargin.Text);
                    cmd.Parameters.AddWithValue("@ptx", ProjTx.Text);
                    cmd.Parameters.AddWithValue("@pspacer", ProjSpacer.Text);
                    cmd.Parameters.AddWithValue("@ProjPage", ProjPage.Value);
                    cmd.Parameters.AddWithValue("@ProjStrmargin", ProjStrmargin.Text);

                    conn2.Open(); // 打开ACCESS数据库
                    int result = cmd.ExecuteNonQuery();
                    conn2.Close();
                }

                query = "UPDATE form_anti_vibration_hammer SET " +
                    "WireSpan01 = @dd1,WireSpan02 = @dd2,WireSpan03 = @dd3,WireSpan04 = @dd4,WireSpan05 = @dd5," +
                    "BWireSpan01 = @bd1,BWireSpan02 = @bd2,BWireSpan03 = @bd3,BWireSpan04 = @bd4,BWireSpan05 = @bd5," +
                    "OWireSpan01 = @od1,OWireSpan02 = @od2,OWireSpan03 = @od3,OWireSpan04 = @od4,OWireSpan05 = @od5,SpacerAvgSpan = @SpacerAvgSpan WHERE ID = 2";//载入工程数据中的金具串重裕度到本地数据库
                using (OleDbConnection conn2 = new OleDbConnection(Global.LocalConnectionString))
                {
                    OleDbCommand cmd = new OleDbCommand(query, conn2);

                    cmd.Parameters.AddWithValue("@dd1", WireSpan01.Value);
                    cmd.Parameters.AddWithValue("@dd2", WireSpan02.Value);
                    cmd.Parameters.AddWithValue("@dd3", WireSpan03.Value);
                    cmd.Parameters.AddWithValue("@dd4", WireSpan04.Value);
                    cmd.Parameters.AddWithValue("@dd5", WireSpan05.Value);

                    cmd.Parameters.AddWithValue("@bd1", BWireSpan01.Value);
                    cmd.Parameters.AddWithValue("@bd2", BWireSpan02.Value);
                    cmd.Parameters.AddWithValue("@bd3", BWireSpan03.Value);
                    cmd.Parameters.AddWithValue("@bd4", BWireSpan04.Value);
                    cmd.Parameters.AddWithValue("@bd5", BWireSpan05.Value);

                    cmd.Parameters.AddWithValue("@od1", OWireSpan01.Value);
                    cmd.Parameters.AddWithValue("@od2", OWireSpan02.Value);
                    cmd.Parameters.AddWithValue("@od3", OWireSpan03.Value);
                    cmd.Parameters.AddWithValue("@od4", OWireSpan04.Value);
                    cmd.Parameters.AddWithValue("@od5", OWireSpan05.Value);
                    cmd.Parameters.AddWithValue("@SpacerAvgSpan", SpacerAvgSpan.Text);

                    conn2.Open(); // 打开ACCESS数据库
                    int result = cmd.ExecuteNonQuery();
                    conn2.Close();
                }

                    query = @"UPDATE form_opgw 
                            SET OpgwStrainsection = @o_strainsection, OpgwGroundarm = @o_groundarm, 
                                OpgwClamp = @o_clamp, OpgwMargin = @o_margin, OpgwName = @o_name 
                            WHERE ID = 2";//载入工程数据中的金具串重裕度到本地数据库
                    try// 优化2：数据库操作增加try-catch，捕获异常避免程序崩溃，便于问题排查
                    {
                        using (OleDbConnection conn2 = new OleDbConnection(Global.LocalConnectionString))
                        {
                            using (OleDbCommand cmd = new OleDbCommand(query, conn2))// 优化3：OleDbCommand用using包裹，自动释放资源（核心规范点）
                            {
                                // 优化4：UI输入做空值处理（空字符串转DBNull，适配Access数据库，避免类型不匹配）
                                // 优化5：显式指定参数类型（比AddWithValue更稳定，OleDb类型推断更准确）
                                cmd.Parameters.Add("@o_strainsection", OleDbType.VarChar).Value = string.IsNullOrWhiteSpace(OpgwStrainsection.Text) ? DBNull.Value : (object)OpgwStrainsection.Text.Trim();//最大耐张段长度m
                                cmd.Parameters.Add("@o_groundarm", OleDbType.VarChar).Value = string.IsNullOrWhiteSpace(OpgwGroundarm.Text) ? DBNull.Value : (object)OpgwGroundarm.Text.Trim();//单侧地线横担长度m
                                cmd.Parameters.Add("@o_clamp", OleDbType.VarChar).Value = string.IsNullOrWhiteSpace(OpgwClamp.Text) ? DBNull.Value : (object)OpgwClamp.Text.Trim();//引下夹具间距m
                                cmd.Parameters.Add("@o_margin", OleDbType.VarChar).Value = string.IsNullOrWhiteSpace(OpgwMargin.Text) ? DBNull.Value : (object)OpgwMargin.Text.Trim();//光缆线长裕度
                                cmd.Parameters.Add("@o_name", OleDbType.VarChar).Value = string.IsNullOrWhiteSpace(OpgwName.Text) ? DBNull.Value : (object)OpgwName.Text.Trim();//光缆盘号前缀

                                conn2.Open(); // 打开ACCESS数据库
                                int result = cmd.ExecuteNonQuery();
                                // 优化6：删除手动Close()，using会自动关闭/释放连接（核心规范点）
                                // 可选：打印执行结果，便于调试（正式环境可注释）
                                // Console.WriteLine($"更新form_opgw表，受影响行数：{result}");
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        // 优化7：捕获异常，给出友好提示+记录异常信息（避免程序崩溃，便于排查问题）
                        MessageBox.Show($"更新光缆金具数据失败：{ex.Message}", "操作失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        // 可选：写入日志（如果项目有日志组件，推荐添加）
                        // LogHelper.Error("更新form_opgw表异常", ex);
                    }

                    break;
                case DialogResult.Cancel:
                    // 取消关闭操作
                    e.Cancel = true;
                    return;
            }
        }
        private void Proj_para_out_Click(object sender, EventArgs e)//将界面上的工程参数导出到Excel表中
        {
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
                xlWorkBook = xlApp.Workbooks.Add();
                xlWorkSheet = xlWorkBook.Sheets["Sheet1"];
                xlWorkSheet.Name = "参数设置";

                ExcelUnchangingParaSet(xlApp, xlWorkSheet);//表格的格式处理和不变化内容填写
                ExcelBasicParaSet(xlWorkSheet);//工程基本参数内容填写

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
                ExcelHelper.SetCellValue(xlWorkSheet, 7, 7, SpacerAvgSpan.Text); 
                if (ProjSpacer.Text == "是")//导线间隔棒参数
                {
                    ExcelHelper.SetRangeValue(xlWorkSheet, 8, 5, SpacerPara.Rows.Count + 1, 27, DataGridViewHelper.PutOutArr(SpacerPara, 27));//将二维数组中的数据导入到Excel工作表中，这样速度最快
                }

                string[,] arrCANS5 = new string[1, 11] { { OpgwStrainsection.Text,  OpgwGroundarm.Text, "", "", OpgwClamp.Text, "", "", OpgwMargin.Text, "", "", OpgwName.Text } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 13, 4, 1, 11, arrCANS5);


                xlApp.Visible = true;
                releaseObject(xlWorkSheet);
                releaseObject(xlWorkBook);
                releaseObject(xlApp);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导出出错：{ex.Message}");
            }
            finally
            {
                // 强制垃圾回收
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        public static void releaseObject(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                Marshal.ReleaseComObject(obj);
            }
            obj = null;
        }
        public static async Task ChangeColorTemporarily(Control control)
        {
            if (control == null) return;

            // 处理ComboBox的特殊情况
            if (control is System.Windows.Forms.ComboBox comboBox)
            {
                comboBox.DrawMode = DrawMode.OwnerDrawFixed;
                comboBox.DrawItem += (sender, e) =>
                {
                    e.DrawBackground();
                    using (Brush brush = new SolidBrush(comboBox.ForeColor))
                    {
                        e.Graphics.DrawString(comboBox.GetItemText(comboBox.Items[e.Index]),
                                            e.Font,
                                            brush,
                                            e.Bounds);
                    }
                };
            }

            var originalColor = control.ForeColor;
            control.ForeColor = Color.Red;
            control.Refresh();

            await Task.Delay(3000);

            control.ForeColor = originalColor;
            control.Refresh();
        }

        private void Proj_para_in_Click(object sender, EventArgs e)//将excel表中的工程数据导入到界面上
        {
            string sheetName = "参数设置";
            // 1. 先弹出确认-取消提示框
            DialogResult confirmResult = MessageBox.Show(
                $"请准备包含表名为【{sheetName}】的excel文件\r\n是否继续选择文件？",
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
                Title = $"请选择包含【{sheetName}】名称的excel文件",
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
            Excel.Worksheet xlWorkSheet = null;
            string excelFilePath = openFileDialog.FileName;
            try
            {
                xlApp = new Excel.Application();
                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                // 检查参数设置工作表是否存在
                bool sheetExists = false;
                foreach (Excel.Worksheet sheet in xlWorkBook.Sheets)
                {
                    if (sheet.Name == sheetName)
                    {
                        sheetExists = true;
                        break;
                    }
                }
                if (!sheetExists)
                {
                    MessageBox.Show($"Excel文件中未找到名为【{sheetName}】的工作表！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    xlWorkBook.Close(false);
                    xlApp.Quit();
                    return;
                }

                xlWorkSheet = xlWorkBook.Sheets["参数设置"] as Excel.Worksheet;
                if (xlWorkSheet != null)
                {
                    object cellValue = null;
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 2, 2);//工程名称
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    { 
                        ProjName.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 3, 2);//工程号
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjNum.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 4, 2);//工程电压等级
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjVoltage.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 5, 2); //回路数
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjCircuit.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 6, 2); //总相（极）数
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjPhase.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 7, 2); //导线分裂数
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjWire.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 8, 2); //地线数
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjGroundwire.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 9, 2); //光缆根数
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjOpgw.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 10, 2); //线长损耗裕度
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjWiremargin.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 11, 2); //跳线计算长度(m)
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjTx.Text = Convert.ToString(cellValue);
                    }

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 12, 2); //是否安装间隔棒
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjSpacer.Text = Convert.ToString(cellValue);
                    }
                    
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 13, 2);// 明细表前的说明页数
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjPage.Text = Convert.ToString(cellValue);
                    }
                    
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 14, 2);// 串重裕度
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjStrmargin.Text = Convert.ToString(cellValue);
                    }
                    
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 15, 2);// 工程概况
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        ProjAbstract.Text = Convert.ToString(cellValue);
                    }
                    // ========== 防振锤档距相关 ==========

                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 3, 7);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        WireSpan01.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 3, 10);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        WireSpan02.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 3, 13);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        WireSpan03.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 3, 16);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        WireSpan04.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 3, 19);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        WireSpan05.Text = Convert.ToString(cellValue);
                    }

                    // 地线档距系列
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 4, 7);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        BWireSpan01.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 4, 10);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        BWireSpan02.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 4, 13);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        BWireSpan03.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 4, 16);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        BWireSpan04.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 4, 19);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        BWireSpan05.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 5, 7);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OWireSpan01.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 5, 10);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OWireSpan02.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 5, 13);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OWireSpan03.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 5, 16);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OWireSpan04.Text = Convert.ToString(cellValue);
                    }
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 5, 19);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OWireSpan05.Text = Convert.ToString(cellValue);
                    }

                    // 间隔棒平均次档距
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 7, 7);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        SpacerAvgSpan.Text = Convert.ToString(cellValue);
                    }
                    // 光缆允许最大耐张段长
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 13, 4);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OpgwStrainsection.Text = Convert.ToString(cellValue);
                    }

                    // 单侧地线横担长
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 13, 5);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OpgwGroundarm.Text = Convert.ToString(cellValue);
                    }
                    // 引下夹具间距
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 13, 8);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OpgwClamp.Text = Convert.ToString(cellValue);
                    }
                    // 光缆线长裕度
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 13, 11);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OpgwMargin.Text = Convert.ToString(cellValue);
                    }
                    // 光缆盘号前缀
                    cellValue = ExcelHelper.GetCellValue(xlWorkSheet, 13, 14);
                    if (!MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        OpgwName.Text = Convert.ToString(cellValue);
                    }

                    MessageBox.Show("已完成导入");
                }
                xlWorkBook.Close(false);
                xlApp.Quit();
            }
            catch (Exception ex01)
            {
                MessageBox.Show($"数据输入出错：{ex01.Message}");
            }
        }
        private async void Proj_para_init_Click(object sender, EventArgs e)
        {
            // 立即禁用界面，防止重复点击
            Proj_para_init.Enabled = false;
            Cursor = Cursors.WaitCursor;

            try
            {
                ChangeTextColor(groupBox2);
                Jinyong();

                // ==============================================
                // 优化 1：一次性读取所有本地数据（只连一次库）
                // ==============================================
                var projInformTask = Task.Run(() =>
                    Global.dbProject.GetDataTable("SELECT * FROM form_projinform WHERE ID=1", null).ToSingleModel<ProjInform>()
                );
                var hammerTask = Task.Run(() =>
                    Global.dbProject.GetDataTable("SELECT * FROM form_anti_vibration_hammer WHERE ID=1", null).ToSingleModel<AntiVibrationHammer>()
                );
                var opgwTask = Task.Run(() =>
                    Global.dbProject.GetDataTable("SELECT * FROM form_opgw WHERE ID=1", null).ToSingleModel<Opgw>()
                );

                // 并行等待全部完成
                await Task.WhenAll(projInformTask, hammerTask, opgwTask);

                ProjInform projinform = projInformTask.Result;
                AntiVibrationHammer antivibrationhammer = hammerTask.Result;
                Opgw opgw = opgwTask.Result;

                // ==============================================
                // 优化 2：一次性赋值 UI（不触发多次刷新）
                // ==============================================
                ProjName.Text = projinform.ProjName;
                ProjNum.Text = projinform.ProjNum;
                ProjVoltage.Text = projinform.ProjVoltage;
                ProjCircuit.Text = projinform.ProjCircuit.ToString();
                ProjPhase.Text = projinform.ProjPhase.ToString();
                ProjWire.Text = projinform.ProjWire.ToString();
                ProjGroundwire.Text = projinform.ProjGroundwire.ToString();
                ProjOpgw.Text = projinform.ProjOpgw.ToString();
                ProjWiremargin.Text = projinform.ProjWiremargin.ToString();
                ProjTx.Text = projinform.ProjTx.ToString();
                ProjSpacer.Text = projinform.ProjSpacer.ToString();
                ProjPage.Text = projinform.ProjPage.ToString();
                ProjStrmargin.Text = projinform.ProjStrmargin.ToString();
                ProjAbstract.Text = projinform.ProjAbstract.ToString();

                WireSpan01.Text = antivibrationhammer.WireSpan01.ToString();
                WireSpan02.Text = antivibrationhammer.WireSpan02.ToString();
                WireSpan03.Text = antivibrationhammer.WireSpan03.ToString();
                WireSpan04.Text = antivibrationhammer.WireSpan04.ToString();
                WireSpan05.Text = antivibrationhammer.WireSpan05.ToString();

                BWireSpan01.Text = antivibrationhammer.BWireSpan01.ToString();
                BWireSpan02.Text = antivibrationhammer.BWireSpan02.ToString();
                BWireSpan03.Text = antivibrationhammer.BWireSpan03.ToString();
                BWireSpan04.Text = antivibrationhammer.BWireSpan04.ToString();
                BWireSpan05.Text = antivibrationhammer.BWireSpan05.ToString();

                OWireSpan01.Text = antivibrationhammer.OWireSpan01.ToString();
                OWireSpan02.Text = antivibrationhammer.OWireSpan02.ToString();
                OWireSpan03.Text = antivibrationhammer.OWireSpan03.ToString();
                OWireSpan04.Text = antivibrationhammer.OWireSpan04.ToString();
                OWireSpan05.Text = antivibrationhammer.OWireSpan05.ToString();
                SpacerAvgSpan.Text = antivibrationhammer.SpacerAvgSpan.ToString();

                OpgwStrainsection.Text = opgw.OpgwStrainsection.ToString();
                OpgwGroundarm.Text = opgw.OpgwGroundarm.ToString();
                OpgwClamp.Text = opgw.OpgwClamp.ToString();
                OpgwMargin.Text = opgw.OpgwMargin.ToString();
                OpgwName.Text = opgw.OpgwName.ToString();

                // ==============================================
                // 优化 3：云端 spacer 查询放最后 + 异步
                // ==============================================
                string avgSpanText = SpacerAvgSpan.Text?.Trim() ?? string.Empty;
                if (!string.IsNullOrEmpty(avgSpanText) && double.TryParse(avgSpanText, out double avgSpanValue))
                {
                    await Task.Run(() =>
                    {
                        string query = @"SELECT N1,N2,N3,N4,N5,N6,N7,N8,N9,N10,N11,N12,N13,N14,N15,N16,N17,N18,N19,N20,N21,N22,N23,N24,N25,N26,N27,remark 
                                   FROM spacer WHERE averageSubspan = @AvgSpan";

                        MySqlParameter[] sqlParams = new[] {
                    new MySqlParameter("@AvgSpan", MySqlDbType.Double) { Value = avgSpanValue }
                };

                        // 跨线程调用 UI
                        this.Invoke(new Action(() =>
                        {
                            DataGridViewHelper.CloudToDGV(query, "spacer", SpacerPara, sqlParams);
                            SetSpacerGridStyle();
                        }));
                    });
                }

                MessageBox.Show("恢复出厂设置完毕！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"恢复失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                // 恢复界面状态
                Proj_para_init.Enabled = true;
                Cursor = Cursors.Default;
            }
        }

        // 表格样式单独抽出来，更干净更快
        private void SetSpacerGridStyle()
        {
            SpacerPara.AutoGenerateColumns = false;
            if (SpacerPara.Rows.Count > 0)
                SpacerPara.Rows[0].HeaderCell.Value = "该档最小线长m";

            SpacerPara.TopLeftHeaderCell.Value = "安装个数";
            SpacerPara.RowHeadersWidth = 130;

            List<string> headers = new List<string> 
            {
                "1","2","3","4","5","6","7","8","9","10","11","12","13","14","15","16","17","18","19","20","21","22","23","24","25","26","27","备注"
            };

            for (int i = 0; i < headers.Count; i++)
                SpacerPara.Columns[i].HeaderText = headers[i];

            SpacerPara.AutoResizeColumns(DataGridViewAutoSizeColumnsMode.AllCells);
            foreach (DataGridViewColumn col in SpacerPara.Columns)
            {
                col.Width = Math.Max(col.Width, 30);
                col.SortMode = DataGridViewColumnSortMode.NotSortable;
            }

        }

        /// <summary>
        /// 参数设置表格的格式处理和不变化内容填写
        /// </summary>
        /// <param name="xlApp"></param>
        /// <param name="xlWorkSheet"></param>
        public static void ExcelUnchangingParaSet(Excel.Application xlApp, Excel.Worksheet xlWorkSheet)
        {
            //1美化excel表：合并单元格、关键内容涂红色、加边框等
            ExcelHelper.SetRangeFontColor(xlWorkSheet, "B2:B15", Color.Red);
            for (int j = 0; j <= 2; j++)//防振锤安装表，字体改为红色
            {
                for (int i = 0; i <= 4; i++)//防振锤安装表，字体改为红色
                { 
                     ExcelHelper.SetCellFontColor(xlWorkSheet, 3 + j, 7 + 3 * i, Color.Red);
                }//字体改为红色
            }
            
            ExcelHelper.SetRangeFontColor(xlWorkSheet, "E9:AE9", Color.Red);
            ExcelHelper.SetCellFontColor(xlWorkSheet, 7, 7, Color.Red);
            ExcelHelper.SetRangeFontColor(xlWorkSheet, "D13:N13", Color.Red);

            ExcelHelper.SetRangeBackColor(xlWorkSheet, "A2:B15", Color.SkyBlue);
            ExcelHelper.SetRangeBackColor(xlWorkSheet, "D2:V5", Color.LightGreen);
            ExcelHelper.SetRangeBackColor(xlWorkSheet, "D8:AE9", Color.LightGreen);
            ExcelHelper.SetRangeBackColor(xlWorkSheet, "D12:P13", Color.LightGreen);


            xlApp.DisplayAlerts = false; // 关闭警告,避免合并单元格的时候跳出提醒框

            for (int i = 0; i <= 5; i++)//防振锤安装表，合并单元格
            { 
                ExcelHelper.MergeCells(xlWorkSheet, 2, 5 + i * 3, 1, 3);
            }

            for (int j = 0; j < 2; j++) //光缆明细表相关参数表，合并单元格
            {
                for (int i = 0; i <= 4; i++)
                { ExcelHelper.MergeCells(xlWorkSheet, 12 + j, 5 + i * 3, 1, 3); }
            }

            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "B2:AE17", Excel.XlHAlign.xlHAlignCenter);
            ExcelHelper.SetVerticalAlignment(xlWorkSheet, "B2:AE17", Excel.XlVAlign.xlVAlignCenter);
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "D6", Excel.XlHAlign.xlHAlignLeft);
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "D10", Excel.XlHAlign.xlHAlignLeft);
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "D14", Excel.XlHAlign.xlHAlignLeft);
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "B15", Excel.XlHAlign.xlHAlignLeft);
            ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "E7", Excel.XlHAlign.xlHAlignLeft);

            ExcelHelper.SetBordersLine(xlWorkSheet, "A2:B15", Excel.XlLineStyle.xlContinuous);
            ExcelHelper.SetBordersLine(xlWorkSheet, "D2:V5", Excel.XlLineStyle.xlContinuous);
            ExcelHelper.SetBordersLine(xlWorkSheet, "D8:AE9", Excel.XlLineStyle.xlContinuous);
            ExcelHelper.SetBordersLine(xlWorkSheet, "D12:P13", Excel.XlLineStyle.xlContinuous);

            ExcelHelper.SetColumnWidth(xlWorkSheet, "A:A", 25);
            ExcelHelper.SetColumnWidth(xlWorkSheet, "B:B", 45);
            ExcelHelper.SetColumnWidth(xlWorkSheet, "D:D", 25);
            ExcelHelper.SetColumnWidth(xlWorkSheet, "E:AE", 5);

            //2 填写表格不会变化的内容（黑色字体部分）
            string[,] arrCANS1 = new string[17, 21] {
                {"基本信息表", "", "","防振锤安装表", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"工程名称", "", "","每档单侧防振锤数量", "0", "", "", "1", "", "", "2", "", "", "3", "", "", "4", "", "", "5", ""},
                {"工程号", "", "","导线档距(m)", "0", "~", "", "", "~", "", "", "~", "", "", "~", "", "", "~", "", "", "~"},
                {"电压等级(kV)", "", "","地线档距(m)", "0", "~", "", "", "~", "", "", "~", "", "", "~", "", "", "~", "", "", "~"},
                {"回路数", "", "", "光缆档距(m)", "0", "~", "", "", "~", "", "", "~", "", "", "~", "", "", "~", "", "", "~"},
                {"总相（极）数", "", "", "注：安装数量是指每档内每根线的安装数量。", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"导线分裂数", "", "", "导线间隔棒安装表", "平均次档距(m)", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"地线根数", "", "", "安装数量", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"光缆根数", "", "", "档内线长(m)", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"线长损耗裕度", "", "", "注：该档线长≥对应档内线长时，该档每相/极所需安装的导线间隔棒数量。", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"跳线计算长度(m)", "", "", "光缆明细表相关参数表", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"是否安装间隔棒", "", "", "允许最大耐张段长(m)", "单侧地线横担长(m)", "", "", "引下夹具间距(m)", "", "", "光缆线长裕度", "", "", "光缆盘号前缀", "", "", "", "","", "", ""},
                {"明细表前的说明页数", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"串重裕度", "", "", "注：程序对光缆长度的计算已考虑弧垂、高差、横担长度、引下、熔接的影响，”线长裕度“仅指损耗等其他特殊情况。", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""},
                {"工程概况", "", "", "", "", "", "", "", "" , "", "", "", "",  "", "",  "", "", "", "", "", ""},
                {"设计人：", Global.Username, "", "", "",  "", "",  "", "",  "", "",  "", "", "", "", "", "", "", "", "", ""},
                {"导出时间：", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"),"", "", "",   "", "",  "", "",  "", "",  "", "", "", "", "", "", "", "", "", ""},
            };

            ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 17, 21, arrCANS1);
            int[,] arrCANS2 = new int[1, 27];
            for (int i = 0; i <= 26; i++)
            {
                arrCANS2[0, i] = i + 1;
            }
            ExcelHelper.SetRangeValue(xlWorkSheet, 8, 5, 1, 27, arrCANS2);
        }
        /// <summary>
        /// 表格工程基本参数内容填写
        /// </summary>
        /// <param name="xlWorkSheet"></param>
        public static void ExcelBasicParaSet(Excel.Worksheet xlWorkSheet)
        {
            //3 填写表格会变化的内容（红色字体部分）
            string[,] arrCANS = new string[14, 1] {
                    {Convert.ToString(Global.Config.ProInf.ProjName)},
                    {Convert.ToString(Global.Config.ProInf.ProjNum)},
                    {Convert.ToString(Global.Config.ProInf.ProjVoltage)},
                    {Convert.ToString(Global.Config.ProInf.ProjCircuit)},
                    {Convert.ToString(Global.Config.ProInf.ProjPhase)},
                    {Convert.ToString(Global.Config.ProInf.ProjWire)},
                    {Convert.ToString(Global.Config.ProInf.ProjGroundwire)},
                    {Convert.ToString(Global.Config.ProInf.ProjOpgw)},
                    {Convert.ToString(Math.Round(Global.Config.ProInf.ProjWiremargin,3))},
                    {Convert.ToString(Global.Config.ProInf.ProjTx)},
                    {Convert.ToString(Global.Config.ProInf.ProjSpacer)},
                    {Convert.ToString(Global.Config.ProInf.ProjPage)},
                    {Convert.ToString(Math.Round(Global.Config.ProInf.ProjStrmargin,2))},
                    {Convert.ToString(Global.Config.ProInf.ProjAbstract)} };
            ExcelHelper.SetRangeValue(xlWorkSheet, 2, 2, 14, 1, arrCANS);

        }

        /// <summary>
        /// 修改控件中所有子控件的前景色
        /// </summary>
        /// <param name="container"></param>
        private void ChangeTextColor(Control container)
        {
            foreach (Control control in container.Controls)
            {
                // 修改控件的前景色为黑色
                control.ForeColor = Color.Black;
                // 如果控件有子控件，递归调用该函数
                if (control.HasChildren)
                {
                    ChangeTextColor(control);
                }
            }
        }
        /// <summary>
        /// 
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void 导地线ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename="wire";
            DBscan DBscanForm01 = new DBscan();   
            DBscanForm01.Show();

        }
        private void 金具串ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            Tablename = "insulator_string";
            DBscan DBscanForm01 = new DBscan();
            DBscanForm01.Show();
        }
        private void 绝缘子ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "insulator";
            DBscan DBscanForm01 = new DBscan();
            DBscanForm01.Show();
        }
        private void 防护金具ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "hardware_protective";
            DBscan DBscanForm01 = new DBscan();
            DBscanForm01.Show();
        }
        private void 联塔金具ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "hardware_totower";
            DBscan DBscanForm01 = new DBscan(); 
            DBscanForm01.Show();
        }
        private void 调长金具ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "hardware_adjlength";
            DBscan DBscanForm01 = new DBscan();
            DBscanForm01.Show();
        }
        private void 接地装置ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "ground_device";
            DBscan DBscanForm01 = new DBscan(); 
            DBscanForm01.Show();
        }

        private void 间隔棒安装方案ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "spacer_wire";//这里不连接spacer表，而是连接spacer_wire表，因为spacer_wire这个表里包含有导线、参考覆冰等参数，便于设计人员对比选择合适的平均次档距
            DBscan DBscanForm01 = new DBscan();   
            DBscanForm01.Show();
        }
        private void 气象区ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "weather";
            DBscan DBscanForm = new DBscan();//对DBscan这个页面重新实例化，如没这一句则重复操作时会报错。    
            DBscanForm.Show();
        }

        private void toolStripMenuItem3_Click(object sender, EventArgs e)
        {
            new frmSetCalParameter().ShowDialog();
        }
        private void 杆塔明细表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SavePara();
            Tablename = "生成杆塔明细表";
            MXB MXB01 = new MXB();
            MXB01.Show();
        }
        private void 定位检查表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SavePara();
            Tablename = "生成定位检查表";
            TowerLoad towerLoad = new TowerLoad();
            towerLoad.Show();
        }
        private void 生成材料统计表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SavePara();
            Tablename = "生成材料统计表";
            Statistics statistics = new Statistics();
            statistics.Show();
        }
        private void 连续档力学计算ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SavePara();
            new MechanicsGeneral().ShowDialog();
        }
        private void 第二步全线路批量开荷载ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SavePara();
            Tablename = "全线路杆塔荷载与风偏计算";
            TowerLoad towerLoad = new TowerLoad();            
            //towerLoad.WindowState = FormWindowState.Maximized;
            towerLoad.Show();
        }
        private void toolStripMenuItem1_Click(object sender, EventArgs e)
        {
            ChangePW changePW = new ChangePW();
            changePW.Show();//显示changePW窗口
        }
        /// <summary>
        /// 窗体打开时禁用该事件；
        /// </summary>
        private void Jinyong()
        {
            ProjCircuit.SelectedIndexChanged -= ProjCircuit_SelectedIndexChanged;
            ProjVoltage.SelectedIndexChanged -= ProjVoltage_SelectedIndexChanged;
            ProjWire.ValueChanged -= ProjWire_ValueChanged;
            SpacerAvgSpan.SelectedIndexChanged -= SpacerAvgSpan_SelectedIndexChanged;
        }

        /// <summary>
        /// 窗体完全打开之后，启用该事件
        /// </summary>
        private void Qiyong()
        {
            ProjCircuit.SelectedIndexChanged += ProjCircuit_SelectedIndexChanged;
            ProjVoltage.SelectedIndexChanged += ProjVoltage_SelectedIndexChanged;
            ProjWire.ValueChanged += ProjWire_ValueChanged;
             SpacerAvgSpan.SelectedIndexChanged += SpacerAvgSpan_SelectedIndexChanged;
        }

        public void SavePara()
        {
            try
            {
                Global.Config.ProInf.ProjName = ProjName.Text.ToString();
                Global.Config.ProInf.ProjNum = ProjNum.Text.ToString();
                Global.Config.ProInf.ProjVoltage = ProjVoltage.Text.ToString();
                Global.Config.ProInf.ProjCircuit = Convert.ToByte(ProjCircuit.Text);//回路数，将其转换成数字Byte型
                Global.Config.ProInf.ProjPhase = Convert.ToByte(ProjPhase.Value);//总相数，将其转换成数字Byte型
                Global.Config.ProInf.ProjWire = Convert.ToByte(ProjWire.Value);//导线分裂数，将其转换成数字Byte型
                Global.Config.ProInf.ProjGroundwire = Convert.ToByte(ProjGroundwire.Value);//地线根数，将其转换成数字Byte型                            
                Global.Config.ProInf.ProjOpgw = Convert.ToByte(ProjOpgw.Value);//OPGW根数，将其转换成数字Byte型                            
                Global.Config.ProInf.ProjWiremargin = Convert.ToDouble(ProjWiremargin.Text);//导线裕度，将其转换成数字Double型                            
                Global.Config.ProInf.ProjTx = Convert.ToByte(ProjTx.Text);//OPGW根数，将其转换成数字Byte型                            
                Global.Config.ProInf.ProjSpacer = Convert.ToString(ProjSpacer.Text);//是否安装间隔棒，将其转换成数字Byte型                            
                Global.Config.ProInf.ProjPage = Convert.ToByte(ProjPage.Value);//杆塔明细表说明书页数，将其转换成数字Byte型                            
                Global.Config.ProInf.ProjStrmargin = Convert.ToDouble(ProjStrmargin.Text);//金具裕度，将其转换成数字Double型
                Global.Config.ProInf.ProjAbstract = ProjAbstract.Text.ToString();

                Global.Config.AVHammer.WireSpan01 = Convert.ToUInt16(WireSpan01.Value);//防振锤，导线档1
                Global.Config.AVHammer.WireSpan02 = Convert.ToUInt16(WireSpan02.Value);//防振锤，导线档
                Global.Config.AVHammer.WireSpan03 = Convert.ToUInt16(WireSpan03.Value);//防振锤，导线档
                Global.Config.AVHammer.WireSpan04 = Convert.ToUInt16(WireSpan04.Value);//防振锤，导线档
                Global.Config.AVHammer.WireSpan05 = Convert.ToUInt16(WireSpan05.Value);//防振锤，导线档

                Global.Config.AVHammer.BWireSpan01 = Convert.ToUInt16(BWireSpan01.Value);//防振锤，普通地线档1
                Global.Config.AVHammer.BWireSpan02 = Convert.ToUInt16(BWireSpan02.Value);//防振锤，普通地线档
                Global.Config.AVHammer.BWireSpan03 = Convert.ToUInt16(BWireSpan03.Value);//防振锤，普通地线档
                Global.Config.AVHammer.BWireSpan04 = Convert.ToUInt16(BWireSpan04.Value);//防振锤，普通地线档
                Global.Config.AVHammer.BWireSpan05 = Convert.ToUInt16(BWireSpan05.Value);//防振锤，普通地线档

                Global.Config.AVHammer.OWireSpan01 = Convert.ToUInt16(OWireSpan01.Value);//防振锤，OPGW地线档1
                Global.Config.AVHammer.OWireSpan02 = Convert.ToUInt16(OWireSpan02.Value);//防振锤，OPGW地线档
                Global.Config.AVHammer.OWireSpan03 = Convert.ToUInt16(OWireSpan03.Value);//防振锤，OPGW地线档
                Global.Config.AVHammer.OWireSpan04 = Convert.ToUInt16(OWireSpan04.Value);//防振锤，OPGW地线档
                Global.Config.AVHammer.OWireSpan05 = Convert.ToUInt16(OWireSpan05.Value);//防振锤，OPGW地线档
                Global.Config.AVHammer.SpacerAvgSpan = Convert.ToUInt16(SpacerAvgSpan.Text);//导线间隔棒次档距

                Global.Config.OPGW.OpgwStrainsection = Convert.ToUInt16(OpgwStrainsection.Value);//光缆耐张段最大长度
                Global.Config.OPGW.OpgwGroundarm = Convert.ToDouble(OpgwGroundarm.Text);//单侧地线横担长度
                Global.Config.OPGW.OpgwClamp = Convert.ToDouble(OpgwClamp.Text);//光缆夹具距离
                Global.Config.OPGW.OpgwMargin = Convert.ToDouble(OpgwMargin.Text);//光缆裕度
                Global.Config.OPGW.OpgwName = OpgwName.Text.ToString();//光缆盘号
            }
            catch (Exception ex01)
            {
                MessageBox.Show($"界面上数据不允许为空：{ex01.Message}");
            }
        }
        private void 结构专业提资单ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SavePara();
            Tablename = "生成结构专业杆塔统计表";
            MXB mxb = new MXB();
            mxb.Show();
        }
        private void 生成光缆明细表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SavePara();
            Tablename = "生成光缆明细表";
            OPGW opgw = new OPGW();
            opgw.Show();
        }
        private void toolStripMenuItem11_Click(object sender, EventArgs e)
        {
            Tablename = "塔基坐标计算";
            TowerLegsCoordinates towerLegsCoordinates = new TowerLegsCoordinates();
            towerLegsCoordinates.Show();
        }

        private void 生成耐张串调长表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "耐张串调长计算";
            Stringadjustment stringadjustment = new Stringadjustment();
            stringadjustment.Show();
        }

        private void 导入数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "云端数据库数据管理";
            CloudDataManage cloudDataManage = new CloudDataManage();
            cloudDataManage.Show();
        }

        private void 全线路直线塔悬垂串选型ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            Tablename = "悬垂串选型计算";
            XcstrSelection xcstrSelection = new XcstrSelection();
            xcstrSelection.Show();
        }

        #region 生成金具串图ToolStripMenuItem_Click（你的原有逻辑 + 整合）

        private void 生成金具串图ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 禁用按钮防止重复点击
            Cursor.Current = Cursors.WaitCursor;
            label1.ForeColor = Color.Black;
            label1.Text = "准备生成...";
            string sheetName = "本工程杆塔明细表";

            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Sheets xlWorkSheets = null;

            try
            {
                // 1. 配置文件选择对话框
                OpenFileDialog openFileDialog = new OpenFileDialog
                {
                    Title = $"请选择包含'{sheetName}'的excel",
                    Filter = "支持的文件格式|*.xls;*.xlsx;*.xlsm|Excel文件(*.xls;*.xlsx;*.xlsm)|*.xls;*.xlsx;*.xlsm",
                    FilterIndex = 1,
                    Multiselect = false,
                    RestoreDirectory = true,
                    CheckFileExists = true,
                    CheckPathExists = true
                };

                // 2. 提示用户确认
                DialogResult confirmResult = MessageBox.Show(
                    $"请选择包含安徽院标准版本'{sheetName}'的excel文件！\n是否继续？",
                    "提示",
                    MessageBoxButtons.OKCancel,
                    MessageBoxIcon.Warning);
                if (confirmResult != DialogResult.OK)
                {
                    label1.Text = "取消";                    
                    Cursor.Current = Cursors.Default;
                    return;
                }

                // 3. 选择文件并验证
                if (openFileDialog.ShowDialog() != DialogResult.OK)
                {
                    label1.Text = "未选择任何文件";                   
                    Cursor.Current = Cursors.Default;
                    return;
                }
                // ========== 关键修改：只有选择了文件后，才显示等待提示框 ==========
                FormHelper.ShowWaitForm();
                string excelFilePath = openFileDialog.FileName;

                // 初始化Excel应用（耗时操作）
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    FormHelper.CloseWaitForm(); // 启动失败时关闭提示框
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");                    
                    Cursor.Current = Cursors.Default;
                    return;
                }
                xlApp.Visible = false;
                xlApp.DisplayAlerts = false;

                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                xlWorkSheets = xlWorkBook.Sheets;

                // 判断是否存在目标工作表（耗时操作）
                bool judgement01 = false;
                foreach (Excel.Worksheet sheet in xlWorkSheets)
                {
                    if (sheet.Name == sheetName)
                    {
                        judgement01 = true;
                        Marshal.ReleaseComObject(sheet);
                        break;
                    }
                }
                if (!judgement01)
                {
                    FormHelper.CloseWaitForm(); // 无工作表时关闭提示框
                    MessageBox.Show($"表里缺少名为“{sheetName}”的工作表，本操作终止");                    
                    Cursor.Current = Cursors.Default;
                    return;
                }

                // 获取目标工作表，放入数组
                int rowMXB = 0;
                object[,] arrMXB;
                (arrMXB, rowMXB) = ExcelHelper.LoadExcelData(excelFilePath, sheetName, col_GTMXBHeader);

                if (rowMXB <= 1)
                {
                    FormHelper.CloseWaitForm(); // 无数据时关闭提示框
                    MessageBox.Show($"“{sheetName}”工作表为空，本操作终止");
                    Cursor.Current = Cursors.Default;
                    return;
                }

                string[] arr = GTMXBHeader.ToArray();
                bool jud_TableHead = false;

                // Excel表格式校验（耗时操作）
                Excel.Worksheet GTMXB = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;
                for (int i = 1; i <= col_GTMXBHeader; i++)
                {
                    if (!Convert.ToString(arrMXB[1, i]).Contains(arr[i - 1]))
                    {
                        jud_TableHead = true;
                        GTMXB.Cells[1, i].Interior.Color = ColorTranslator.ToOle(Color.Red);
                        MessageBox.Show($"第{i}列有问题，其表头行应该包含'{arr[i - 1]}'相关内容，本操作终止，请检查文件");
                        break;
                    }
                }
                if (jud_TableHead)
                {
                    FormHelper.CloseWaitForm(); // 表头错误时关闭提示框
                    MessageBox.Show($"{sheetName}中的表头行与 安徽院通用版本 表头行不一致，请检查！");                    
                    Cursor.Current = Cursors.Default;
                    return;
                }


                xlWorkBook.Close(false);
                Marshal.ReleaseComObject(xlWorkBook);
                xlWorkBook = null;

                xlApp.Quit();
                Marshal.ReleaseComObject(xlApp);
                xlApp = null;

                // 这一行加上，Excel 100% 彻底关闭，后台不会留进程
                GC.Collect();
                GC.WaitForPendingFinalizers();

                // 获取不重复数组（耗时操作）
                string[] WireStr = ArrayHelper.GetDistinctColumnARR(16, arrMXB);
                string[] TxStr = ArrayHelper.GetDistinctColumnARR(21, arrMXB);
                string[] Bwirestr = ArrayHelper.GetDistinctColumnARR(26, arrMXB);
                string[] GroundDev = ArrayHelper.GetDistinctColumnARR(15, arrMXB);

                // 创建目标Form（核心逻辑完成）
                Form goldToolForm = new Form();
                goldToolForm.Text = "本工程使用的金具串型";
                goldToolForm.Size = new Size(800, 450);
                goldToolForm.StartPosition = FormStartPosition.CenterScreen;
                goldToolForm.FormBorderStyle = FormBorderStyle.Sizable;

                TableLayoutPanel panel = new TableLayoutPanel();
                panel.Dock = DockStyle.Fill;
                panel.ColumnCount = 1;
                panel.RowCount = 2;
                panel.RowStyles.Add(new RowStyle(SizeType.Percent, 90F));
                panel.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));

                dgvGoldTool = new DataGridView(); // 直接使用类成员变量，因为在button按钮中也要访问
                dgvGoldTool.Dock = DockStyle.Fill;
                dgvGoldTool.AutoGenerateColumns = false;
                dgvGoldTool.AllowUserToAddRows = false;
                dgvGoldTool.ReadOnly = false;
                dgvGoldTool.ColumnHeadersDefaultCellStyle.Font = new Font("微软雅黑", 9, FontStyle.Bold);
                dgvGoldTool.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

                // 第一列：金具串类型
                DataGridViewTextBoxColumn colType = new DataGridViewTextBoxColumn();
                colType.Name = "ColType";
                colType.HeaderText = "材料类型";
                colType.Width = 150;
                colType.ReadOnly = true;
                dgvGoldTool.Columns.Add(colType);

                // 第二列：金具串型号
                DataGridViewTextBoxColumn colModel = new DataGridViewTextBoxColumn();
                colModel.Name = "ColModel";
                colModel.HeaderText = "型号";
                colModel.Width = 200;
                colModel.ReadOnly = false;
                colModel.DefaultCellStyle.SelectionBackColor = Color.LightBlue;
                dgvGoldTool.Columns.Add(colModel);

                // 第三列：图纸名称
                DataGridViewTextBoxColumn colPictureName = new DataGridViewTextBoxColumn();
                colPictureName.Name = "ColPictureName";
                colPictureName.HeaderText = "图纸名称";
                colPictureName.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                colPictureName.ReadOnly = true;
                dgvGoldTool.Columns.Add(colPictureName);

                // 填充数据
                foreach (string model in WireStr)
                {
                    if (!string.IsNullOrWhiteSpace(model))
                    {
                        string pictureName = GetPictureNameByModel(model, "insulator_string");
                        dgvGoldTool.Rows.Add("导线金具串", model, pictureName);
                    }
                }
                foreach (string model in TxStr)
                {
                    if (!string.IsNullOrWhiteSpace(model))
                    {
                        string pictureName = GetPictureNameByModel(model, "insulator_string");
                        dgvGoldTool.Rows.Add("跳线金具串", model, pictureName);
                    }
                }
                foreach (string model in Bwirestr)
                {
                    if (!string.IsNullOrWhiteSpace(model))
                    {
                        string pictureName = GetPictureNameByModel(model, "insulator_string");
                        dgvGoldTool.Rows.Add("地线金具串", model, pictureName);
                    }
                }
                foreach (string model in GroundDev)
                {
                    if (!string.IsNullOrWhiteSpace(model))
                    {
                        string pictureName = GetPictureNameByModel(model, "ground_device");
                        dgvGoldTool.Rows.Add("接地装置", model, pictureName);
                    }
                }
                // 绑定事件
                dgvGoldTool.CellDoubleClick += DgvGoldTool_CellDoubleClick;
                dgvGoldTool.CellValueChanged += DgvGoldTool_CellValueChanged;

                // 创建生成按钮

                Button btnGenerate = new Button();
                btnGenerate.Text = "生成金具串图";
                btnGenerate.Font = new Font("微软雅黑", 10, FontStyle.Regular);
                btnGenerate.Width = 120;
                btnGenerate.Margin = new Padding(10, 5, 20, 5);
                btnGenerate.Click += BtnGenerate_Click;

                Button btnGenerateGround = new Button();
                btnGenerateGround.Text = "生成接地图";
                btnGenerateGround.Font = new Font("微软雅黑", 10, FontStyle.Regular);
                btnGenerateGround.Width = 120;
                btnGenerateGround.Margin = new Padding(20, 5, 10, 5); // 调整间距适配右侧排列
                btnGenerateGround.Click += BtnGenerateGround_Click;


                // 创建按钮容器（用于横向排列两个按钮）
                Panel btnPanel = new Panel();
                btnPanel.Dock = DockStyle.Fill; // 占满原按钮所在行
                                                // 关键修改：将按钮停靠方式改为Right，实现整体在右侧
                btnGenerateGround.Dock = DockStyle.Right;
                btnGenerate.Dock = DockStyle.Right;
                // 注意添加顺序：先加左侧按钮（生成接地图），后加右侧按钮（生成金具串图）
                btnPanel.Controls.Add(btnGenerateGround);
                btnPanel.Controls.Add(btnGenerate);

                // 添加控件（按钮容器放在第二行）
                panel.Controls.Add(dgvGoldTool, 0, 0);
                panel.Controls.Add(btnPanel, 0, 1);
                goldToolForm.Controls.Add(panel);

                // ========== 关键：显示目标Form前关闭等待提示框 ==========
                FormHelper.CloseWaitForm();

                // 显示目标Form
                goldToolForm.ShowDialog();

            }
            catch (Exception ex01)
            {
                MessageBox.Show($"操作错误：{ex01.Message}");
            }
            finally
            {
                // 主程序里已经释放过了，这里仅做兜底清理：万一前面异常没关掉，这里补一下
                if (xlWorkBook != null) { xlWorkBook.Close(false); Marshal.ReleaseComObject(xlWorkBook); }
                if (xlApp != null) { xlApp.Quit(); Marshal.ReleaseComObject(xlApp); }

                // 清空引用
                xlWorkBook = null;
                xlApp = null;
                xlWorkSheet = null;
                xlWorkSheets = null;

                // 强制回收，确保进程不留存
                GC.Collect();
                GC.WaitForPendingFinalizers();

                Cursor.Current = Cursors.Default;
            }
        }
        #endregion

 
        // 辅助类：封装下载项数据
        private class FileDownloadItem
        {
            public DataGridViewRow Row { get; set; }
            public string FullPath { get; set; }
            public string PicName { get; set; }
            public string QueryFileName { get; set; }
        }

        // 辅助类：封装后台任务结果
        private class WorkerResult
        {
            public bool Success { get; set; }
            public string Message { get; set; }
            public int SuccessCount { get; set; }
            public int FailCount { get; set; }
            public int SkipCount { get; set; }
        }

        // 补充：生成接地图按钮的点击事件
        private void BtnGenerateGround_Click(object sender, EventArgs e)
        {
            // 禁用按钮防止重复点击
            Button btn = sender as Button;
            if (btn != null) btn.Enabled = false;
            string filesType = "接地装置";
            try
            {
                // 1. 核心校验
                if (dgvGoldTool == null)
                {
                    MessageBox.Show("数据表格对象未初始化！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    if (btn != null) btn.Enabled = true;
                    return;
                }
                if (dgvGoldTool.Rows.Count == 0)
                {
                    MessageBox.Show("表格中无有效图纸数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }
                // 先统计并筛选第一列是"接地装置"的行
                List<DataGridViewRow> filteredRows = new List<DataGridViewRow>();
                int GroundDeviceCount = 0; // "接地装置"的行数
                int totalRows = 0;

                foreach (DataGridViewRow row in dgvGoldTool.Rows)
                {
                    if (row.IsNewRow) continue;
                    totalRows++;

                    // 获取第一列的值（通过索引0，也可以用列名：row.Cells["列名"].Value）
                    string firstColumnValue = row.Cells[0].Value?.ToString()?.Trim() ?? "";                    
                    if (firstColumnValue == filesType)// 筛选条件：第一列是"接地装置"
                    {
                        filteredRows.Add(row);
                        GroundDeviceCount++;
                    }
                }                
                if (GroundDeviceCount == 0)// 新增校验：如果筛选后无数据，直接返回
                {
                    MessageBox.Show($"表格中无“{filesType}”的有效数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }
                MessageBox.Show($"共检测到{totalRows}行数据，其中“{filesType}”数据{GroundDeviceCount}行，将仅下载这些数据。",
                    "筛选结果", MessageBoxButtons.OK, MessageBoxIcon.Information);

                // 2. 选择保存路径
                string savePath = string.Empty;
                using (FolderBrowserDialog folderDialog = new FolderBrowserDialog())
                {
                    folderDialog.Description = "请选择文件保存路径";
                    folderDialog.ShowNewFolderButton = true;

                    if (folderDialog.ShowDialog() != DialogResult.OK)
                    {
                        MessageBox.Show("已取消路径选择。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        if (btn != null) btn.Enabled = true;
                        return;
                    }
                    savePath = folderDialog.SelectedPath;
                }
                List<FileDownloadItem> fileList = new List<FileDownloadItem>();
                int skipCount = 0;
                int fileSequenceNumber = 2;
                if (ProjVoltage.Text.Contains("±") || ProjVoltage.Text.Contains("1000"))
                {
                    fileSequenceNumber = 3;
                }
                var rows = filteredRows;
                foreach (DataGridViewRow row in rows)
                {
                    string picName = row.Cells["ColPictureName"].Value?.ToString()?.Trim() ?? "";
                    if (string.IsNullOrWhiteSpace(picName) || picName == "未找到" || picName == "查询失败")
                    {
                        skipCount++;
                        continue;
                    }

                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(picName);
                    string sequenceStr = fileSequenceNumber.ToString("D3");
                    string newFileName = string.Format("{0}-D04-{1} {2}.dwg", Global.Config.ProInf.ProjNum, sequenceStr, fileNameWithoutExt);
                    string fullPath = Path.Combine(savePath, newFileName);

                    fileList.Add(new FileDownloadItem
                    {
                        Row = row,
                        FullPath = fullPath,
                        PicName = picName,
                        QueryFileName = string.Format("{0}.dwg", fileNameWithoutExt)
                    });

                    fileSequenceNumber++;
                }

                int totalCount = fileList.Count;
                if (totalCount == 0)
                {
                    MessageBox.Show("无有效图纸可下载！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }

                ProgressBarForm progressForm = new ProgressBarForm();
                progressForm.Show();
                int processedCount = 0;
                object lockObj = new object();
                Semaphore semaphore = new Semaphore(2, 2);
                ManualResetEvent[] resetEvents = new ManualResetEvent[fileList.Count];

                for (int i = 0; i < fileList.Count; i++)
                {
                    resetEvents[i] = new ManualResetEvent(false);
                    var fileItem = fileList[i];
                    int index = i;

                    semaphore.WaitOne();

                    ThreadPool.QueueUserWorkItem((state) =>
                    {
                        try
                        {
                            DownLoadFileDirect(fileItem.FullPath, fileItem.QueryFileName, Global.SQLConnectionString);
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine($"下载{fileItem.PicName}失败：{ex.Message}");
                        }
                        finally
                        {
                            semaphore.Release();
                            resetEvents[index].Set();
                        }
                    });

                    // 进度条不变
                    int expectedProgress = 100 * (processedCount + 1) / totalCount;
                    expectedProgress = Math.Max(0, Math.Min(100, expectedProgress));
                    progressForm.UpdateProgress(expectedProgress);
                    progressForm.UpdateText(string.Format("正在下载 {0} 个文件，请稍等...", totalCount));
                    Application.DoEvents();
                    processedCount++;
                }
                // 等待所有线程完成 + 释放资源
                for (int i = 0; i < resetEvents.Length; i++)
                {
                    resetEvents[i].WaitOne();
                    resetEvents[i].Dispose(); // 释放ManualResetEvent
                }
                int successCount = 0;
                int failCount = 0;
                foreach (var fileItem in fileList)
                {
                    string fullPath = fileItem.FullPath;
                    if (File.Exists(fullPath) && new FileInfo(fullPath).Length > 0)
                    {successCount++;}
                    else
                    {failCount++;}
                }

                //1.下载目录
                int specialFileSuccess = 0;
                int specialFileFail = 0;
                string mlSourceFileName = "000接地图目录.dwg";
                string mlNewFileName = $"{Global.Config.ProInf.ProjNum}-D04-000 目录.dwg";
                string mlFullPath = Path.Combine(savePath, mlNewFileName);
                try
                {
                    DownLoadFileDirect(mlFullPath, mlSourceFileName, Global.SQLConnectionString);
                    specialFileSuccess++;
                }
                catch
                {
                    specialFileFail++;
                }

                // 2. 下载接地装置施工图卷册说明文件（高速版）
                string textSourceFileName = "接地装置成品质量安全说明.docx";
                string textNewFileName = $"{Global.Config.ProInf.ProjNum}-D04-00X 设计成品质量安全相关文件执行情况说明.docx";
                string textFullPath = Path.Combine(savePath, textNewFileName);
                try
                {
                    DownLoadFileDirect(textFullPath, textSourceFileName, Global.SQLConnectionString);
                    specialFileSuccess++;
                }
                catch
                {
                    specialFileFail++;
                }

                // 3. 下载施工图卷册说明（高速版）
                string groundSourceFileName01 = ProjVoltage.Text.Contains("±") || ProjVoltage.Text.Contains("1000")
                    ? "001施工图卷册说明±800kV.dwg"
                    : "001施工图卷册说明-01.dwg";
                string groundNewFileName = $"{Global.Config.ProInf.ProjNum}-D04-001 施工图卷册说明.dwg";
                string groundFullPath = Path.Combine(savePath, groundNewFileName);
                try
                {
                    DownLoadFileDirect(groundFullPath, groundSourceFileName01, Global.SQLConnectionString);
                    specialFileSuccess++;
                }
                catch
                {
                    specialFileFail++;
                }

                // 4. 下载接地引下线固定件加工图（高速版）
                if (ProjVoltage.Text.Contains("±") || ProjVoltage.Text.Contains("1000"))
                {
                    string groundSourceFileName02 = "接地引下线固定件加工图-01.dwg";
                    string groundNewFileName02 = $"{Global.Config.ProInf.ProjNum}-D04-002 接地引下线固定件加工图.dwg";
                    string groundFullPath02 = Path.Combine(savePath, groundNewFileName02);
                    try
                    {
                        DownLoadFileDirect(groundFullPath02, groundSourceFileName02, Global.SQLConnectionString);
                        specialFileSuccess++;
                    }
                    catch
                    {
                        specialFileFail++;
                    }
                }
                // ========== 完成后处理 ==========
                progressForm.UpdateProgress(100);
                progressForm.UpdateText(string.Format("下载完成！成功{0}个 | 失败{1}个 | 跳过{2}个",
                    successCount, failCount, skipCount));
                Application.DoEvents();
                Thread.Sleep(800);
                progressForm.Close();

                // 最终提示
                MessageBox.Show(string.Format("下载完成！\n成功：{0} | 失败：{1} | 跳过：{2}\n路径：{3}",
                    successCount, failCount, skipCount, savePath),
                    "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(string.Format("程序异常：{0}\n{1}", ex.Message, ex.StackTrace),
                    "严重错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (btn != null) btn.Enabled = true;
            }
        }
        // 高速下载：直接保存到指定路径
        public static void DownLoadFileDirect(string fullFilePath, string fileNameWithExtension, string connString)
        {
            try
            {
                // 先判断文件已存在就跳过（超级提速）
                if (File.Exists(fullFilePath))
                    return;

                byte[] data = null;

                using (MySqlConnection connection = new MySqlConnection(connString))
                {
                    connection.Open();

                    // 🔥 关键：LIMIT 1 + 去掉不必要的 LOWER
                    string query = @"SELECT binary_data FROM files_tu WHERE file_name = @FileName LIMIT 1";

                    using (MySqlCommand cmd = new MySqlCommand(query, connection))
                    {
                        cmd.Parameters.Add("@FileName", MySqlDbType.VarChar, 255).Value = fileNameWithExtension;

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                int idx = reader.GetOrdinal("binary_data");
                                if (!reader.IsDBNull(idx))
                                {
                                    data = (byte[])reader[idx];
                                }
                            }
                        }
                    }
                }

                if (data != null && data.Length > 0)
                {
                    File.WriteAllBytes(fullFilePath, data);
                }
            }
            catch
            {
                // 静默失败，不影响主流程
            }
        }



        /// <summary>
        /// 下载金具串图按钮点击事件
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void BtnGenerate_Click(object sender, EventArgs e)
        {
            // 禁用按钮防止重复点击
            Button btn = sender as Button;
            if (btn != null) btn.Enabled = false;

            try
            {
                if (dgvGoldTool == null)
                {
                    MessageBox.Show("数据表格对象未初始化！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    if (btn != null) btn.Enabled = true;
                    return;
                }
                if (dgvGoldTool.Rows.Count == 0)
                {
                    MessageBox.Show("表格中无有效图纸数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }

                // 先统计并筛选第一列不是"接地装置"的行
                List<DataGridViewRow> filteredRows = new List<DataGridViewRow>();
                int nonGroundDeviceCount = 0; // 不是"接地装置"的行数
                int totalRows = 0;

                foreach (DataGridViewRow row in dgvGoldTool.Rows)
                {
                    if (row.IsNewRow) continue;
                    totalRows++;

                    // 获取第一列的值（通过索引0，也可以用列名：row.Cells["列名"].Value）
                    string firstColumnValue = row.Cells[0].Value?.ToString()?.Trim() ?? "";                    
                    if (firstColumnValue != "接地装置")// 筛选条件：第一列不是"接地装置"
                    {
                        filteredRows.Add(row);
                        nonGroundDeviceCount++;
                    }
                }                
                if (nonGroundDeviceCount == 0)// 新增校验：如果筛选后无数据，直接返回
                {
                    MessageBox.Show("表格中无“金具串”的有效数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }

                MessageBox.Show($"共检测到{totalRows}行数据，其中“金具串”数据{nonGroundDeviceCount}行，将仅下载这些数据。",
                    "筛选结果", MessageBoxButtons.OK, MessageBoxIcon.Information);
                // ========== 【修改1：新增筛选逻辑 - 结束】 ==========

                // 2. 选择保存路径
                string savePath = string.Empty;
                using (FolderBrowserDialog folderDialog = new FolderBrowserDialog())
                {
                    folderDialog.Description = "请选择文件的保存路径";
                    folderDialog.ShowNewFolderButton = true;

                    if (folderDialog.ShowDialog() != DialogResult.OK)
                    {
                        MessageBox.Show("已取消路径选择。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        if (btn != null) btn.Enabled = true;
                        return;
                    }
                    savePath = folderDialog.SelectedPath;
                }

                // 3.预处理文件列表
                List<FileDownloadItem> fileList = new List<FileDownloadItem>();
                int skipCount = 0;
                int fileSequenceNumber = 1;
                var rows = filteredRows;
                foreach (DataGridViewRow row in rows)
                {
                    string picName = row.Cells["ColPictureName"].Value?.ToString()?.Trim() ?? "";
                    if (string.IsNullOrWhiteSpace(picName) || picName == "未找到" || picName == "查询失败")
                    {
                        skipCount++;
                        continue;
                    }

                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(picName);
                    string sequenceStr = fileSequenceNumber.ToString("D3");// D3表示补零到3位，2会变成002
                    string newFileName = string.Format("{0}-D06-{1} {2}.dwg", Global.Config.ProInf.ProjNum, sequenceStr, fileNameWithoutExt);
                    string fullPath = Path.Combine(savePath, newFileName);

                    fileList.Add(new FileDownloadItem
                    {
                        Row = row,
                        FullPath = fullPath,
                        PicName = picName,
                        QueryFileName = string.Format("{0}.dwg", fileNameWithoutExt)
                    });

                    fileSequenceNumber++;
                }
                Program.UpdateLoginCount("生成金具串图");//生成金具串图的次数统计
                int totalCount = fileList.Count;
                if (totalCount == 0)
                {
                    MessageBox.Show("无有效图纸可下载！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }

                // 4.下载文件
                ProgressBarForm progressForm = new ProgressBarForm();
                progressForm.Show();
                int processedCount = 0;
                object lockObj = new object();
                Semaphore semaphore = new Semaphore(2, 2);
                ManualResetEvent[] resetEvents = new ManualResetEvent[fileList.Count];

                for (int i = 0; i < fileList.Count; i++)
                {
                    resetEvents[i] = new ManualResetEvent(false);
                    var fileItem = fileList[i];
                    int index = i;

                    semaphore.WaitOne();

                    ThreadPool.QueueUserWorkItem((state) =>
                    {
                        try
                        {
                            DownLoadFileDirect(fileItem.FullPath, fileItem.QueryFileName, Global.SQLConnectionString);
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine($"下载{fileItem.PicName}失败：{ex.Message}");
                        }
                        finally
                        {
                            semaphore.Release();
                            resetEvents[index].Set();
                        }
                    });

                    // 进度条不变
                    int expectedProgress = 100 * (processedCount + 1) / totalCount;
                    expectedProgress = Math.Max(0, Math.Min(100, expectedProgress));
                    progressForm.UpdateProgress(expectedProgress);
                    progressForm.UpdateText(string.Format("正在下载 {0} 个文件，请稍等...", totalCount));
                    Application.DoEvents();
                    processedCount++;
                }

                // 等待所有线程完成 + 释放资源
                for (int i = 0; i < resetEvents.Length; i++)
                {
                    resetEvents[i].WaitOne();
                    resetEvents[i].Dispose(); // 释放ManualResetEvent
                }
                int successCount = 0;
                int failCount = 0;
                foreach (var fileItem in fileList)
                {
                    string fullPath = fileItem.FullPath;
                    if (File.Exists(fullPath) && new FileInfo(fullPath).Length > 0)
                    { successCount++; }
                    else
                    { failCount++; }
                }

                //1.下载目录
                int specialFileSuccess = 0;
                int specialFileFail = 0;
                string mlSourceFileName = "000金具图目录.dwg";
                string mlNewFileName = $"{Global.Config.ProInf.ProjNum}-D06-000 目录.dwg";
                string mlFullPath = Path.Combine(savePath, mlNewFileName);
                try
                {
                    DownLoadFileDirect(mlFullPath, mlSourceFileName, Global.SQLConnectionString);
                    specialFileSuccess++;
                }
                catch
                {
                    specialFileFail++;
                }

                // ========== 【新增核心逻辑：下载指定的两个文件 - 结束】 ==========
                progressForm.UpdateProgress(100);
                progressForm.UpdateText(string.Format("下载完成！成功{0}个 | 失败{1}个 | 跳过{2}个",
                    successCount, failCount, skipCount));
                Application.DoEvents();
                Thread.Sleep(800);
                progressForm.Close();

                // 最终提示
                MessageBox.Show(string.Format("下载完成！\n成功：{0} | 失败：{1} | 跳过：{2}\n路径：{3}",
                    successCount, failCount, skipCount, savePath),
                    "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(string.Format("程序异常：{0}\n{1}", ex.Message, ex.StackTrace),
                    "严重错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                // 恢复按钮状态
                if (btn != null) btn.Enabled = true;
            }
        }


        /// <summary>
        /// 下载OPGW金具串图按钮点击事件
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void OpgwBtnGenerate_Click(object sender, EventArgs e)
        {
            // 禁用按钮防止重复点击
            Button btn = sender as Button;
            if (btn != null) btn.Enabled = false;

            try
            {
                if (dgvGoldTool == null)
                {
                    MessageBox.Show("数据表格对象未初始化！", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    if (btn != null) btn.Enabled = true;
                    return;
                }
                if (dgvGoldTool.Rows.Count == 0)
                {
                    MessageBox.Show("表格中无有效图纸数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }

                // 先统计并筛选第一列不是"接地装置"的行
                List<DataGridViewRow> filteredRows = new List<DataGridViewRow>();
                int DeviceCount = 0; // 不是"接地装置"的行数
                int totalRows = 0;

                foreach (DataGridViewRow row in dgvGoldTool.Rows)
                {
                    if (row.IsNewRow) continue;
                    totalRows++;

                    // 获取第一列的值（通过索引0，也可以用列名：row.Cells["列名"].Value）
                    string firstColumnValue = row.Cells[0].Value?.ToString()?.Trim() ?? "";
                    filteredRows.Add(row);
                    DeviceCount++;
                }

                // 新增校验：如果筛选后无数据，直接返回
                if (DeviceCount == 0)
                {
                    MessageBox.Show("表格中无“金具串”的有效数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }

                // 2. 选择保存路径
                string savePath = string.Empty;
                using (FolderBrowserDialog folderDialog = new FolderBrowserDialog())
                {
                    folderDialog.Description = "请选择文件保存路径";
                    folderDialog.ShowNewFolderButton = true;

                    if (folderDialog.ShowDialog() != DialogResult.OK)
                    {
                        MessageBox.Show("已取消路径选择。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        if (btn != null) btn.Enabled = true;
                        return;
                    }
                    savePath = folderDialog.SelectedPath;
                }

                //3.预处理文件列表
                List<FileDownloadItem> fileList = new List<FileDownloadItem>();
                int skipCount = 0;
                int fileSequenceNumber = 1;
                var rows = filteredRows;
                foreach (DataGridViewRow row in rows)
                {
                    string picName = row.Cells["ColPictureName"].Value?.ToString()?.Trim() ?? "";
                    if (string.IsNullOrWhiteSpace(picName) || picName == "未找到" || picName == "查询失败")
                    {
                        skipCount++;
                        continue;
                    }

                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(picName);
                    string sequenceStr = fileSequenceNumber.ToString("D3");// D3表示补零到3位，2会变成002
                    string newFileName = string.Format("{0}-D07-{1} {2}.dwg", Global.Config.ProInf.ProjNum, sequenceStr, fileNameWithoutExt);
                    string fullPath = Path.Combine(savePath, newFileName);

                    fileList.Add(new FileDownloadItem
                    {
                        Row = row,
                        FullPath = fullPath,
                        PicName = picName,
                        QueryFileName = string.Format("{0}.dwg", fileNameWithoutExt)
                    });

                    fileSequenceNumber++;
                }

                int totalCount = fileList.Count;
                if (totalCount == 0)
                {
                    MessageBox.Show("无有效图纸可下载！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    if (btn != null) btn.Enabled = true;
                    return;
                }

                // 4.下载文件
                ProgressBarForm progressForm = new ProgressBarForm();
                progressForm.Show();
                int processedCount = 0;
                object lockObj = new object();                
                Semaphore semaphore = new Semaphore(2, 2);// 控制并发数                
                ManualResetEvent[] resetEvents = new ManualResetEvent[fileList.Count];// 用于等待所有线程完成

                for (int i = 0; i < fileList.Count; i++)
                {
                    resetEvents[i] = new ManualResetEvent(false);
                    var fileItem = fileList[i];
                    int index = i;

                    semaphore.WaitOne();

                    ThreadPool.QueueUserWorkItem((state) =>
                    {
                        try
                        {
                            DownLoadFileDirect(fileItem.FullPath, fileItem.QueryFileName, Global.SQLConnectionString);
                        }
                        catch (Exception ex)
                        {
                            System.Diagnostics.Debug.WriteLine($"下载{fileItem.PicName}失败：{ex.Message}");
                        }
                        finally
                        {
                            semaphore.Release();
                            resetEvents[index].Set();
                        }
                    });

                    // 进度条不变
                    int expectedProgress = 100 * (processedCount + 1) / totalCount;
                    expectedProgress = Math.Max(0, Math.Min(100, expectedProgress));
                    progressForm.UpdateProgress(expectedProgress);
                    progressForm.UpdateText(string.Format("正在下载 {0} 个文件，请稍等...", totalCount));
                    Application.DoEvents();
                    processedCount++;
                }

                // 等待所有线程完成 + 释放资源
                for (int i = 0; i < resetEvents.Length; i++)
                {
                    resetEvents[i].WaitOne();
                    resetEvents[i].Dispose(); // 释放ManualResetEvent
                }

                // ========== 结果统计（结果导向，100%准确） ==========
                int successCount = 0;
                int failCount = 0;
                foreach (var fileItem in fileList)
                {
                    string fullPath = fileItem.FullPath;
                    if (File.Exists(fullPath) && new FileInfo(fullPath).Length > 0)
                    {
                        successCount++;
                    }
                    else
                    {
                        failCount++;
                    }
                }
                
                int specialFileSuccess = 0;
                int specialFileFail = 0;

                //1.下载目录和其他配套图纸
                string mlSourceFileName = "OPGW光缆卷册目录.dwg";
                string mlNewFileName = $"{Global.Config.ProInf.ProjNum}-D07-000 OPGW光缆卷册目录.dwg"; // 新命名规则
                string mlFullPath = Path.Combine(savePath, mlNewFileName);
                try
                {
                    DownLoadFileDirect(mlFullPath, mlSourceFileName, Global.SQLConnectionString);
                    specialFileSuccess++;
                }
                catch
                {
                    specialFileFail++;
                }

                
                // 2. 下载引下文件
                mlSourceFileName = "OPGW门型构架处引下布置示意图.dwg"; // 数据库中的原始文件名
                mlNewFileName = $"{Global.Config.ProInf.ProjNum}-D07-00X OPGW门型构架处引下布置示意图.dwg"; //新命名规则
                mlFullPath = Path.Combine(savePath, mlNewFileName);
                try
                {
                    DownLoadFileDirect(mlFullPath, mlSourceFileName, Global.SQLConnectionString);
                    specialFileSuccess++;
                }
                catch
                {
                    specialFileFail++;
                }

                // 3. 下载引下文件
                mlSourceFileName = "OPGW杆塔处引下布置示意图.dwg"; // 数据库中的原始文件名
                mlNewFileName = $"{Global.Config.ProInf.ProjNum}-D07-00X OPGW杆塔处引下布置示意图.dwg"; // 新命名规则
                mlFullPath = Path.Combine(savePath, mlNewFileName); 
                try
                {
                    DownLoadFileDirect(mlFullPath, mlSourceFileName, Global.SQLConnectionString);
                    specialFileSuccess++;
                }
                catch
                {
                    specialFileFail++;
                }

                // 4. 下载说明书
                mlSourceFileName = "OPGW光缆施工图设计说明书.docx"; // 数据库中的原始文件名
                mlNewFileName = $"{Global.Config.ProInf.ProjNum}-D07-001 OPGW光缆施工图设计说明书.docx"; // 新命名规则
                mlFullPath = Path.Combine(savePath, mlNewFileName);
                try
                {
                    DownLoadFileDirect(mlFullPath, mlSourceFileName, Global.SQLConnectionString);
                    specialFileSuccess++;
                }
                catch
                {
                    specialFileFail++;
                }

                // ========== 【新增核心逻辑：下载指定的两个文件 - 结束】 ==========
                Program.UpdateLoginCount("生成光缆卷册图");//生成光缆卷册图的次数统计
                progressForm.UpdateProgress(100);
                progressForm.UpdateText(string.Format("下载完成！成功{0}个 | 失败{1}个 | 跳过{2}个",
                    successCount, failCount, skipCount));
                Application.DoEvents();
                Thread.Sleep(800);
                progressForm.Close();

                // 最终提示
                MessageBox.Show(string.Format("下载完成！\n成功：{0} | 失败：{1} | 跳过：{2}\n路径：{3}",
                    successCount, failCount, skipCount, savePath),
                    "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(string.Format("程序异常：{0}\n{1}", ex.Message, ex.StackTrace),
                    "严重错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                // 恢复按钮状态
                if (btn != null) btn.Enabled = true;
            }
        }


        /// <summary>
        /// 下载指定的单个特殊文件，目录和说明等
        /// </summary>
        /// <param name="savePath">保存路径</param>
        /// <param name="sourceFileName">数据库中的原始文件名</param>
        /// <param name="newFileName">新的文件名</param>
        /// <returns>是否下载成功</returns>
        private bool DownloadSpecialFile(string savePath, string sourceFileName, string newFileName)
        {
            try
            {
                string fullPath = Path.Combine(savePath, newFileName);

                if (File.Exists(fullPath))
                {
                    try { File.Delete(fullPath); }
                    catch { }
                }

                using (var conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    conn.Open();
                    string sql = "SELECT binary_data FROM files_tu WHERE LOWER(file_name) = LOWER(@FileName) LIMIT 1";
                    using (var cmd = new MySqlCommand(sql, conn))
                    {
                        cmd.Parameters.AddWithValue("@FileName", sourceFileName);

                        using (var reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                int idx = reader.GetOrdinal("binary_data");
                                if (!reader.IsDBNull(idx))
                                {
                                    // 一次性读取，极速写入
                                    byte[] data = (byte[])reader[idx];
                                    File.WriteAllBytes(fullPath, data);
                                    return true;
                                }
                            }
                        }
                    }
                }

                return false;
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// DataGridView单元格值变更事件（刷新图纸名称）
        /// </summary>
        private void DgvGoldTool_CellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            DataGridView dgv = sender as DataGridView;
            if (dgv == null) return;

            // 仅处理第2列（金具串型号）的修改
            if (e.ColumnIndex == 1 && e.RowIndex >= 0)
            {
                // 获取当前行的材料类型（第0列）
                string materialType = dgv.Rows[e.RowIndex].Cells[0].Value?.ToString()?.Trim() ?? "";
                // 获取修改后的型号（第1列）
                string newModel = dgv.Rows[e.RowIndex].Cells[e.ColumnIndex].Value?.ToString()?.Trim() ?? "";

                // 根据材料类型决定查询的表名
                string tableName = materialType == "接地装置" ? "ground_device" : "insulator_string";

                // 重新查询图纸名称
                string newPictureName = GetStrPictureNameByModel(newModel, tableName, materialType);

                // 更新第三列的图纸名称
                dgv.Rows[e.RowIndex].Cells["ColPictureName"].Value = newPictureName;
            }
        }
        // ========== 独立的事件处理方法（C#7.3 兼容） ==========
        /// <summary>
        /// DataGridView双击事件（触发第2列编辑）
        /// </summary>
        private void DgvGoldTool_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            DataGridView dgv = sender as DataGridView;
            if (dgv == null) return;

            // 仅处理第2列（金具串型号）的双击事件
            if (e.ColumnIndex == 1 && e.RowIndex >= 0)
            {
                DataGridViewCell cell = dgv.Rows[e.RowIndex].Cells[e.ColumnIndex];
                dgv.BeginEdit(true);
            }
        }


        private string GetPictureNameByModel(string model, string tableName)
        {
            try
            {
                // 1. 基础参数校验
                if (string.IsNullOrWhiteSpace(model)) return "无型号";
                if (string.IsNullOrWhiteSpace(tableName))
                {
                    MessageBox.Show("表名不能为空", "参数错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return "查询失败";
                }

                // 2. 表名白名单校验（核心安全措施，杜绝SQL注入）
                var allowedTables = new List<string> { "insulator_string", "ground_device" };
                if (!allowedTables.Contains(tableName))
                {
                    return "查询失败";
                }

                // 3. 拼接SQL（表名白名单校验后安全拼接，Model参数化）
                string query = $"SELECT PictureName FROM {tableName} WHERE Model = @Model";

                // 4. 构建参数（仅Model参数化，表名无参数）
                var parameters = new List<MySqlParameter>
                {
                    new MySqlParameter("@Model", MySqlDbType.VarChar)
                    {
                        Value = model ?? string.Empty,
                        Size = 255 // 限制长度，避免参数溢出
                    }
                };

                // 5. 执行查询（一次查询即可，根据表名转换对应实体）
                var dataTable = Global.dbSystem.GetDataTable(query, parameters.ToArray());
                if (dataTable == null || dataTable.Rows.Count == 0)
                {
                    return "未找到";
                }

                // 6. 根据表名转换实体并返回结果
                string pictureName = dataTable.Rows[0]["PictureName"]?.ToString() ?? "未找到";
                return pictureName;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"查询型号【{model}】的图纸名称失败：{ex.Message}", "数据库查询错误",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return "查询失败";
            }
        }

        /// <summary>
        /// DataGridView单元格值变更事件（刷新金具串图纸名称）
        /// </summary>
        /// <param name="model"></param>
        /// <returns></returns>
        private string GetStrPictureNameByModel(string model, string tableName, string desc)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(model)) return "无型号";

                // 表名白名单校验，防止SQL注入
                var allowedTables = new List<string> { "insulator_string", "ground_device" };
                if (!allowedTables.Contains(tableName))
                {
                    MessageBox.Show($"禁止访问表：{tableName}", "安全校验失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return "查询失败";
                }

                // 拼接SQL语句（表名通过白名单安全拼接，型号参数化）
                string query = $"SELECT PictureName FROM {tableName} WHERE Model = @Model";

                // 构建参数
                var parameters = new List<MySqlParameter>
                {
                    new MySqlParameter("@Model", MySqlDbType.VarChar)
                    {
                        Value = model ?? string.Empty,
                        Size = 255
                    }
                };

                // 执行查询并返回结果
                var dataTable = Global.dbSystem.GetDataTable(query, parameters.ToArray());
                if (dataTable == null || dataTable.Rows.Count == 0)
                {
                    return "未找到";
                }

                // 直接从DataTable读取结果，避免实体转换的复杂性
                return dataTable.Rows[0]["PictureName"]?.ToString() ?? "未找到";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"查询{desc}型号【{model}】的图纸名称失败：{ex.Message}",
                                "数据库查询错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return "查询失败";
            }
        }


        private void 云数据库管理ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Tablename = "云端数据库数据管理";
            CloudDataManage cloudDataManage = new CloudDataManage();
            cloudDataManage.Show();
        }

        private void 规划ToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void 关于软件功能ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "关于软件功能";
            string lblProcess =
                $"1.本软件主要用于架空线路的出图、计算、提资。主要功能如下：" +
                $"\r\n" +
                $"\r\n    (1)金具串、绝缘子、金具、接地、防振设置方案等数据的查阅、修改和补充(修改和补充需管理员权限)。" +
                $"\r\n" +
                $"\r\n    (2)杆塔明细表、定位检查表、光缆明细表、材料统计表、耐张串调长表、塔基坐标表等的生成。" +
                $"\r\n" +
                $"\r\n    (3)接地图、金具串图、光缆金具图等的生成。" +
                $"\r\n" +
                $"\r\n    (4)杆塔荷载计算、悬垂串跳线串的风偏计算。" +
                $"\r\n" +
                $"\r\n    (5)直线塔悬垂串的选型。" +
                $"\r\n" +
                $"\r\n    (6)导地线张力计算。" +
                $"\r\n" +
                $"\r\n2.本软件可通过【图标生成】->【生成定位检查表】，将文件导入【架空输电线路电气计算软件】即可无缝衔接进行计算。";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }

        private void 关于界面参数ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "关于界面参数";
            string lblProcess =
                $"1.本软件界面参数可手动填写，也可通过【参数设置】导入和导出，导入时必须为标准格式的excel文件，数据格式必须正确，如导入的数据为空，则相应数据维持导入前数据不变。" +
                $"\r\n" +
                $"\r\n2.由于各功能模块均需使用主界面参数，计算前需仔细核对界面参数，确保正确。" +
                $"\r\n" +
                $"\r\n3.进行荷载计算、力学计算式、风偏计算时，如需使用不同计算公式，请在【计算公式设置】中修改。" +
                $"\r\n" +
                $"\r\n4.您所使用的导地线、金具串等数据均来自云数据库，计算前请在【云数据库浏览】中查询数据，如需补充或修改，请联系管理员。" +
                $"\r\n" +
                $"\r\n5.各类计算均需按照弹出对话框的要求导入相应标准格式的数据。";
            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }

        private void 生成光缆卷册图ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 禁用按钮防止重复点击
            Cursor.Current = Cursors.WaitCursor;
            label1.ForeColor = Color.Black;
            label1.Text = "准备生成...";
            string sheetName = "光缆明细表";

            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Sheets xlWorkSheets = null;

            try
            {
                // 1. 配置文件选择对话框
                OpenFileDialog openFileDialog = new OpenFileDialog
                {
                    Title = $"请选择包含'{sheetName}'的excel",
                    Filter = "支持的文件格式|*.xls;*.xlsx;*.xlsm|Excel文件(*.xls;*.xlsx;*.xlsm)|*.xls;*.xlsx;*.xlsm",
                    FilterIndex = 1,
                    Multiselect = false,
                    RestoreDirectory = true,
                    CheckFileExists = true,
                    CheckPathExists = true
                };

                // 2. 提示用户确认
                DialogResult confirmResult = MessageBox.Show(
                    $"请选择包含安徽院标准版本'{sheetName}'的excel文件！\n是否继续？",
                    "提示",
                    MessageBoxButtons.OKCancel,
                    MessageBoxIcon.Warning);
                if (confirmResult != DialogResult.OK)
                {
                    label1.Text = "取消";
                    Cursor.Current = Cursors.Default;
                    return;
                }

                // 3. 选择文件并验证
                if (openFileDialog.ShowDialog() != DialogResult.OK)
                {
                    label1.Text = "未选择任何文件";
                    Cursor.Current = Cursors.Default;
                    return;
                }
                // ========== 关键修改：只有选择了文件后，才显示等待提示框 ==========
                FormHelper.ShowWaitForm();
                string excelFilePath = openFileDialog.FileName;

                // 初始化Excel应用（耗时操作）
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    FormHelper.CloseWaitForm(); // 启动失败时关闭提示框
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    Cursor.Current = Cursors.Default;
                    return;
                }
                xlApp.Visible = false;
                xlApp.DisplayAlerts = false;

                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                xlWorkSheets = xlWorkBook.Sheets;

                // 判断是否存在目标工作表（耗时操作）
                bool judgement01 = false;
                foreach (Excel.Worksheet sheet in xlWorkSheets)
                {
                    if (sheet.Name == sheetName)
                    {
                        judgement01 = true;
                        Marshal.ReleaseComObject(sheet);
                        break;
                    }
                }
                if (!judgement01)
                {
                    FormHelper.CloseWaitForm(); // 无工作表时关闭提示框
                    MessageBox.Show($"表里缺少名为“{sheetName}”的工作表，本操作终止");
                    Cursor.Current = Cursors.Default;
                    return;
                }

                // 数据校验（耗时操作）
                int rowMXB = 0;
                object[,] arrMXB;
                (arrMXB, rowMXB) = ExcelHelper.LoadExcelData(excelFilePath, sheetName, col_OPGWMXBHeader);
                if (rowMXB <= 1)
                {
                    FormHelper.CloseWaitForm(); // 无数据时关闭提示框
                    MessageBox.Show($"“{sheetName}”工作表为空，本操作终止");
                    Cursor.Current = Cursors.Default;
                    return;
                }
                // Excel表格式校验（耗时操作）
                Excel.Worksheet OPGWMXB = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;
                string[] arr = OPGWMXBHeader.ToArray();

                bool jud_TableHead = false;
                for (int i = 1; i <= col_OPGWMXBHeader; i++)
                {
                    if (!Convert.ToString(arrMXB[1, i]).Contains(arr[i - 1]))
                    {
                        jud_TableHead = true;
                        OPGWMXB.Cells[1, i].Interior.Color = ColorTranslator.ToOle(Color.Red);
                        MessageBox.Show($"第{i}列有问题，其表头行应该包含'{arr[i - 1]}'相关内容，本操作终止，请检查文件");
                        break;
                    }
                }
                if (jud_TableHead)
                {
                    FormHelper.CloseWaitForm(); // 表头错误时关闭提示框
                    MessageBox.Show($"{sheetName}中的表头行与 安徽院通用版本 表头行不一致，请检查！");
                    Cursor.Current = Cursors.Default;
                    return;
                }

                xlWorkBook.Close(false);
                Marshal.ReleaseComObject(xlWorkBook);
                xlWorkBook = null;

                xlApp.Quit();
                Marshal.ReleaseComObject(xlApp);
                xlApp = null;

                // 这一行加上，Excel 100% 彻底关闭，后台不会留进程
                GC.Collect();
                GC.WaitForPendingFinalizers();

                // 强制清理，确保 Excel 彻底消失
                GC.Collect();
                GC.WaitForPendingFinalizers();

                // 获取不重复数组（耗时操作）
                string[] WireStr = ArrayHelper.GetDistinctColumnARR(9, arrMXB);//excel表中，第几列就写几

                // 创建目标Form（核心逻辑完成）
                Form goldToolForm = new Form();
                goldToolForm.Text = "本工程使用的OPGW金具串型";
                goldToolForm.Size = new Size(800, 450);
                goldToolForm.StartPosition = FormStartPosition.CenterScreen;
                goldToolForm.FormBorderStyle = FormBorderStyle.Sizable;

                TableLayoutPanel panel = new TableLayoutPanel();
                panel.Dock = DockStyle.Fill;
                panel.ColumnCount = 1;
                panel.RowCount = 2;
                panel.RowStyles.Add(new RowStyle(SizeType.Percent, 90F));
                panel.RowStyles.Add(new RowStyle(SizeType.Percent, 10F));

                dgvGoldTool = new DataGridView(); // 直接使用类成员变量，因为在button按钮中也要访问
                dgvGoldTool.Dock = DockStyle.Fill;
                dgvGoldTool.AutoGenerateColumns = false;
                dgvGoldTool.AllowUserToAddRows = false;
                dgvGoldTool.ReadOnly = false;
                dgvGoldTool.ColumnHeadersDefaultCellStyle.Font = new Font("微软雅黑", 9, FontStyle.Bold);
                dgvGoldTool.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;

                // 第一列：金具串类型
                DataGridViewTextBoxColumn colType = new DataGridViewTextBoxColumn();
                colType.Name = "ColType";
                colType.HeaderText = "材料类型";
                colType.Width = 150;
                colType.ReadOnly = true;
                dgvGoldTool.Columns.Add(colType);

                // 第二列：金具串型号
                DataGridViewTextBoxColumn colModel = new DataGridViewTextBoxColumn();
                colModel.Name = "ColModel";
                colModel.HeaderText = "型号";
                colModel.Width = 200;
                colModel.ReadOnly = false;
                colModel.DefaultCellStyle.SelectionBackColor = Color.LightBlue;
                dgvGoldTool.Columns.Add(colModel);

                // 第三列：图纸名称
                DataGridViewTextBoxColumn colPictureName = new DataGridViewTextBoxColumn();
                colPictureName.Name = "ColPictureName";
                colPictureName.HeaderText = "图纸名称";
                colPictureName.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
                colPictureName.ReadOnly = true;
                dgvGoldTool.Columns.Add(colPictureName);

                // 填充数据
                foreach (string model in WireStr)
                {
                    if (!string.IsNullOrWhiteSpace(model))
                    {
                        string pictureName = GetPictureNameByModel(model, "insulator_string");
                        dgvGoldTool.Rows.Add("光缆金具串", model, pictureName);
                    }
                }
 
                // 绑定事件
                dgvGoldTool.CellDoubleClick += DgvGoldTool_CellDoubleClick;
                dgvGoldTool.CellValueChanged += DgvGoldTool_CellValueChanged;
                // 创建生成按钮

                Button btnGenerate = new Button();
                btnGenerate.Text = "生成OPGW金具串图";
                btnGenerate.Font = new Font("微软雅黑", 10, FontStyle.Regular);
                btnGenerate.Width = 120;
                btnGenerate.Margin = new Padding(10, 5, 20, 5);
                btnGenerate.Click += OpgwBtnGenerate_Click;

                // 创建按钮容器（用于横向排列两个按钮）
                Panel btnPanel = new Panel();
                btnPanel.Dock = DockStyle.Fill; // 占满原按钮所在行
                                                // 关键修改：将按钮停靠方式改为Right，实现整体在右侧
                btnGenerate.Dock = DockStyle.Right;
                btnPanel.Controls.Add(btnGenerate);

                // 添加控件（按钮容器放在第二行）
                panel.Controls.Add(dgvGoldTool, 0, 0);
                panel.Controls.Add(btnPanel, 0, 1);
                goldToolForm.Controls.Add(panel);

                // ========== 关键：显示目标Form前关闭等待提示框 ==========
                FormHelper.CloseWaitForm();

                // 显示目标Form
                goldToolForm.ShowDialog();

            }
            catch (Exception ex01)
            {
                MessageBox.Show($"操作错误：{ex01.Message}");
            }
            finally
            {
                // 主程序里已经释放过了，这里仅做兜底清理：万一前面异常没关掉，这里补一下
                if (xlWorkBook != null) { xlWorkBook.Close(false); Marshal.ReleaseComObject(xlWorkBook); }
                if (xlApp != null) { xlApp.Quit(); Marshal.ReleaseComObject(xlApp); }

                // 清空引用
                xlWorkBook = null;
                xlApp = null;
                xlWorkSheet = null;
                xlWorkSheets = null;

                // 强制回收，确保进程不留存
                GC.Collect();
                GC.WaitForPendingFinalizers();
                Cursor.Current = Cursors.Default;
            }
        }
        private void 孤立档力学计算ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            //SavePara();
            //Tablename = "全线路架线弧垂计算";
            //TowerLoad towerLoad = new TowerLoad();
            //towerLoad.Show();
        }

        private void 生成架线弧垂表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SavePara();
            Tablename = "全线路架线弧垂计算";
            TowerLoad towerLoad = new TowerLoad();
            towerLoad.Show();

        }
    }    
}
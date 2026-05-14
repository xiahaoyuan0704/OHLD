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
using System.Threading.Tasks;
using PdfiumViewer;
using System.ComponentModel;

namespace OHLD.UI
{
    public partial class TowerLoad : Form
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
                                                    "仅针对本塔前侧导线档，无防舞装置则为空或写0，有防舞装置如整体增重6%则填6"
                                                };
        public static List<string> TowerDataPrompt = new List<string> { "可为空，例：5C1", "不能为空，例：SJ3-3", "", "只能是1或2", "填写数字,也可为空", "", "填写数字,也可为空", "比下相高度高一层的定为中相，如无填0，也可为空", "比下相高度高两层的定为上相，如无填0，也可为空", "指地线挂点至最上一层导线挂点的垂距" };
        public static List<string> GTMXBHeader = new List<string> {"杆塔编号", "塔位里程m", "塔位高程m", "杆塔型式", "杆塔呼高m", "桩号", "档距m", "参考线长m", "不含耐张串线长m", "水平档距m",
                        "垂直档距m", "施工基面m", "耐张段长度/代表档距m", "转角度数", "接地型式", "导线金具串型", "导线金具串数", "导线绝缘子材质", "导线绝缘子型号", "导线绝缘子每肢片数",
                        "跳线金具串型", "跳线金具串数量", "跳线绝缘子材质", "跳线绝缘子型号", "跳线绝缘子每肢片数", "地线金具串型", "地线金具串数量", "地线绝缘子材质", "地线绝缘子型号", "地线绝缘子每肢片数",
                        "悬垂串重锤片数", "跳线串重锤片数", "导地线接头", "导线间隔棒数", "导线防振锤数", "地线防振锤数", "交叉跨越物", "气象区", "导线型号", "地线型号",
                        "总相数", "转角/度", "转角/分", "转角/秒", "导线安全系数", "地线安全系数","单侧垂直档距m"};
        public int col_GTMXBHeader = GTMXBHeader.Count;
        public TowerLoad()
        {
            InitializeComponent();
            this.FormClosing += TowerLoad_FormClosing;
            tabControl1.SelectedIndexChanged += TabControl1_SelectedIndexChanged;
            DataGridViewHelper.EnableDoubleBuffering(this.DG_ProjData);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.EnableDoubleBuffering(this.DG_TowerData);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.EnableDoubleBuffering(this.DG_Unbalance);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.AddRowNumbers(this.DG_ProjData);//datagridview添加行号
            DataGridViewHelper.AddRowNumbers(this.DG_TowerData);//datagridview添加行号
            DataGridViewHelper.AddRowNumbers(this.DG_Unbalance);//datagridview添加行号
            RightClick();// 创建右键菜单
        }

        private bool isFormLoading = false;

        private void TowerLoad_Load(object sender, EventArgs e)
        {
            this.Text = OverHLDesign.Tablename;//给窗体命名
            DataGridViewHelper.BindColumnTooltips(DG_ProjData, ProjDataPrompt);//给DataGridView每一列设置注释提醒
            DataGridViewHelper.BindColumnTooltips(DG_TowerData, TowerDataPrompt);//给DataGridView每一列设置注释提醒
            ProjPhase.Minimum = 1;
            ProjPhase.Maximum = 12;

            ProjGroundwire.Minimum = 0;
            ProjGroundwire.Maximum = 4;
            Txstr.Minimum = 0;//设置跳线串数最大最小值
            Txstr.Maximum = 4;
            TxHammerWeight.Minimum = 0;//设置跳线重锤质量最大最小值
            TxHammerWeight.Maximum = 4000;
            Bwire5mm.Items.Add("是");//根据鲍松2025年10月30日的要求，将地线张力计算时是否考虑5mm地线改为可选项，默认为是。
            Bwire5mm.Items.Add("否");
            Bwire5mm.Text = "是";

            TyphoonArea.Items.Add("是");
            TyphoonArea.Items.Add("否");
            TyphoonArea.Text = "否";
            Grh.Items.Add("A");
            Grh.Items.Add("B");
            Grh.Items.Add("C");
            Grh.Items.Add("D");
            Grh.Text = Global.CalPara.Grh;//地面粗糙度
            LineType.Items.Add("一类");
            LineType.Items.Add("二类");
            LineType.Items.Add("三类");

            isFormLoading = true;

            ProjVoltage.Text = Global.Config.ProInf.ProjVoltage;
            ProjVoltage.ReadOnly = true;//让这个ComboBox控件只读
            string query = "SELECT DISTINCT Circuit FROM voltageid WHERE Voltage = @Voltage ORDER BY Circuit ASC";

            // 2. 构造参数集合（key对应占位符，value对应实际值）
            var parameters = new List<MySqlParameter> { new MySqlParameter("@Voltage", ProjVoltage.Text.Trim()) };
            Common.MySqlHelper.FillComboBoxFromMySql(query, ProjCircuit, "Circuit", Global.SQLConnectionString, parameters.ToArray());// 连接云端数据库insulator表，为ComboBox：ProjCircuit下拉选项赋Circuit值
            ProjCircuit.Text = Convert.ToString(Global.Config.ProInf.ProjCircuit);

            ProjPhase.Value = Global.Config.ProInf.ProjPhase;
            ProjGroundwire.Value = Global.Config.ProInf.ProjGroundwire + Global.Config.ProInf.ProjOpgw;
            isFormLoading = false;
            query = "SELECT Txstr,TxHammerWeight,LineType,DistanceMidToLow,Xcstr FROM voltageid WHERE Voltage = @Voltage AND Circuit = @Circuit";//根据电压和回路查询对应的线路类型、常用跳线串数、常用跳线重锤质量、常用中下导线垂直距，常用导线悬垂串数，以下是防注入的写法
            var parameters01 = new List<MySqlParameter>
            {
                new MySqlParameter("@Voltage", ProjVoltage.Text.Trim()),
                new MySqlParameter("@Circuit", ProjCircuit.Text.Trim())
            };
            Voltageid voltageid = Global.dbSystem.GetDataTable(query, parameters01.ToArray()).ToSingleModel<Voltageid>();
            Txstr.Value = Convert.ToInt16(voltageid.Txstr.ToString());//跳线串数
            TxHammerWeight.Value = Convert.ToInt16(voltageid.TxHammerWeight.ToString());    //跳线重锤质量
            LineType.Text = voltageid.LineType.ToString();//线路类型
            DistanceMidToLow.Text = voltageid.DistanceMidToLow.ToString();//中下导线垂直距
            XcStr.Value = Convert.ToInt16(voltageid.Xcstr.ToString());//导线悬垂串数

            RearGroundWire.Items.Add("是");//后侧地线
            RearGroundWire.Items.Add("否");
            RearGroundWire.Text = "是";

            FrontGroundWire.Items.Add("是");//前侧地线
            FrontGroundWire.Items.Add("否");
            FrontGroundWire.Text = "是";

            XcStr.Minimum = 1;//设置导线悬垂串数最大最小值
            XcStr.Maximum = 2;
            XcStr.Value = 2;
            if (Global.Config.ProInf.ProjVoltage.Contains('±'))
            { XcStr.Value = 1; }
            SpacerUpDown1.Minimum = 0;//设置跳线间隔棒最大最小值
            SpacerUpDown1.Maximum = 20;
            if (Global.Config.ProInf.ProjVoltage.ToString() == "110")
            { SpacerUpDown1.Value = 0; }
            else
            {
                if (Global.Config.ProInf.ProjVoltage.ToString() == "220" || Global.Config.ProInf.ProjVoltage.ToString() == "330" || Global.Config.ProInf.ProjVoltage.ToString() == "500")
                { SpacerUpDown1.Value = 5; }
                else
                {
                    if (Global.Config.ProInf.ProjVoltage.ToString() == "±800")
                    { SpacerUpDown1.Value = 20; }
                }
            }
            TxTension1.Minimum = 0;//设置导线悬垂串数最大最小值
            TxTension1.Maximum = 1000;
            TxTension1.Value = 300;
            // 5 连接本地数据库，填写工程数据相关参数
            query = string.Format(@"SELECT * FROM {0}", "towerload_projdata");
            int Col = 62;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, ProjDataHead, Col, DG_ProjData);
            foreach (DataGridViewColumn column in DG_ProjData.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }
            // 6 连接本地数据库，填写杆塔数据相关参数
            query = string.Format(@"SELECT * FROM {0}", "towerload_towerdata");
            Col = 14;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, TowerDataHead, Col, DG_TowerData);
            // 7 连接本地数据库，填写不平衡张力相关参数
            query = string.Format(@"SELECT * FROM {0}", "towerload_unbalancedata");
            Col = 7;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, UnbalanceDataHead, Col, DG_Unbalance);

            StartTower.Items.Clear();
            // 确保DataGridView至少有数据
            if (DG_ProjData.Rows.Count > 1)
            {
                // 遍历从第2行到第10行
                for (int i = 1; i < DG_ProjData.Rows.Count - 1; i++)//因为第一个和最后一个塔缺少相邻塔的数据，所以无法开荷载，所以i不是从零开始的，也不是到最后一个塔结束的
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
            ProjCircuit.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读

            TyphoonArea.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            Grh.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            LineType.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            RearGroundWire.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            FrontGroundWire.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读

            tabPage1.Text = "工程数据";
            tabPage2.Text = "杆塔数据";
            tabPage3.Text = "纵向不平衡张力";

            if (Global.CalPara.CodeVersion == "DLT 5582-2020") // 如果采用新国标DLT 5582-2020计算
                NewVersion.Checked = true;
            else
                OldVersion.Checked = true;

            NewVersion.Enabled = false;//无法点击修改，因为调用的函数都是直接从Global.CalPara.CodeVersion取得的，这里改了也没有用，影响不到调用的函数
            OldVersion.Enabled = false;//无法点击修改，因为调用的函数都是直接从Global.CalPara.CodeVersion取得的，这里改了也没有用，影响不到调用的函数

            if (OverHLDesign.Tablename == "全线路杆塔荷载计算")
            {
                this.Text = "全线路杆塔荷载计算";
                关于生成成果的应用ToolStripMenuItem.Visible = false;
            }
            if (OverHLDesign.Tablename == "全线路架线弧垂计算")
            {
                this.Text = "全线路架线弧垂计算";
                关于生成成果的应用ToolStripMenuItem.Visible = false;
                关于纵向不平衡张力ToolStripMenuItem.Visible = false;
                tabControl1.TabPages.Remove(tabPage3);
                第4步导入不平衡张力表ToolStripMenuItem.Visible = false;
                ALLstart.Visible = false;
                winddeflection.Visible = false;

            }
            if (OverHLDesign.Tablename == "生成定位检查表")
            {
                this.Text = "生成定位检查表";
                foreach (Control control in groupBox1.Controls)
                {
                    control.Visible = false;// 设置单个控件隐藏
                }
                导出工程数据ToolStripMenuItem.Visible = false;
                第4步导入不平衡张力表ToolStripMenuItem.Visible = false;
                GroupBox规程选择.Visible = false;
                操作流程ToolStripMenuItem.Visible = false;
                关于杆塔数据ToolStripMenuItem.Visible = false;
                关于纵向不平衡张力ToolStripMenuItem.Visible = false;

                tabControl1.TabPages.Remove(tabPage2);
                tabControl1.TabPages.Remove(tabPage3);

                Button newButton = new Button();
                // 设置按钮位置（X=1342，Y=20）
                newButton.Location = new Point(1310, 30);
                // 可选：设置按钮的其他必要属性（避免按钮尺寸过小无法看见）
                newButton.Text = "生成定位检查表"; // 按钮显示文本
                newButton.Size = new Size(100, 35); // 按钮尺寸（宽120，高35）
                newButton.Name = "btnAdded"; // 按钮名称（便于后续查找
                groupBox1.Controls.Add(newButton);
                newButton.Click += new EventHandler(AddedButton_Click);
                newButton.Anchor = AnchorStyles.Top | AnchorStyles.Right;

                // ===================== 新增：给按钮设置 ToolTip =====================
                ToolTip toolTip2 = new ToolTip();
                toolTip2.SetToolTip(newButton, "生成文件仅需补充金具串单片绝缘子覆冰质量，即可导入架空输电线路电气计算软件");
                Remark00.Visible = false;
            }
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
                Remark00.Text = "注：1.上表“代表档距”及其之后的列，如无特殊说明，均指该塔前侧的参数。";
            }
            // 可根据需要添加其他选项卡切换时的文本设置逻辑
            else if (tabControl1.SelectedTab == tabPage2)
            {
                Remark00.Text = "注：1.杆塔模块、杆塔模块类别、规划水平档距、规划垂直档距可不填写；\n    2.如为交流单回塔则中下导线距填左右导线垂距(通常为0)，上下导线距填中导对下导垂距，\n    地线支架高为地线对最上层导线的垂距。";
            }
            else if (tabControl1.SelectedTab == tabPage3)
            {
                Remark00.Text = "注：请通过纵向不平衡张力计算分别计算得到各工况\n    纵向不平衡张力（导线为每根子导线的张力）并整理成表，导入界面中。";
                Remark00.Visible = true;
            }
        }

        private void StartTower_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (StartTower.Text != "")
            { EndTower.Text = StartTower.Text; }
        }

        private void ProjCircuit_SelectedIndexChanged(object sender, EventArgs e)//界面上的回路数改变后，其他项目需要跟着改变
        {
            if (isFormLoading) return; // 忽略加载时的触发
            string query = "SELECT PhaseOfCircuit,Txstr,TxHammerWeight,LineType,DistanceMidToLow,Xcstr FROM voltageid WHERE Voltage = @Voltage AND Circuit = @Circuit";//根据电压和回路查询对应的线路类型、常用跳线串数、常用跳线重锤质量、常用中下导线垂直距，常用导线悬垂串数，以下是防注入的写法
            var parameters01 = new List<MySqlParameter>
            {
                new MySqlParameter("@Voltage", ProjVoltage.Text.Trim()),
                new MySqlParameter("@Circuit", ProjCircuit.Text.Trim())
            };
            Voltageid voltageid = Global.dbSystem.GetDataTable(query, parameters01.ToArray()).ToSingleModel<Voltageid>();
            ProjPhase.Value = Convert.ToInt16(voltageid.PhaseOfCircuit.ToString()) * Convert.ToInt16(ProjCircuit.Text);

            Txstr.Value = Convert.ToInt16(voltageid.Txstr.ToString());//跳线串数
            TxHammerWeight.Value = Convert.ToInt16(voltageid.TxHammerWeight.ToString());    //跳线重锤质量
            LineType.Text = voltageid.LineType.ToString();//线路类型
            DistanceMidToLow.Text = voltageid.DistanceMidToLow.ToString();//中下导线垂直距
            XcStr.Value = Convert.ToInt16(voltageid.Xcstr.ToString());//导线悬垂串数
        }
        // 转换方法保持不变，但注意：YourClassName需替换为当前类的名称
        private static T ConvertValue<T>(object value)
        {
            // 处理null或空白值
            if (value == null || (value is string str && string.IsNullOrWhiteSpace(str)))
            {
                Type targetType = typeof(T);
                if (targetType == typeof(int) || targetType == typeof(double))
                    return (T)(object)0;
                else if (targetType == typeof(string))
                    return (T)(object)"Empty";
                else
                    return default(T);
            }

            // 尝试转换非空值
            try
            {
                return (T)Convert.ChangeType(value, typeof(T));
            }
            catch
            {
                return default(T);
            }
        }

        /// <summary>
        /// 导线覆冰等纵向不平衡张力实际计算结果，耀中那个程序里还有正负号，所以这里给他转换为绝对值
        /// </summary>
        /// <param name="query"></param>
        /// <param name="WireBundle">分裂数</param>
        /// <returns></returns>
        private static object[] IceUnbance_Wire(string query, int WireBundle, OleDbParameter[] parameters)
        {
            TowerLoadUnbalance towerLoadUnbalance = Global.dbProject.GetDataTable(query, parameters).ToSingleModel<TowerLoadUnbalance>();

            double? W_Unbalance = null;
            double? W_ThreeCrossOver = null;
            double? W_RareIce = null;

            if (towerLoadUnbalance != null)
            {
                // ✅ 在这里直接加 Math.Abs 绝对值
                W_Unbalance = towerLoadUnbalance.WireUnbalance != 0
                    ? (double?)Math.Abs(WireBundle * towerLoadUnbalance.WireUnbalance)
                    : null;

                W_ThreeCrossOver = towerLoadUnbalance.WireThreeCrossOver != 0
                    ? (double?)Math.Abs(WireBundle * towerLoadUnbalance.WireThreeCrossOver)
                    : null;

                W_RareIce = towerLoadUnbalance.WireRareIce != 0
                    ? (double?)Math.Abs(WireBundle * towerLoadUnbalance.WireRareIce)
                    : null;
            }

            object[] UnbalWire_F = new object[3];
            UnbalWire_F[0] = W_Unbalance.HasValue ? (object)W_Unbalance.Value : System.Reflection.Missing.Value;
            UnbalWire_F[1] = W_ThreeCrossOver.HasValue ? (object)W_ThreeCrossOver.Value : System.Reflection.Missing.Value;
            UnbalWire_F[2] = W_RareIce.HasValue ? (object)W_RareIce.Value : System.Reflection.Missing.Value;
            return UnbalWire_F;
        }
        /// <summary>
        /// 地线覆冰等纵向不平衡张力实际计算结果，耀中那个程序里还有正负号，所以这里给他转换为绝对值
        /// </summary>
        /// <param name="query"></param>
        /// <param name="WireBundle">分裂数</param>
        /// <returns></returns>
        private static object[] IceUnbance_BWire(string query, int WireBundle, OleDbParameter[] parameters)
        {
            TowerLoadUnbalance towerLoadUnbalance = Global.dbProject.GetDataTable(query, parameters).ToSingleModel<TowerLoadUnbalance>();

            double? W_Unbalance = null;
            double? W_ThreeCrossOver = null;
            double? W_RareIce = null;

            if (towerLoadUnbalance != null)
            {
                // 内部直接取绝对值，一了百了
                W_Unbalance = towerLoadUnbalance.BWireUnbalance != 0
                    ? (double?)Math.Abs(WireBundle * towerLoadUnbalance.BWireUnbalance)
                    : null;

                W_ThreeCrossOver = towerLoadUnbalance.BWireThreeCrossOver != 0
                    ? (double?)Math.Abs(WireBundle * towerLoadUnbalance.BWireThreeCrossOver)
                    : null;

                W_RareIce = towerLoadUnbalance.BWireRareIce != 0
                    ? (double?)Math.Abs(WireBundle * towerLoadUnbalance.BWireRareIce)
                    : null;
            }

            object[] UnbalWire = new object[3];
            UnbalWire[0] = W_Unbalance.HasValue ? (object)W_Unbalance.Value : System.Reflection.Missing.Value;
            UnbalWire[1] = W_ThreeCrossOver.HasValue ? (object)W_ThreeCrossOver.Value : System.Reflection.Missing.Value;
            UnbalWire[2] = W_RareIce.HasValue ? (object)W_RareIce.Value : System.Reflection.Missing.Value;
            return UnbalWire;
        }
        /// <summary>
        /// 用杆塔明细表生成工程数据表
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void 用杆塔明细表生成ToolStripMenuItem_Click(object sender, EventArgs e)//用杆塔明细表生成工程数据表
        {
            string sheetNameGTMXB = "本工程杆塔明细表";
            // 1. 先弹出确认-取消提示框
            DialogResult confirmResult = MessageBox.Show(
                $"请准备包含表名为【{sheetNameGTMXB}】和【MXB】的excel文件\r\n并且其中没有名为【工程数据】的工作表\r\n是否继续选择文件？",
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
                bool judgement01 = false;//作为是否有导入MXB的判断
                bool judgement02 = false;//作为是否有本工程杆塔明细表的判断
                bool judgement03 = false;//作为是否有工程数据的判断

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
                        if (sheet.Name == "工程数据")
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
                        MessageBox.Show("表里已有名为【工程数据】的工作表，本操作终止");
                        return false;
                    }
                    return true;
                }

                if (!CheckValidation())
                {
                    xlApp.Visible = true;
                    return; // 后续finally会处理释放
                }
                xlGTMXB = xlWorkBook.Sheets[sheetNameGTMXB] as Excel.Worksheet;
                int rowGTMXB = 0;//本工程杆塔明细表的行数
                object[,] arrGTMXB;
                (arrGTMXB, rowGTMXB) = ExcelHelper.LoadExcelData(excelFilePath, sheetNameGTMXB, 47);//将本工程杆塔明细表导入二维数组，行数也取出来放到变量rowmxb

                string[] arr = GTMXBHeader.ToArray();
                //比对二维数组的第一行(也就是表头行)与arr数组的每一个元素是不是一致，作为要导入的列是否有问题的判断
                bool jud_TableHead = false;

                for (int i = 1; i <= col_GTMXBHeader; i++)
                {
                    if (!Convert.ToString(arrGTMXB[1, i]).Contains(arr[i - 1]))
                    {
                        jud_TableHead = true;
                        ExcelHelper.SetCellBackColor(xlGTMXB, 1, i, Color.Red);
                        MessageBox.Show($"第{i}列有问题，其表头行应该包含'{arr[i - 1]}'相关内容，本操作终止，请检查文件", "表头校验失败", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        continue;
                    }
                }
                if (jud_TableHead == true)
                {
                    MessageBox.Show("“本工程杆塔明细表”中的表头行与 安徽院通用的杆塔明细表 表头行不一致（列数、表头行文字均不允许修改），请检查！", "表头校验失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    xlApp.Visible = true;
                    return;
                }

                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();
                progressForm.Text = "开始处理表格，请稍等……";

                string sheetNameMXB = "MXB";
                xlmxb = xlWorkBook.Sheets[sheetNameMXB] as Excel.Worksheet;
                int rowmxb = 0;//导入MXB的行数
                object[,] arrmxb;
                (arrmxb, rowmxb) = ExcelHelper.LoadExcelData(excelFilePath, sheetNameMXB, 51);//将MXB导入二维数组，行数也取出来放到变量rowmxb
                int rowproj = (rowGTMXB - 1) / 2;//杆塔明细表中每个杆塔对应两行数据，再加上表头行，现在工程数据表要每个杆塔对应一行数据，所以减1除以2

                // 新建工程数据表
                xlPPara = (Excel.Worksheet)xlWorkBook.Sheets.Add(Type.Missing, Type.Missing, Type.Missing, Type.Missing);
                xlPPara.Name = "工程数据";
                ExcelHelper.SetRangeValue(xlPPara, 1, 1, 1, ProjDataHead.Count, ProjDataHead.ToArray());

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
                ExcelHelper.AddCellComment(xlPPara, 1, 11, "程序:\n暂全部按非三级舞动区取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 12, "程序:\n暂全部按非三跨区取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 13, "程序:\n暂全部按非稀有覆冰区取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 14, "程序:\n暂全部按-5取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 15, $"程序:\n暂全部按10取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 16, $"程序:\n暂全部按10取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 17, $"程序:\n暂全部按15取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 18, $"程序:\n暂全部按" + hdao + "取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 19, $"程序:\n暂全部按" + hdi + "取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 23, $"程序:\n暂按杆塔明细表AS列取值，请注意修改");//导线安全系数
                ExcelHelper.AddCellComment(xlPPara, 1, 24, $"程序:\n暂全部按0.25取值，请注意修改");//导线安全系数
                ExcelHelper.AddCellComment(xlPPara, 1, 38, $"程序:\n暂按杆塔明细表AT列取值，请注意修改");//地线安全系数
                ExcelHelper.AddCellComment(xlPPara, 1, 39, $"程序:\n暂全部按0.25取值，请注意修改");
                ExcelHelper.AddCellComment(xlPPara, 1, 62, $"程序:\n例：如需增加6.5%。则填写6.5");

                // 设置单元格格式（每个Range都释放）
                ExcelHelper.SetRangeBackColor(xlPPara, "J1:L1", Color.Yellow);
                ExcelHelper.SetRangeBackColor(xlPPara, "M1:P1", Color.Green);
                ExcelHelper.SetRangeBackColor(xlPPara, "R1:S1", Color.Yellow);
                ExcelHelper.SetRangeBackColor(xlPPara, "T1:AH1", Color.Green);
                ExcelHelper.SetRangeBackColor(xlPPara, "AV1:AZ1", Color.Yellow);
                ExcelHelper.SetRangeBackColor(xlPPara, "BH1:BJ1", Color.Yellow);
                ExcelHelper.SetBordersLine(xlPPara, $"A1:BJ{rowproj + 1}", Excel.XlLineStyle.xlContinuous);

                ExcelHelper.SetColumnWidth(xlPPara, "A:J", 12);
                ExcelHelper.SetColumnWidth(xlPPara, "I:I", 30);
                ExcelHelper.SetColumnWidth(xlPPara, "K:AZ", 25);
                ExcelHelper.SetColumnWidth(xlPPara, "BA:BJ", 12);

                // 设置字体颜色
                ExcelHelper.SetRangeFontColor(xlPPara, "J:S", Color.Red);
                ExcelHelper.SetRangeFontColor(xlPPara, "W:X", Color.Red);
                ExcelHelper.SetRangeFontColor(xlPPara, "Z:Z", Color.Red);
                ExcelHelper.SetRangeFontColor(xlPPara, "AE:AE", Color.Red);
                ExcelHelper.SetRangeFontColor(xlPPara, "AL:AM", Color.Red);
                ExcelHelper.SetRangeFontColor(xlPPara, "AW:AW", Color.Red);

                // 数据下拉选项
                ExcelHelper.SetRangeValidation(xlPPara, $"B2:B{rowproj + 1}", new List<string> { "1", "2" });
                ExcelHelper.SetRangeValidation(xlPPara, $"J2:J{rowproj + 1}", new List<string> { "平丘", "山地" });
                ExcelHelper.SetRangeValidation(xlPPara, $"K2:M{rowproj + 1}", new List<string> { "是", "否" });
                ExcelHelper.SetRangeValidation(xlPPara, $"AA2:AA{rowproj + 1}", new List<string> { "复合", "瓷", "玻璃" });
                ExcelHelper.SetRangeValidation(xlPPara, $"AF2:AF{rowproj + 1}", new List<string> { "复合", "瓷", "玻璃" });
                ExcelHelper.SetRangeValidation(xlPPara, $"V2:V{rowproj + 1}", new List<string> { "1", "2", "3", "4", "5", "6", "7", "8" });// 绝缘子数量

                ExcelHelper.SetRangeValidation(xlPPara, $"AK2:AK{rowproj + 1}", new List<string> { "1", "2" });// 地线分裂数
                ExcelHelper.SetRangeValidation(xlPPara, $"AO2:AO{rowproj + 1}", new List<string> { "复合", "瓷", "玻璃" });
                ExcelHelper.SetRangeValidation(xlPPara, $"AS2:AS{rowproj + 1}", new List<string> { "复合", "瓷", "玻璃" });
                ExcelHelper.SetRangeValidation(xlPPara, $"AX2:AX{rowproj + 1}", new List<string> { "复合", "瓷", "玻璃" });

                object[,] ProjArr = new object[rowproj + 1, 62];//工程数据，由杆塔明细表确定行数

                for (int i = 0; i < rowproj; i++)//将杆塔明细表中的数据和导入MXB中的数据处理好后放入ProjArr的二维数组里，然后将这个二维数组直接赋值到excel表，这样快。
                {
                    if (rowproj <= 0) continue;
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (rowproj)));
                    progressForm.Text = $"正在处理excel表格格式，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新

                    ProjArr[i, 0] = arrGTMXB[i * 2 + 2, 1]; //杆塔编号arrGTMXB的第1行是表头，第2行是内容
                    ProjArr[i, 1] = Convert.ToString(arrGTMXB[i * 2 + 1, 13]) != "" ? 2 : 1; //杆塔类型（耐张塔2/直线塔1）
                    ProjArr[i, 2] = arrGTMXB[i * 2 + 2, 4]; //杆塔型式
                    ProjArr[i, 3] = arrGTMXB[i * 2 + 2, 5];///呼高
                    ProjArr[i, 4] = arrGTMXB[i * 2 + 3, 7]; //档距
                    ProjArr[i, 5] = arrGTMXB[i * 2 + 2, 10]; //水平档距
                    ProjArr[i, 6] = arrGTMXB[i * 2 + 2, 11]; //垂直档距
                    string ls = Convert.ToString(arrGTMXB[i * 2 + 3, 13]);//代表档距
                    ProjArr[i, 7] = ls != "" ? ls.Split('/')[1] : (i > 0 ? ProjArr[i - 1, 7] : "");
                    ProjArr[i, 8] = arrGTMXB[i * 2 + 3, 38];//气象区
                    ProjArr[i, 9] = "山地";//地形，用于断线张力计算
                    ProjArr[i, 10] = "否";//舞动区
                    ProjArr[i, 11] = "否";//三跨区
                    ProjArr[i, 12] = "否";//稀有覆冰
                    ProjArr[i, 13] = -5;//稀有覆冰的气温
                    ProjArr[i, 14] = 10;//稀有覆冰的风速
                    ProjArr[i, 15] = 10;//稀有覆冰导线的覆冰厚度
                    ProjArr[i, 16] = 15;//稀有覆冰地线的覆冰厚度
                    ProjArr[i, 17] = hdao; //导线计算高度
                    ProjArr[i, 18] = hdi;//地线计算高度
                    ProjArr[i, 19] = arrGTMXB[i * 2 + 3, 39];//导线型号

                    if (i == rowproj - 1)
                    { ProjArr[i, 20] = 0; }//第一行数据的后侧没有数据，只能写0
                    else//导线挂点高差☆
                    {
                        try
                        {
                            double val1 = Convert.ToDouble(arrGTMXB[i * 2 + 4, 3]);
                            double val2 = Convert.ToDouble(arrGTMXB[i * 2 + 4, 5]);
                            double val3 = Convert.ToDouble(arrGTMXB[i * 2 + 2, 3]);
                            double val4 = Convert.ToDouble(arrGTMXB[i * 2 + 2, 5]);
                            ProjArr[i, 20] = Math.Round(val1 + val2 - val3 - val4, 2);
                        }
                        catch
                        {
                            ProjArr[i, 20] = "";
                        }
                    }
                    ProjArr[i, 21] = Global.Config.ProInf.ProjWire;//导线分裂数
                    ProjArr[i, 22] = arrGTMXB[i * 2 + 3, 45]; //导线安全系数
                    ProjArr[i, 23] = 0.25;
                    ProjArr[i, 24] = arrGTMXB[i * 2 + 2, 16]; //导线金具串
                    //Y列是V串夹角，这一列没有数据
                    ProjArr[i, 26] = arrGTMXB[i * 2 + 2, 18];//绝缘子类型
                    ProjArr[i, 27] = arrGTMXB[i * 2 + 2, 19];//绝缘子型号
                    ProjArr[i, 28] = arrGTMXB[i * 2 + 2, 20]; //绝缘子片数
                    ProjArr[i, 29] = arrGTMXB[i * 2 + 3, 16];//导线绝缘子串型号
                    //AD列是V串夹角，这一列没有数据
                    ProjArr[i, 31] = arrGTMXB[i * 2 + 3, 18];//绝缘子类型
                    ProjArr[i, 32] = arrGTMXB[i * 2 + 3, 19];//绝缘子型号
                    ProjArr[i, 33] = arrGTMXB[i * 2 + 3, 20]; //绝缘子片数
                    ProjArr[i, 34] = arrGTMXB[i * 2 + 3, 40]; //地线型号

                    for (int j = 1; j < rowmxb; j++)//地线挂点高要从MXB里读取
                    {
                        if (Convert.ToString(arrmxb[j, 1]) == Convert.ToString(ProjArr[i, 0]))
                        {
                            try
                            {
                                double val1 = Convert.ToDouble(arrmxb[j + 1, 8]);
                                double val2 = Convert.ToDouble(arrmxb[j + 1, 4]);
                                double val3 = Convert.ToDouble(arrmxb[j, 8]);
                                double val4 = Convert.ToDouble(arrmxb[j, 4]);
                                ProjArr[i, 35] = Math.Round(val1 + val2 - val3 - val4, 2);
                            }
                            catch
                            {
                                ProjArr[i, 35] = "";
                            }
                            ProjArr[i, 59] = arrmxb[j, 47];//后侧垂直档距
                            ProjArr[i, 60] = arrmxb[j, 48];// 前侧垂直档距
                            break;
                        }
                    }
                    ProjArr[i, 36] = 1;//地线分裂数
                    ProjArr[i, 37] = arrGTMXB[i * 2 + 3, 46];//地线安全系数
                    ProjArr[i, 38] = 0.25; //地线平均运行张力系数
                    ProjArr[i, 39] = arrGTMXB[i * 2 + 2, 26]; //地线金具
                    ProjArr[i, 40] = arrGTMXB[i * 2 + 2, 28];//地线绝缘子材质
                    ProjArr[i, 41] = arrGTMXB[i * 2 + 2, 29];//地线绝缘子型号
                    ProjArr[i, 42] = arrGTMXB[i * 2 + 2, 30];//地线绝缘子片数
                    ProjArr[i, 43] = arrGTMXB[i * 2 + 3, 26]; //地线金具串
                    ProjArr[i, 44] = arrGTMXB[i * 2 + 3, 28];//地线绝缘子材质
                    ProjArr[i, 45] = arrGTMXB[i * 2 + 3, 29];//地线绝缘子型号
                    ProjArr[i, 46] = arrGTMXB[i * 2 + 3, 30]; //地线绝缘子片数
                    ProjArr[i, 47] = arrGTMXB[i * 2 + 2, 21]; //跳线串型号
                    //跳线串V串夹角
                    ProjArr[i, 49] = arrGTMXB[i * 2 + 2, 23];//跳线绝缘子材质
                    ProjArr[i, 50] = arrGTMXB[i * 2 + 2, 24];//跳线绝缘子型号
                    ProjArr[i, 51] = arrGTMXB[i * 2 + 2, 25]; //跳线绝缘子片数
                    string protectfittings = Convert.ToString(arrGTMXB[i * 2 + 3, 31]);
                    if (protectfittings != "")
                    {
                        string[] arr1 = protectfittings.Split('*'); // 分割字符串为数组,防护金具
                        ProjArr[i, 52] = arr1[0];  //悬垂串重锤片数
                    }
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 3, 34]);
                    if (protectfittings != "" && protectfittings.Contains('*'))
                    {
                        string[] arr1 = protectfittings.Split('*'); // 分割字符串为数组,防护金具
                        ProjArr[i, 53] = arr1[0];  //导线间隔棒
                    }
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 2, 35]);
                    if (protectfittings != "" && protectfittings.Contains('*'))
                    {
                        string[] arr1 = protectfittings.Split('*'); // 分割字符串为数组,防护金具
                        ProjArr[i, 54] = arr1[0];  //后侧导线防震锤
                    }
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 3, 35]);
                    if (protectfittings != "" && protectfittings.Contains('*'))
                    {
                        string[] arr1 = protectfittings.Split('*'); // 分割字符串为数组,防护金具
                        ProjArr[i, 55] = arr1[0]; //前侧导线防震锤
                    }
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 2, 36]);
                    if (protectfittings != "" && protectfittings.Contains('*'))
                    {
                        string[] arr1 = protectfittings.Split('*'); // 分割字符串为数组,防护金具
                        ProjArr[i, 56] = arr1[0]; //后侧地线防震锤
                    }
                    protectfittings = Convert.ToString(arrGTMXB[i * 2 + 3, 36]);
                    if (protectfittings != "" && protectfittings.Contains('*'))
                    {
                        string[] arr1 = protectfittings.Split('*'); // 分割字符串为数组,防护金具
                        ProjArr[i, 57] = arr1[0]; //前侧地线防震锤
                    }
                    //转角度数
                    if ((arrGTMXB[i * 2 + 2, 42] == null || arrGTMXB[i * 2 + 2, 42].GetType() == typeof(int) || arrGTMXB[i * 2 + 2, 42].GetType() == typeof(double)) && (arrGTMXB[i * 2 + 2, 43] == null || arrGTMXB[i * 2 + 2, 43].GetType() == typeof(int) || arrGTMXB[i * 2 + 2, 43].GetType() == typeof(double)) && (arrGTMXB[i * 2 + 2, 44] == null || arrGTMXB[i * 2 + 2, 44].GetType() == typeof(int) || arrGTMXB[i * 2 + 2, 44].GetType() == typeof(double)))
                    { ProjArr[i, 58] = Math.Round(Convert.ToDouble(arrGTMXB[i * 2 + 2, 42]) + Convert.ToDouble(arrGTMXB[i * 2 + 2, 43]) / 60 + Convert.ToDouble(arrGTMXB[i * 2 + 2, 44]) / 3600, 2); }//转角度数
                }

                // 写入工程数据到Excel
                ExcelHelper.SetRangeValue(xlPPara, 2, 1, rowproj, 62, ProjArr);
                progressForm.Close();
                MessageBox.Show("已生成名为‘工程数据’的表，请补充完善后，进入第2步 导入工程数据表！");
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
        private void 导入工程数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Imput_projData();
        }
        private void Imput_projData()
        {
            string sheetName = "工程数据";//导入的表名称
            // 第一步：提前清空StartTower和EndTower（下拉选项+文本）
            // 解除可能的数据源绑定，确保清空生效
            StartTower.DataSource = null;
            EndTower.DataSource = null;
            // 清空下拉选项
            StartTower.Items.Clear();
            EndTower.Items.Clear();
            // 清空文本和选中状态
            StartTower.Text = string.Empty;
            EndTower.Text = string.Empty;
            StartTower.SelectedIndex = -1;
            EndTower.SelectedIndex = -1;
            // 强制刷新UI，避免残留
            Application.DoEvents();

            // 第二步：执行Excel导入
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, ProjDataHead, DG_ProjData);
            if (!importSuccess)
            {
                return;
            }

            // 第三步：DataGridView基础设置
            foreach (DataGridViewColumn column in DG_ProjData.Columns)//不允许按列排序
            {
                column.SortMode = DataGridViewColumnSortMode.NotSortable;
            }
            tabControl1.SelectedTab = tabPage1;//切换到第1个选项卡 

            // 第四步：导入下拉选项并设置默认文本
            if (DG_ProjData.Rows.Count > 2) // 需满足：至少有第二行（索引1）和倒数第二行（索引Rows.Count-2）
            {
                // 遍历从第2行（索引1）到倒数第二行（索引Rows.Count-2）
                for (int i = 1; i <= DG_ProjData.Rows.Count - 2; i++)
                {
                    // 获取第一列（索引0）的值，兼容null
                    object cellValueObj = DG_ProjData.Rows[i].Cells[0].Value;
                    if (cellValueObj == null || cellValueObj == DBNull.Value)
                    {
                        continue; // 跳过空值，避免异常
                    }
                    string cellValue = cellValueObj.ToString().Trim();
                    if (!string.IsNullOrEmpty(cellValue))
                    {
                        // 添加到两个ComboBox的下拉选项（去重处理）
                        if (!StartTower.Items.Contains(cellValue))
                        {
                            StartTower.Items.Add(cellValue);
                            EndTower.Items.Add(cellValue);
                        }
                    }
                }

                // 设置默认文本（取第一列第二行内容，即Items[0]）
                if (StartTower.Items.Count > 0)
                {
                    StartTower.Text = StartTower.Items[0].ToString();
                    EndTower.Text = StartTower.Items[0].ToString(); // 与StartTower默认文本一致
                }
            }
            else
            {
                // 数据行数不足时，提示用户
                MessageBox.Show("数据行数不足，无法导入杆塔编号到下拉框！");
            }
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

        private void 导出工程数据表ToolStripMenuItem_Click(object sender, EventArgs e)//导出工程数据表
        {
            DataGridViewHelper.PutOutExcel("工程数据", DG_ProjData);
        }
        /// <summary>
        /// 导入杆塔数据表
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void 导入杆塔数据表ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            string sheetName = "荷载计算用杆塔参数表";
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
        }

        private void 检查杆塔数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {

            bool isDataValid = CheckTowerData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }

        private void 导出杆塔数据表ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("荷载计算用杆塔参数表", DG_TowerData);
            tabControl1.SelectedTab = tabPage2;//切换到第2个选项卡
        }
        private void 导入不平衡张力ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string sheetName = "纵向不平衡张力";
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, UnbalanceDataHead, DG_Unbalance);
            if (!importSuccess)
            {
                return;
            }
            bool isDataValid = CheckUnbalanceData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }
        private void 检查不平衡张力ToolStripMenuItem_Click(object sender, EventArgs e)
        {

            bool isDataValid = CheckUnbalanceData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }

        private void 导出不平衡张力ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("纵向不平衡张力", DG_Unbalance);
            bool isDataValid = CheckUnbalanceData();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }
        /// <summary>
        /// 导出定位检查表
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void AddedButton_Click(object sender, EventArgs e)
        {
            ExportPositionChecklist();
        }

        private void TowerLoad_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中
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
        private bool CheckUnbalanceData()
        {
            bool[] jud_Num = new bool[6] { false, false, false, false, false, false };

            DG_Unbalance.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage3;//切换到第3个选项卡
            for (int j = 0; j < 6; j++)
            {
                for (int i = 0; i < DG_Unbalance.Rows.Count; i++)
                {
                    object cellValue = DG_Unbalance.Rows[i].Cells[j + 1].Value;
                    if (MathLibrary.IsNullOrEmpty(cellValue) || IsNumeric(cellValue.ToString()))
                    {
                        DG_Unbalance.Rows[i].Cells[j + 1].Style.BackColor = Color.White;
                    }
                    else
                    {
                        DG_Unbalance.Rows[i].Cells[j + 1].Style.BackColor = Color.Red;
                        jud_Num[j] = true;
                    }
                }
                if (jud_Num[j] == false)
                {
                    DG_Unbalance.Columns[j + 1].HeaderCell.Style.BackColor = Color.LightGreen;
                }
                else
                {
                    DG_Unbalance.Columns[j + 1].HeaderCell.Style.BackColor = Color.Red;
                }
            }

            bool isAllValid = !(jud_Num[0] && jud_Num[1] && jud_Num[2] && jud_Num[3] && jud_Num[4] && jud_Num[5]);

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

        private bool CheckTowerData()
        {
            bool jud_TowerType = false;//塔型
            bool jud_PracticalH = false;//呼高m
            bool jud_Hs = false;//规划水平档距m
            bool jud_Vs = false;//规划垂直档距m
            bool jud_Mid_Lowwire = false;//中下导线距m
            bool jud_Hi_Lowwire = false;//上下导线距m
            bool jud_Bwire_Hiwire = false;//地线对最上方导线垂距            
            bool jud_Lowwire = false;//下导线相数
            bool jud_Midwire = false;//中导线相数
            bool jud_Hiwire = false;//上导线相数
            bool jud_Bwire = false;//地线根数

            DG_TowerData.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage2;//切换到第2个选项卡

            for (int i = 0; i < DG_TowerData.Rows.Count; i++)
            {
                object cellValue = DG_TowerData.Rows[i].Cells[3].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue) || (cellValue.ToString() != "1" && cellValue.ToString() != "2"))// 杆塔类型，如果为空或（不等于1也不等于2）
                {
                    DG_TowerData.Rows[i].Cells[3].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerType = true;
                }
                else
                { DG_TowerData.Rows[i].Cells[3].Style.BackColor = Color.White; }

                cellValue = DG_TowerData.Rows[i].Cells[4].Value;//呼高，如果不是数字（为空已包含在内）
                if (cellValue == null || !IsNumeric(cellValue.ToString()))
                {
                    DG_TowerData.Rows[i].Cells[4].Style.BackColor = Color.Red;
                    jud_PracticalH = true;
                }
                else
                { DG_TowerData.Rows[i].Cells[4].Style.BackColor = Color.White; }

                cellValue = DG_TowerData.Rows[i].Cells[5].Value;//规划水平档距m，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[5].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[5].Style.BackColor = Color.Red;
                        jud_Hs = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[5].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[6].Value;//规划垂直档距m，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[6].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[6].Style.BackColor = Color.Red;
                        jud_Vs = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[6].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[7].Value;//中下导线距m，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[7].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[7].Style.BackColor = Color.Red;
                        jud_Mid_Lowwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[7].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[8].Value;//上下导线距m，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[8].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[8].Style.BackColor = Color.Red;
                        jud_Hi_Lowwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[8].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[9].Value;//地线对最上导线垂距m，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[9].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[9].Style.BackColor = Color.Red;
                        jud_Bwire_Hiwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[9].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[10].Value;//下导线相数，如果不是数字（为空已包含在内）
                if (MathLibrary.IsNullOrEmpty(cellValue) || !IsNumeric(cellValue.ToString()))
                {
                    DG_TowerData.Rows[i].Cells[10].Style.BackColor = Color.Red;
                    jud_Lowwire = true;
                }
                else
                { DG_TowerData.Rows[i].Cells[10].Style.BackColor = Color.White; }

                cellValue = DG_TowerData.Rows[i].Cells[11].Value;//中导线相数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[11].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[11].Style.BackColor = Color.Red;
                        jud_Midwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[11].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[12].Value;//上导线相数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[12].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[12].Style.BackColor = Color.Red;
                        jud_Hiwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[12].Style.BackColor = Color.White; }
                }

                cellValue = DG_TowerData.Rows[i].Cells[13].Value;//地线根数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_TowerData.Rows[i].Cells[13].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_TowerData.Rows[i].Cells[13].Style.BackColor = Color.Red;
                        jud_Bwire = true;
                    }
                    else
                    { DG_TowerData.Rows[i].Cells[13].Style.BackColor = Color.White; }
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

            if (jud_Lowwire == true)
            {
                DG_TowerData.Columns[10].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[10].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Midwire == true)
            {
                DG_TowerData.Columns[11].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[11].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Hiwire == true)
            {
                DG_TowerData.Columns[12].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[12].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Bwire == true)
            {
                DG_TowerData.Columns[13].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerData.Columns[13].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色


            bool isAllValid = jud_TowerType || jud_PracticalH || jud_Hs || jud_Vs || jud_Mid_Lowwire
                            || jud_Hi_Lowwire || jud_Bwire_Hiwire || jud_Lowwire || jud_Midwire || jud_Hiwire
                            || jud_Bwire;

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
        /// 断线张力百分数计算
        /// </summary>
        /// <param name="TowerType"></param>塔型
        /// <param name="weatherArea"></param>气象区
        /// <param name="terrain"></param>塔基附近的地形
        /// <param name="fls"></param>分裂数
        /// <returns></returns>
        private double DisconnectTen(int TowerType, string weatherArea, string terrain, int fls)
        {
            double tensionper = 0;//断线张力百分数
            string[] variables = weatherArea.Split('_'); // 分割字符串为数组
            double icethick = Convert.ToDouble(variables[1]); //后侧覆冰厚度
            string icearea = variables[7];//后侧冰区是：L或M或H
            string query;

            List<MySqlParameter> parameters = new List<MySqlParameter>();
            try
            {
                parameters.Add(new MySqlParameter("@TowerType", TowerType));// 通用参数：所有分支都用到的参数先添加
                parameters.Add(new MySqlParameter("@IceThickness", icethick));

                if (icearea == "L")//如果是轻冰区
                {
                    if (TowerType == 1)//如果是直线塔就要考虑地形是平丘还是山地
                    {
                        query = @"SELECT Wire_3MoreTensionPerc,Wire_2TensionPerc,Wire_1TensionPerc FROM disconnecttension WHERE TowerType = @TowerType AND IceThickness = @IceThickness AND Terrain = @Terrain";
                        parameters.Add(new MySqlParameter("@Terrain", terrain?.Trim() ?? ""));// 添加地形参数
                    }
                    else //耐张塔不考虑地形
                    { query = @"SELECT Wire_3MoreTensionPerc,Wire_2TensionPerc,Wire_1TensionPerc FROM disconnecttension WHERE TowerType = @TowerType AND IceThickness = @IceThickness"; }
                }
                else //非轻冰区，考虑冰厚是多少对应的数值就是多少
                {
                    query = @"SELECT Wire_3MoreTensionPerc,Wire_2TensionPerc,Wire_1TensionPerc FROM disconnecttension WHERE TowerType = @TowerType AND IceThickness = @IceThickness AND IceArea = @IceArea";
                    // 添加冰区参数
                    parameters.Add(new MySqlParameter("@IceArea", icearea?.Trim() ?? ""));
                }
                DisTens disconnent = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<DisTens>();

                if (disconnent != null)
                {
                    if (fls > 2)
                    { tensionper = disconnent.Wire_3MoreTensionPerc / 100; }
                    else if (fls == 2)
                    { tensionper = disconnent.Wire_2TensionPerc / 100; }
                    else
                    { tensionper = disconnent.Wire_1TensionPerc / 100; }
                }
                return tensionper;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"查询断线张力失败：{ex.Message}");
                throw ex;
            }

        }
        /// <summary>
        /// 导线的不均匀冰张力百分比的计算
        /// </summary>
        /// <param name="TowerType"></param>
        /// <param name="weatherArea"></param>
        /// <param name="linetype"></param>
        /// <returns></returns>
        private double DUnbalancedIceTen(int TowerType, string weatherArea, string linetype)//导线的不均匀冰张力百分比的计算
        {
            double tensionper = 0;//
            string[] variables = weatherArea.Split('_'); // 分割字符串为数组
            double icethick = Convert.ToDouble(variables[1]); //覆冰厚度
            string icearea = variables[7];//冰区：L或M或H
            string query;
            List<MySqlParameter> parameters = new List<MySqlParameter>();
            // 添加通用参数（所有分支都用到的参数）
            parameters.Add(new MySqlParameter("@TowerType", TowerType));
            parameters.Add(new MySqlParameter("@IceThickness", icethick));
            parameters.Add(new MySqlParameter("@IceArea", icearea?.Trim() ?? "")); // 空值处理
            try
            {
                if (TowerType == 2 && icearea == "H") //如果是耐张塔，且是重冰区，则要考虑线路类型LineType
                {
                    query = @"SELECT WireTensionPerc 
                        FROM iceunbalancetension 
                        WHERE TowerType = @TowerType 
                        AND IceThickness = @IceThickness 
                        AND IceArea = @IceArea 
                        AND LineType = @LineType";
                    parameters.Add(new MySqlParameter("@LineType", linetype?.Trim() ?? ""));
                }
                //如果是直线塔，或者轻重冰区的耐张塔，不需要考虑线路类型LineType
                else
                {
                    query = @"SELECT WireTensionPerc FROM iceunbalancetension WHERE TowerType = @TowerType AND IceThickness = @IceThickness AND IceArea = @IceArea";
                }
                // 2. 传入参数数组执行查询（核心防注入，替代null）
                IceTens icetensper = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<IceTens>();

                if (icetensper != null)
                {
                    tensionper = icetensper.WireTensionPerc / 100;//                
                }
                return tensionper;
            }
            catch (Exception ex)
            {
                // 优化：添加日志便于排查问题，而非直接throw
                Console.WriteLine($"查询不均匀冰张力失败：{ex.Message}");
                throw ex;
            }

        }
        /// <summary>
        /// 地线的不均匀冰张力百分比的计算
        /// </summary>
        /// <param name="TowerType">杆塔类型1-直线塔，2-耐张塔</param>
        /// <param name="weatherArea">气象区名称</param>
        /// <param name="linetype">线路类型一、二、三类</param>
        /// <param name="groundType">地线类型：1-直线串，2-耐张串</param>
        /// <returns></returns>
        private double BUnbalancedIceTen(int TowerType, string weatherArea, string linetype, int groundType)//地线的不均匀冰张力百分比的计算
        {
            double tensionper = 0;//
            string[] variables = weatherArea.Split('_'); // 分割字符串为数组  
            double icethick = Convert.ToDouble(variables[1]); //覆冰厚度
            string icearea = variables[7];//冰区：L或M或H
            string query;
            List<MySqlParameter> parameters = new List<MySqlParameter>();
            try
            {
                // 地线特殊逻辑：groundType=2时强制TowerType=2
                int actualTowerType = TowerType;
                if (groundType == 2)
                {
                    actualTowerType = 2;//如果地线是耐张串，将这个塔转化为耐张塔考虑
                }
                // 添加通用参数
                parameters.Add(new MySqlParameter("@TowerType", actualTowerType));
                parameters.Add(new MySqlParameter("@IceThickness", icethick));
                parameters.Add(new MySqlParameter("@IceArea", icearea?.Trim() ?? ""));

                if (actualTowerType == 2 && icearea == "H") //如果是耐张塔，默认地线是耐张串，不考虑耐张塔地线是直线串这种超级特殊情况
                {
                    query = @"SELECT BWireTensionPerc 
                        FROM iceunbalancetension 
                        WHERE TowerType = @TowerType 
                        AND IceThickness = @IceThickness 
                        AND IceArea = @IceArea 
                        AND LineType = @LineType";
                    // 动态添加LineType参数（空值处理）
                    parameters.Add(new MySqlParameter("@LineType", linetype?.Trim() ?? ""));
                }
                else//如果是直线塔，需要考虑直线塔地线是耐张串这种特殊情况
                {
                    query = @"SELECT BWireTensionPerc 
                        FROM iceunbalancetension 
                        WHERE TowerType = @TowerType 
                        AND IceThickness = @IceThickness 
                        AND IceArea = @IceArea";
                }
                // 传入参数数组执行查询（防注入）
                IceTens icetensper = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<IceTens>();
                if (icetensper != null)
                {
                    tensionper = icetensper.BWireTensionPerc / 100;
                }
                return tensionper;
            }
            catch (Exception ex)
            {
                throw ex;
            }
        }

        /// <summary>
        /// 录入excel文件路径、excel中的具体工作表名称、这个工作表有多少列需要导入DATATABLE中，返回这个DATATABLE
        /// </summary>
        /// <param name="filePath"></param>
        /// <param name="sheetName"></param>
        /// <param name="cols"></param>
        /// <returns></returns>
        public DataTable ReadExcelSheetToDataTable(string filePath, string sheetName, int cols)
        {
            DataTable dt = new DataTable();
            // 创建 Excel 应用程序实例
            Excel.Application excelApp = new Excel.Application();
            Excel.Workbook workbook = null;
            Excel.Worksheet worksheet = null;
            Excel.Range range = null;
            // 打开工作簿
            workbook = excelApp.Workbooks.Open(filePath);

            // 获取名为 "SHEET1" 的工作表
            worksheet = workbook.Sheets[sheetName] as Excel.Worksheet;
            // 获取已使用的数据范围
            range = worksheet.UsedRange;
            // 创建列
            for (int col = 1; col <= cols; col++)
            {
                string columnName = (range.Cells[1, col] as Excel.Range)?.Value2?.ToString();
                if (string.IsNullOrEmpty(columnName))
                    columnName = $"Column{col}";
                dt.Columns.Add(columnName);
            }
            // 添加行数据
            for (int row = 2; row <= range.Rows.Count; row++)  // 假设第一行是标题
            {
                DataRow dataRow = dt.NewRow();
                bool hasData = false;

                for (int col = 1; col <= range.Columns.Count; col++)
                {
                    var cellValue = (range.Cells[row, col] as Excel.Range)?.Value2;
                    if (cellValue != null)
                    {
                        dataRow[col - 1] = cellValue.ToString();
                        hasData = true;
                    }
                }
                if (hasData)
                    dt.Rows.Add(dataRow);
            }
            return dt;
        }

        /// <summary>
        /// 气象计算完成后，将结果按照excel表的顺序重新调整顺序，以便后续写入excel表 
        /// </summary>
        /// <param name="weatherdbf">气象条件</param>
        /// <param name="RareIce">是否为稀有覆冰工况</param>
        /// <param name="ThreeDance">是否三级舞动区</param>
        /// <param name="ThreeCrossing">是否三跨</param>
        /// <param name="RareIceV">稀有覆冰工况的气温、风速、覆冰（覆冰包含导线和地线两个数值）</param>
        /// <returns></returns>
        public double[,] WeatherReconstruction(WeatherCondition weatherdbf, string RareIce, string ThreeDance, string ThreeCrossing, double[] RareIceV)//地线的不均匀冰张力百分比的计算
        {
            double[,] weatherLS = new double[10, 4];//定义一个二维数组，盛放各工况的气温、风速、覆冰（覆冰包含导线和地线两个数值）        
            weatherLS[0, 0] = weatherdbf.calweather[3].Temperature;//覆冰工况，气温
            weatherLS[0, 1] = weatherdbf.calweather[3].WindSpeed; //覆冰工况，风速
            weatherLS[0, 2] = weatherdbf.calweather[3].IceValue; //覆冰工况，冰厚-导线

            weatherLS[1, 0] = weatherdbf.calweather[2].Temperature; //最大风工况，气温
            weatherLS[1, 1] = weatherdbf.calweather[2].WindSpeed;  //最大风工况的风速，在“荷载大风”使用，在“最大风”工况需要在此基础上向上折算高度：注意xlWorkSheet01.Cells[114, 4]
            weatherLS[1, 2] = weatherdbf.calweather[2].IceValue;  //最大风工况，冰厚-导线

            weatherLS[2, 0] = weatherdbf.calweather[0].Temperature;  //最低气温工况，气温
            weatherLS[2, 1] = weatherdbf.calweather[0].WindSpeed;  //最低气温工况，风速
            weatherLS[2, 3] = weatherdbf.calweather[0].IceValue;  //最低气温工况，冰厚-导线

            weatherLS[3, 0] = weatherdbf.calweather[5].Temperature;  //安装工况，气温
            weatherLS[3, 1] = weatherdbf.calweather[5].WindSpeed; //安装工况，风速
            weatherLS[3, 2] = weatherdbf.calweather[5].IceValue; //安装工况，冰厚-导线

            weatherLS[4, 0] = weatherdbf.calweather[10].Temperature; //V=5m/s工况，气温
            weatherLS[4, 1] = weatherdbf.calweather[10].WindSpeed; //V=5m/s工况，风速
            weatherLS[4, 2] = weatherdbf.calweather[10].IceValue; //V=5m/s工况，冰厚-导线

            weatherLS[5, 0] = weatherdbf.calweather[12].Temperature;//断线工况，气温
            weatherLS[5, 1] = weatherdbf.calweather[12].WindSpeed;//断线工况，风速
            weatherLS[5, 2] = weatherdbf.calweather[12].IceValue; //断线工况，冰厚-导线

            if (RareIce == "是")//是否为稀有覆冰区
            {
                weatherLS[6, 0] = RareIceV[0]; //稀有覆冰工况，气温
                weatherLS[6, 1] = RareIceV[1]; //稀有覆冰工况，风速
                weatherLS[6, 2] = RareIceV[2]; //稀有覆冰工况，冰厚-导线
                weatherLS[6, 3] = RareIceV[3]; //稀有覆冰工况，冰厚-地线,根据设计人员使用要求，地线覆冰厚度要能够随便选择，而不是在导线覆冰基础上加5mm
            }
            else//不是稀有覆冰区，则按照覆冰工况
            {
                weatherLS[6, 0] = weatherdbf.calweather[3].Temperature; //覆冰工况，气温
                weatherLS[6, 1] = weatherdbf.calweather[3].WindSpeed; //覆冰工况，风速
                weatherLS[6, 2] = weatherdbf.calweather[3].IceValue; //覆冰工况，冰厚-导线
                weatherLS[6, 3] = weatherdbf.calweather[3].IceValue + 5; //覆冰工况，冰厚-地线
            }

            if (ThreeDance == "是")//是否为3级舞动区
            {
                weatherLS[7, 0] = weatherdbf.calweather[15].Temperature; //舞动工况，气温
                weatherLS[7, 1] = weatherdbf.calweather[15].WindSpeed; //舞动工况，风速
                weatherLS[7, 2] = weatherdbf.calweather[15].IceValue; //舞动工况，冰厚-导线
            }
            else//不是3级舞动区，则在舞动工况基础上风速减去5
            {
                weatherLS[7, 0] = weatherdbf.calweather[15].Temperature; //舞动工况，气温
                weatherLS[7, 1] = weatherdbf.calweather[15].WindSpeed - 5; //舞动工况，风速－5
                weatherLS[7, 2] = weatherdbf.calweather[15].IceValue; //舞动工况，冰厚-导线
            }

            weatherLS[8, 0] = weatherdbf.calweather[3].Temperature; //不均匀冰工况，气温
            weatherLS[8, 1] = 10; //不均匀冰工况，风速
            weatherLS[8, 2] = weatherdbf.calweather[3].IceValue; //不均匀冰工况，冰厚-导线
            if (ThreeCrossing == "是")//是否为三跨区
            {
                weatherLS[9, 0] = weatherdbf.calweather[3].Temperature; //不均匀冰-三跨验冰工况，气温
                weatherLS[9, 1] = 10; //不均匀冰-三跨验冰工况，风速
                weatherLS[9, 2] = weatherdbf.calweather[3].IceValue + 10; //不均匀冰-三跨验冰工况，冰厚-导线
            }
            else//不是三跨区，则按照覆冰工况
            {
                weatherLS[9, 0] = weatherdbf.calweather[3].Temperature; //覆冰工况，气温
                weatherLS[9, 1] = weatherdbf.calweather[3].WindSpeed; //覆冰工况，风速
                weatherLS[9, 2] = weatherdbf.calweather[3].IceValue; //覆冰工况，冰厚-导线
            }

            for (int i = 0; i <= 9; i++)//地线的冰厚
            {
                if (weatherLS[i, 2] > 0)
                {
                    if (i != 6)
                        weatherLS[i, 3] = weatherLS[i, 2] + 5; //覆冰工况，冰厚-地线
                }
                else weatherLS[i, 3] = 0;
            }
            return weatherLS;
        }

        public static double[,] TransformWeatherData(double[,] weatherLS)
        {
            // 检查原数组维度是否符合要求
            if (weatherLS.GetLength(0) != 10 || weatherLS.GetLength(1) < 4)
            {
                throw new ArgumentException("输入数组必须是10行4列或更多列的二维数组");
            }

            // 创建目标数组，3行10列
            double[,] result = new double[3, 10];

            // 填充数据：原数组的行变为新数组的列，只取前3列
            for (int row = 0; row < 10; row++)
            {
                for (int col = 0; col < 3; col++)
                {
                    // 转置逻辑：原[row, col] → 新[col, row]
                    result[col, row] = weatherLS[row, col];
                }
            }

            return result;
        }
        private bool IsCellEmpty(DataGridViewCell cell)
        {
            // 覆盖所有空值情况：单元格为null、值为null、DBNull、空字符串
            return cell == null
                   || cell.Value == null
                   || cell.Value == DBNull.Value
                   || string.IsNullOrWhiteSpace(cell.Value.ToString());
        }
        /// <summary>
        /// 生成定位检查表
        /// </summary>
        private void ExportPositionChecklist()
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
                int lastrowMXB = DG_ProjData.Rows.Count;//确定MXB的行数 
                bool jud_WeatherName = false;
                bool jud_WireHjz = false;
                bool jud_BWireHjz = false;
                bool jud_Wirestring = false;
                bool jud_BWirestring = false;
                if (lastrowMXB == 0)
                {
                    MessageBox.Show("请先导入“杆塔明细表”或“MXB”。");
                    return;
                }
                // 禁用视觉样式以确保自定义颜色生效
                DG_ProjData.EnableHeadersVisualStyles = false;
                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();
                progressForm.Text = $"正在检查数据内容，请稍等……";

                //这里只判断气象区列，因为气象区列直接影响后续的气象条件的计算，其他列如果出现错误，不对生成表格构成实质影响
                object[] ARR1 = DataGridViewHelper.GetDistinctColumn(8, DG_ProjData);//获取第8列所有不重复的值，
                object[] ARR2 = DataGridViewHelper.FilterNonDatabaseElements(ARR1, Global.SQLConnectionString, "weather", "WeatherName");//过滤出数据库中不存在的值

                for (int i = 0; i < DG_ProjData.Rows.Count - 1; i++)//这里减一是因为最后一行允许没有气象区名称，所以不用检查
                {
                    if (DG_ProjData.Rows.Count <= 1) continue;
                    int progress = Math.Min(100, Math.Max(0, 100 * i / (DG_ProjData.Rows.Count - 1)));
                    progressForm.Text = $"正在检查数据内容，请稍等……已完成{progress}%";
                    progressForm.UpdateProgress(progress);//进度条启动更新

                    for (int j = 0; j < ARR2.Length; j++)//必须从0开始循环，因为是表头行，可保证循环必然运行至少一次，这样重新校验的时候能保证运行一次使红色的单元格变回白色
                    {
                        if (DG_ProjData.Rows[i].Cells[8].Value.ToString() != ARR2[j].ToString())
                        { DG_ProjData.Rows[i].Cells[8].Style.BackColor = Color.White; }
                        else
                        {
                            DG_ProjData.Rows[i].Cells[8].Style.BackColor = Color.Red;
                            jud_WeatherName = true;
                            break;
                        }
                    }
                    object cellValue = DG_ProjData.Rows[i].Cells[17].Value;//导线平均计算高度，如果不是数字（为空已包含在内）
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[17].Style.BackColor = Color.Red;
                        jud_WireHjz = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[17].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[18].Value;//导线平均计算高度，如果不是数字（为空已包含在内）
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[18].Style.BackColor = Color.Red;
                        jud_WireHjz = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[18].Style.BackColor = Color.White; }

                    if (DG_ProjData.Rows[i].Cells[1].Value?.ToString() == "2" && IsCellEmpty(DG_ProjData.Rows[i].Cells[29]))
                    {
                        DG_ProjData.Rows[i].Cells[29].Style.BackColor = Color.Red;
                        jud_Wirestring = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[29].Style.BackColor = Color.White; }

                    if (DG_ProjData.Rows[i].Cells[1].Value?.ToString() == "2" && IsCellEmpty(DG_ProjData.Rows[i].Cells[43]))
                    {
                        DG_ProjData.Rows[i].Cells[43].Style.BackColor = Color.Red;
                        jud_BWirestring = true;
                    }
                }
                if (jud_WeatherName)
                {
                    DG_ProjData.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                    progressForm.Close();
                    MessageBox.Show("气象区名称在数据库中不存在，请检查！");
                    return;
                }
                else
                { DG_ProjData.Columns[8].HeaderCell.Style.BackColor = Color.LightGreen; }
                if (jud_WireHjz)
                {
                    DG_ProjData.Columns[17].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                    progressForm.Close();
                    MessageBox.Show("导线计算平均对地高度列红色单元格有错误(只能是数字)，请修改");
                    return;
                }
                else
                { DG_ProjData.Columns[17].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

                if (jud_BWireHjz)
                {
                    DG_ProjData.Columns[18].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                    progressForm.Close();
                    MessageBox.Show("地线计算平均对地高度列红色单元格有错误(只能是数字)，请修改");
                    return;
                }
                else
                { DG_ProjData.Columns[18].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色


                if (jud_Wirestring)
                {
                    DG_ProjData.Columns[29].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                    progressForm.Close();
                    MessageBox.Show("耐张塔前侧地线串列红色单元格有错误(不能为空)，请修改");
                    return;
                }
                else
                { DG_ProjData.Columns[29].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

                if (jud_BWirestring)
                {
                    DG_ProjData.Columns[43].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                    progressForm.Close();
                    MessageBox.Show("耐张塔前侧地线串列红色单元格有错误(不能为空)，请修改");
                    return;
                }
                else
                { DG_ProjData.Columns[43].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色


                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);//创建工作簿
                xlWorkSheet = null;//创建工作表 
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
                progressForm.Text = $"正在添加“定位检查表”，请稍等……";
                //1添加“定位检查表”表
                Excel.Worksheet xlWorkSheet01 = (Excel.Worksheet)xlWorkSheets[1];
                xlWorkSheet01.Name = "定位检查表";
                ExcelHelper.SetRangeValue(xlWorkSheet01, 1, 1, DG_ProjData.Rows.Count + 1, DG_ProjData.Columns.Count, DataGridViewHelper.PutOutArr(DG_ProjData, DG_ProjData.Columns.Count));
                ExcelHelper.DeleteColumnRange(xlWorkSheet01, 45, 61);  // 44-60列
                ExcelHelper.DeleteColumnRange(xlWorkSheet01, 45, 61);  // 44-60列
                ExcelHelper.DeleteColumnRange(xlWorkSheet01, 41, 43);  // 40-42列
                ExcelHelper.DeleteColumnRange(xlWorkSheet01, 31, 34);  // 30-33列
                ExcelHelper.DeleteColumnRange(xlWorkSheet01, 26, 29);  // 25-28列
                ExcelHelper.DeleteColumnRange(xlWorkSheet01, 10, 19);  // 10-18列
                ExcelHelper.DeleteColumnRange(xlWorkSheet01, 6, 8);    // 6-8列
                ExcelHelper.DeleteColumnRange(xlWorkSheet01, 4, 4);
                string[,] Arrmxb04 = new string[1, 19] { { "杆塔编号", "塔型", "杆号型式", "档距(m)", "气象区", "导线型号", "导线挂点高差(m)", "导线分裂数", "导线安全系数", "导线平均运行张力", "导线绝缘子串1", "导线绝缘子串2", "地线型号", "地线挂点高差(m)", "地线分裂数", "地线安全系数", "地线平均运行张力", "地线绝缘子串1", "地线绝缘子串2" } };
                ExcelHelper.SetRangeValue(xlWorkSheet01, 1, 1, 1, 19, Arrmxb04);

                //2添加“参数设置”表
                ExcelHelper.AddWorksheet(xlWorkSheets, 2, "参数设置");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["参数设置"];
                OverHLDesign.ExcelUnchangingParaSet(xlApp, xlWorkSheet);//表格的格式处理和不变化内容填写
                OverHLDesign.ExcelBasicParaSet(xlWorkSheet);//工程基本参数内容填写

                // 3添加“SL_CHUAN”
                ExcelHelper.AddWorksheet(xlWorkSheets, 3, "SL_CHUAN");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["SL_CHUAN"];

                object[,] DstrARR1 = GetDistinctFiveColumns(DG_ProjData, 24, 25, 26, 27, 28);//获取后导金具串第23, 24，25, 26, 27列所有不重复的值
                object[,] DstrARR2 = GetDistinctFiveColumns(DG_ProjData, 29, 30, 31, 32, 33);//获取前导金具串第28,29,30,31,32列所有不重复的值
                object[,] DstrARRMerge = MergeArrays(DstrARR1, DstrARR2, 5);//前后导金具串合并成一个数组
                object[,] BstrARR1 = GetDistinctFourColumns(DG_ProjData, 39, 40, 41, 42);//获取后地金具串第23, 25, 26, 27列所有不重复的值
                object[,] BstrARR2 = GetDistinctFourColumns(DG_ProjData, 43, 44, 45, 46);//获取前地金具串第23, 25, 26, 27列所有不重复的值
                object[,] BstrARRMerge = MergeArrays(BstrARR2, BstrARR1, 4);//前后地金具串合并成一个数组

                int rows = BstrARRMerge.GetLength(0);//行数
                int cols = 5; // 新数组列数
                object[,] BstrARRMergeN = new object[rows, cols];
                for (int i = 0; i < rows; i++)
                {
                    BstrARRMergeN[i, 0] = BstrARRMerge[i, 0]; // 第1列保持不变
                    //BstrARRMergeN[i, 1] = 0;// 新增第2列设为0
                    BstrARRMergeN[i, 2] = BstrARRMerge[i, 1]; // 原第2列→新第3列
                    BstrARRMergeN[i, 3] = BstrARRMerge[i, 2]; // 原第3列→新第4列
                    BstrARRMergeN[i, 4] = BstrARRMerge[i, 3]; // 原第4列→新第5列
                }
                object[,] strARRMerge = MergeArrays(DstrARRMerge, BstrARRMergeN, 5);//前后导+前后地 金具串合并成一个数组
                object[,] strARR = GetDistinctColumns(strARRMerge);//前后导+前后地 金具串 去重         
                object[,] NewstrARR = DstrARRtoNewDstrARR(strARR);//DstrARR转换为SL_CHUAN用的新的二维数组
                int SL_CHUANrow = strARR.GetLength(0);
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, SL_CHUANrow, 15, NewstrARR);//放入Excel表中
                ExcelHelper.SetRangeBackColor(xlWorkSheet, $"G2:G{SL_CHUANrow + 1}", Color.LightGreen);//绝缘子底色改为浅绿色

                for (int i = SL_CHUANrow; i >= 1; i--)//删除行
                {
                    object cellValue = ExcelHelper.GetCellValue(xlWorkSheet, i + 1, 1);
                    if (cellValue == null || string.IsNullOrEmpty(cellValue.ToString()))
                    { ExcelHelper.DeleteRows(xlWorkSheet, $"{i + 1}:{i + 1}"); }
                }

                ExcelHelper.SetRangeValidation(xlWorkSheet, $"I2:I{DG_ProjData.Rows.Count + 1}", new List<string> { "2.5", "2.7", "3", "3.3" });// 根据架空输电线路电气设计规程(DL/T 5582—2020),P33，8绝缘子和金具，表8.0.1                                                                                                                                               
                ExcelHelper.SetRangeValidation(xlWorkSheet, $"J2:J{DG_ProjData.Rows.Count + 1}", new List<string> { "4", "5" });//  根据架空输电线路电气设计规程(DL/T 5582—2020),P33，8绝缘子和金具，表8.0.1                                                                                                                             
                ExcelHelper.SetRangeValidation(xlWorkSheet, $"K2:K{DG_ProjData.Rows.Count + 1}", new List<string> { "1.5", "1.8", "2" });//  根据架空输电线路电气设计规程(DL/T 5582—2020),P33，8绝缘子和金具，表8.0.1                                                                                                                     
                ExcelHelper.SetRangeValidation(xlWorkSheet, $"L2:L{DG_ProjData.Rows.Count + 1}", new List<string> { "1.5", "2" });//  根据架空输电线路电气设计规程(DL/T 5582—2020),P33，8绝缘子和金具，表8.0.1

                string[,] Arrmxb02 = new string[1, 15] { { "绝缘子串名称", "串长(m)", "串重（kg）", "联数", "片数", "单片受风面积（m2）", "单片覆冰（kg）", "绝缘子串强度（kN）", "运行安全系数", "年平均安全系数", "断线安全系数", "断联安全系数", "V串夹角", "绝缘子材质", "绝缘子型号" } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, 15, Arrmxb02);
                progressForm.Text = $"正在添加“SL_XIAN”表，请稍等……";

                //4添加“SL_XIAN”表
                ExcelHelper.AddWorksheet(xlWorkSheets, 4, "SL_XIAN");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["SL_XIAN"];
                object[] ARRwire = DataGridViewHelper.GetDistinctColumn(19, DG_ProjData);//获取第19列所有不重复的值，导线型号
                
                double wirename_coolvalue = 25;//给导线降温值先输入一个值
                Dictionary<string, Conductor> wireCache = new Dictionary<string, Conductor>();// 1. 创建导地线缓存字典
                // 2. 分别获取 导线、地线 数据
                List<(string name, object[] data)> wireList = DataGridViewHelper.GetConductorParamList(DG_ProjData, 19, wireCache, "导线");
                List<(string name, object[] data)> bWireList = DataGridViewHelper.GetConductorParamList(DG_ProjData, 34, wireCache, "地线");
                
                if (wireList.Any())
                {
                    // 获取 wireList 最后一条导线的名字
                    string lastWireName = wireList.Last().name;

                    // 从缓存里取出完整的导线实体
                    Conductor lastWire = wireCache[lastWireName];

                    // 赋值降温值（和你原来逻辑完全一样！）
                    wirename_coolvalue = lastWire.coolvalue;
                }
                // 3. 写入 Excel（你原来的逻辑，完全自由）
                int rowIndex = 2;
                foreach (var item in wireList)// 写入导线
                {
                    ExcelHelper.SetCellValue(xlWorkSheet, rowIndex, 1, item.name);
                    ExcelHelper.SetRangeValue(xlWorkSheet, rowIndex, 2, 1, 10, item.data);                    
                    rowIndex++;
                }
                foreach (var item in bWireList)// 写入地线
                {
                    ExcelHelper.SetCellValue(xlWorkSheet, rowIndex, 1, item.name);
                    ExcelHelper.SetRangeValue(xlWorkSheet, rowIndex, 2, 1, 10, item.data);
                    rowIndex++;
                }

                string[,] Arrmxb03 = new string[1, 11] { { "导线型号", "截面积(mm2)", "直径(mm)", "拉断力(N)", "单位重量(kg/m)", "弹性模量(ＭＰa)", "温度膨胀系数(１/℃)", "降温值(℃)", "新线系数", "防舞增重系数", "电线类别" } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, 11, Arrmxb03);
                progressForm.Text = $"正在添加“weather”表，请稍等……";

                // 5添加“weather”表
                ExcelHelper.AddWorksheet(xlWorkSheets, 5, "weather");
                xlWorkSheet = (Excel.Worksheet)xlWorkSheets["weather"];
                string[,] Arrmxb01 = new string[1, 3] { { "气象区", "计算高度", "气象条件" } };
                ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, 3, Arrmxb01);

                double Hjz = 20;//给导线计算平均对地高度先输入一个值
                int weatherloopCount = ARR1.Length;//最后一行有可能是空，因为最后一个塔的前面就没有内容了，所以如果是空就不能填写东西了
                if (MathLibrary.IsNullOrEmpty(ARR1[ARR1.Length - 1]))
                {
                    weatherloopCount = ARR1.Length - 1; // 是空就少循环一次
                }

                for (int i = 0; i < weatherloopCount; i++)
                {
                    ExcelHelper.SetCellValue(xlWorkSheet, i + 2, 1, ARR1[i].ToString());// 写入第2列(i+1行)，因为Excel行号从1开始
                    for (int j = 0; j < DG_ProjData.Rows.Count - 1; j++)
                    {
                        if (ARR1[i].ToString() == DG_ProjData.Rows[j].Cells[8].Value.ToString())
                        {
                            ExcelHelper.SetCellValue(xlWorkSheet, i + 2, 2, DG_ProjData.Rows[j].Cells[17].Value);
                            Hjz = Convert.ToDouble(DG_ProjData.Rows[j].Cells[17].Value);
                            break;
                        }
                    }
                    ExcelHelper.SetCellValue(xlWorkSheet, i + 2, 3, $"weather{i + 1}data");
                }
                ExcelHelper.ReleaseObject(xlWorkSheet);

            // 5添加“weatherdata”表
                for (int i = 0; i < weatherloopCount; i++)
                {
                    string EXCWeatherName = $"weather{i + 1}data";
                    ExcelHelper.AddWorksheet(xlWorkSheets, i + 6, EXCWeatherName);
                    xlWorkSheet = (Excel.Worksheet)xlWorkSheets[EXCWeatherName];
                    object[,] Weathercal = WeatherCondition.Weathercal(ARR1[i].ToString(), wirename_coolvalue, Grh.Text, Hjz);//调用WeatherCondition，这个方法写在模块的weatherCondition里
                    ExcelHelper.SetRangeValue(xlWorkSheet, 1, 2, 18, 4, Weathercal);
                    ExcelHelper.SetCellBackColor(xlWorkSheet, 10, 3, Color.Red);//这个单元格有可能有错误
                    int[,] NumArr = new int[18, 1] { { 1 }, { 2 }, { 3 }, { 4 }, { 5 }, { 6 }, { 7 }, { 8 }, { 9 }, { 10 }, { 11 }, { 12 }, { 13 }, { 14 }, { 15 }, { 16 }, { 17 }, { 18 } };
                    xlWorkSheet.Cells[1, 1].Resize(18, 1).Value = NumArr;
                    ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 18, 1, NumArr);
                }

                progressForm.Close();
                MessageBox.Show("已生成“定位检查表”。\r\n1、请补充SL_CHUAN绿色部分\r\n2、请检查气象区表的“安装降温值”，是否正确");
                xlApp.Visible = true;
                xlApp.DisplayAlerts = true; // 恢复Excel默认配置
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导出出错：{ex.Message}");
            }
            finally
            {
                try
                {
                    // 1. 释放工作表对象（仅释放引用，不主动关闭Excel）
                    ExcelHelper.ReleaseObject(xlWorkSheet);

                    // 2. 注意：此处不主动关闭工作簿/退出Excel！
                    // 因为你要手动操作并关闭Excel，程序只释放引用，不干预手动操作

                    // 3. 仅释放xlWorkBook的引用（不关闭），保留xlApp让你手动操作
                    if (xlWorkBook != null)
                    {
                        ExcelHelper.ReleaseObject(xlWorkBook);
                        xlWorkBook = null;
                    }

                    // 4. 关键：不调用xlApp.Quit()！让Excel由你手动控制关闭
                    // 仅释放xlApp的引用（但保留进程，直到你手动关闭）
                    if (xlApp != null)
                    {
                        ExcelHelper.ReleaseObject(xlApp);
                        // 不置空xlApp，否则会切断与Excel进程的关联，导致手动关闭后进程残留
                    }
                }
                catch (Exception ex)
                {
                    System.Diagnostics.Debug.WriteLine($"释放COM引用出错：{ex.Message}");
                }
                finally
                {
                    // 5. 强制垃圾回收（清理程序侧的COM引用，不影响手动操作）
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                    GC.WaitForPendingFinalizers();

                    // 6. 仅置空非核心变量
                    xlWorkSheet = null;
                }
            }
        }
        private bool CheckProjData()
        {
            bool jud_TowerNum = false;//杆塔编号
            bool jud_TowerType = false;//塔型
            bool jud_TowerModel = false;//杆塔型式
            bool jud_PracticalH = false;//呼高m
            bool jud_Span = false;//档距
            bool jud_Hs = false;//水平档距m
            bool jud_Vs = false;//垂直档距m
            bool jud_RulingSpan = false;//代表档距m
            bool jud_WeatherName = false;//气象区
            bool jud_Terrain = false;//地形
            bool jud_ThreeDance = false;//是否为3级舞动区
            bool jud_ThreeCrossOver = false;//是否为三跨区
            bool jud_RareIceArea = false;//是否为稀有覆冰区
            bool jud_RareIceArea_Temp = false;//稀有覆冰气温
            bool jud_RareIceArea_Wind = false;//稀有覆冰风速m/s
            bool jud_RareIceArea_WireIceThickness = false;//稀有覆冰导线冰厚mm
            bool jud_RareIceArea_BWireIceThickness = false;//稀有覆冰地线冰厚mm
            bool jud_WireHjz = false;//导线计算平均对地高度
            bool jud_BWireHjz = false;//地线计算平均对地高度m
            bool jud_WireName = false;//导线型号
            bool jud_WireHeightDifference = false;//导线挂线点高差
            bool jud_WireBundle = false;//导线分列数
            bool jud_Wirefsafety = false;//导线安全系数
            bool jud_WireEverydayTension = false;//导线平均运行张力系数
            bool jud_WireStr01_Type = false;//导线绝缘子串1
            bool jud_WireStr01_Vangle = false;//串1V串夹角°
            bool jud_WireStr01_insMaterial = false;//串1绝缘子材质
            bool jud_WireStr01_insType = false;//串1绝缘子型号
            bool jud_WireStr01_insNum = false;//串1每肢绝缘子片数
            bool jud_WireStr02_Type = false;//导线绝缘子串2
            bool jud_WireStr02_VAngle = false;//串2V串夹角°
            bool jud_WireStr02_insMaterial = false;//串2绝缘子类型
            bool jud_WireStr02_insType = false;//串2绝缘子型号
            bool jud_WireStr02_insNum = false;//串2每肢绝缘子片数
            bool jud_BWireName = false;//地线型号
            bool jud_BWireHeightDifference = false;//地线挂点高差m
            bool jud_BWireBundle = false;//地线分裂数
            bool jud_BWirefsafety = false;//地线安全系数
            bool jud_BWireEverydayTension = false;//地线平均运行张力系数
            bool jud_BWireStr01_Type = false;//地线绝缘子串1
            bool jud_BWireStr01_insMaterial = false;//地线串1绝缘子类型
            bool jud_BWireStr01_insType = false;//地线串1绝缘子型号
            bool jud_BWireStr01_insNum = false;//地线串1每肢绝缘子片数
            bool jud_BWireStr02_Type = false;//地线绝缘子串2
            bool jud_BWireStr02_insMaterial = false;//地线串2绝缘子类型
            bool jud_BWireStr02_insType = false;//地线串2绝缘子型号
            bool jud_BWireStr02_insNum = false;//地线串2每肢绝缘子片数
            bool jud_TxStr_Type = false;//跳线串型号
            bool jud_TxStr_VAngle = false;//V型跳线串夹角
            bool jud_TxStr_insMaterial = false;//跳线串绝缘子类型
            bool jud_TxStr_insType = false;//跳线绝缘子型号
            bool jud_TxStr_insNum = false;//跳线串绝缘子每肢片数
            bool jud_XcHeavyHamNum = false;//导线悬垂串重锤片数量
            bool jud_WireSpacerNum = false;//导线间隔棒数量
            bool jud_WireHammer01_Num = false;//后侧导线防振锤数量
            bool jud_WireHammer02_Num = false;//前侧导线防振锤数量
            bool jud_BWireHammer01_Num = false;//后侧地线防振锤数量
            bool jud_BWireHammer02_Num = false;//前侧地线防振锤数量
            bool jud_LineAngle = false;//转角度数
            bool jud_Vs_Rear = false;//后侧垂直档距
            bool jud_Vs_Front = false;//前侧垂直档距
            bool jud_Galloping_weight = false;//防舞增重系数 %

            // 禁用视觉样式以确保自定义颜色生效
            DG_ProjData.EnableHeadersVisualStyles = false;
            tabControl1.SelectedTab = tabPage1;//切换到第1个选项卡
            ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
            progressForm.Show();
            progressForm.Text = "正在检查，请稍等……";
            //气象区名称等的校验，以下检查的逻辑是：如果不为空，就开始检查数据，如果在数据库找不到就标红。也就是说如果为空，默认是没有问题的。 
            jud_WeatherName = DataGridViewHelper.CheckColumnDataExists(cols: 8, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "weather", columnName: "WeatherName");
            jud_WireName = DataGridViewHelper.CheckColumnDataExists(cols: 19, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "wire", columnName: "name");
            jud_WireStr01_Type = DataGridViewHelper.CheckColumnDataExists(cols: 24, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_WireStr01_insType = DataGridViewHelper.CheckColumnPairExists(col1: 26, col2: 27, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");
            jud_WireStr02_Type = DataGridViewHelper.CheckColumnDataExists(cols: 29, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_WireStr02_insType = DataGridViewHelper.CheckColumnPairExists(col1: 31, col2: 32, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");
            jud_BWireName = DataGridViewHelper.CheckColumnDataExists(cols: 34, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "wire", columnName: "name");
            jud_BWireStr01_Type = DataGridViewHelper.CheckColumnDataExists(cols: 39, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_BWireStr01_insType = DataGridViewHelper.CheckColumnPairExists(col1: 40, col2: 41, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");
            jud_BWireStr02_Type = DataGridViewHelper.CheckColumnDataExists(cols: 43, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_BWireStr02_insType = DataGridViewHelper.CheckColumnPairExists(col1: 44, col2: 45, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");
            jud_TxStr_Type = DataGridViewHelper.CheckColumnDataExists(cols: 47, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator_string", columnName: "Model");
            jud_TxStr_insType = DataGridViewHelper.CheckColumnPairExists(col1: 49, col2: 50, dataGridView: DG_ProjData, connectionString: Global.SQLConnectionString, tableName: "insulator", columnName1: "Material", columnName2: "Model");

            for (int i = 0; i < DG_ProjData.Rows.Count; i++)//如下几列，从第一行到最后一行都不能为空
            {
                object cellValue = DG_ProjData.Rows[i].Cells[0].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 杆塔编号，如果为空报警
                {
                    DG_ProjData.Rows[i].Cells[0].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerNum = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[0].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的

                cellValue = DG_ProjData.Rows[i].Cells[1].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue) || (cellValue.ToString() != "1" && cellValue.ToString() != "2"))// 杆塔类型，如果为空或（不等于1也不等于2）
                {
                    DG_ProjData.Rows[i].Cells[1].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerType = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[1].Style.BackColor = Color.White; }

                cellValue = DG_ProjData.Rows[i].Cells[2].Value;// 杆塔型号，如果为空报警
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    DG_ProjData.Rows[i].Cells[2].Style.BackColor = Color.Red;
                    jud_TowerModel = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[2].Style.BackColor = Color.White; }

                cellValue = DG_ProjData.Rows[i].Cells[3].Value;//呼高，如果不是数字或如果为空报警
                if (!IsNumeric(cellValue.ToString()))
                {
                    DG_ProjData.Rows[i].Cells[3].Style.BackColor = Color.Red;
                    jud_PracticalH = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[3].Style.BackColor = Color.White; }

                if (i != (DG_ProjData.Rows.Count - 1))//如下几列，从第1行到倒数第2行都不能为空，倒数第1行可以为空
                {
                    cellValue = DG_ProjData.Rows[i].Cells[4].Value;//档距，如果不是数字或如果为空，报警
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[4].Style.BackColor = Color.Red;
                        jud_Span = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[4].Style.BackColor = Color.White; }



                    cellValue = DG_ProjData.Rows[i].Cells[5].Value;//水平档距，如果不是数字或如果为空，报警
                    if (!IsNumeric(cellValue.ToString()))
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
                    if (!IsNumeric(cellValue.ToString()))//垂直档距，如果不是数字或如果为空，报警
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
                    if (!IsNumeric(cellValue.ToString()))//不是最后一行且不为数字不为空
                    {
                        DG_ProjData.Rows[i].Cells[7].Style.BackColor = Color.Red;
                        jud_RulingSpan = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[7].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[8].Value;//气象条件，如果为空，报警
                    if (MathLibrary.IsNullOrEmpty(cellValue))
                    {
                        DG_ProjData.Rows[i].Cells[8].Style.BackColor = Color.Red;
                        jud_WeatherName = true;
                    }
                    //else//这里不能加else，因为这里只判断为空是需要标红的，不为空的话，则数据对不对交给前面的语句进行判断。
                    //{ DG_ProjData.Rows[i].Cells[8].Style.BackColor = Color.White; }


                    cellValue = DG_ProjData.Rows[i].Cells[9].Value;//地形，如果为空或（不是平丘也不是山地），报警
                    if (MathLibrary.IsNullOrEmpty(cellValue) || (cellValue.ToString() != "山地" && cellValue.ToString() != "平丘"))// 检查单元格的值是否为数字
                    {
                        DG_ProjData.Rows[i].Cells[9].Style.BackColor = Color.Red;
                        jud_Terrain = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[9].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[10].Value;//三级舞动区，如果为空或（不是“是”也不是“否”），报警
                    if (MathLibrary.IsNullOrEmpty(cellValue) || (cellValue.ToString() != "是" && cellValue.ToString() != "否"))
                    {
                        DG_ProjData.Rows[i].Cells[10].Style.BackColor = Color.Red;

                        jud_ThreeDance = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[10].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[11].Value;//三跨区段，如果为空或（不是“是”也不是“否”），报警
                    if (MathLibrary.IsNullOrEmpty(cellValue) || (cellValue.ToString() != "是" && cellValue.ToString() != "否"))
                    {
                        DG_ProjData.Rows[i].Cells[11].Style.BackColor = Color.Red;

                        jud_ThreeCrossOver = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[11].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[12].Value;//稀有覆冰区段，如果为空或（不是“是”也不是“否”），报警
                    if (MathLibrary.IsNullOrEmpty(cellValue) || (cellValue.ToString() != "是" && cellValue.ToString() != "否"))
                    {
                        DG_ProjData.Rows[i].Cells[12].Style.BackColor = Color.Red;
                        jud_RareIceArea = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[12].Style.BackColor = Color.White; }

                    object cellValue01 = DG_ProjData.Rows[i].Cells[13].Value;
                    object cellValue02 = DG_ProjData.Rows[i].Cells[14].Value;
                    object cellValue03 = DG_ProjData.Rows[i].Cells[15].Value;
                    object cellValue0X = DG_ProjData.Rows[i].Cells[16].Value;
                    if (cellValue.ToString() == "是")// 如果是稀有覆冰区段，则需要检查其后3个单元格的值是否为数字
                    {
                        if (!IsNumeric(cellValue01.ToString()))// 温度，如果不是数字
                        {
                            DG_ProjData.Rows[i].Cells[13].Style.BackColor = Color.Red;
                            jud_RareIceArea_Temp = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[13].Style.BackColor = Color.White; }

                        if (!IsNumeric(cellValue02.ToString()))// 风速，如果不是数字
                        {
                            DG_ProjData.Rows[i].Cells[14].Style.BackColor = Color.Red;
                            jud_RareIceArea_Wind = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[14].Style.BackColor = Color.White; }

                        if (!IsNumeric(cellValue03.ToString()))// 冰厚，如果不是数字
                        {
                            DG_ProjData.Rows[i].Cells[15].Style.BackColor = Color.Red;
                            jud_RareIceArea_WireIceThickness = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[15].Style.BackColor = Color.White; }

                        if (!IsNumeric(cellValue0X.ToString()))// 冰厚，如果不是数字
                        {
                            DG_ProjData.Rows[i].Cells[16].Style.BackColor = Color.Red;
                            jud_RareIceArea_BWireIceThickness = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[16].Style.BackColor = Color.White; }

                    }
                    cellValue = DG_ProjData.Rows[i].Cells[17].Value;//导线平均计算高度，如果不是数字或如果为空，报警
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[17].Style.BackColor = Color.Red;
                        jud_WireHjz = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[17].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[18].Value;//地线平均计算高度，如果不是数字或如果为空，报警
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[18].Style.BackColor = Color.Red;
                        jud_BWireHjz = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[18].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[19].Value;
                    if (MathLibrary.IsNullOrEmpty(cellValue))//导线型号，如果为空
                    {
                        DG_ProjData.Rows[i].Cells[19].Style.BackColor = Color.Red;// 设置背景色为红色
                        jud_TowerNum = true;
                    }
                    //else//这里不能加else，因为这里只判断为空是需要标红的，不为空的话，则数据对不对交给前面的语句进行判断。
                    //{ DG_ProjData.Rows[i].Cells[19].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的


                    cellValue = DG_ProjData.Rows[i].Cells[20].Value;//导线挂点高差，如果不是数字或如果为空，报警
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[20].Style.BackColor = Color.Red;
                        jud_WireHeightDifference = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[20].Style.BackColor = Color.White; }

                    cellValue = DG_ProjData.Rows[i].Cells[21].Value;//导线分裂数，如果不是数字，或是数字但数字为负数，或如果为空，报警
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[21].Style.BackColor = Color.Red;
                        jud_WireBundle = true;
                    }
                    else
                    {
                        if (Convert.ToInt32(cellValue) <= 0)
                        {
                            DG_ProjData.Rows[i].Cells[21].Style.BackColor = Color.Red;
                            jud_WireBundle = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[21].Style.BackColor = Color.White; }
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[22].Value;//导线安全系数，如果不是数字，或是数字但数字为负数，或如果为空，报警
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[22].Style.BackColor = Color.Red;
                        jud_Wirefsafety = true;
                    }
                    else
                    {
                        if (Convert.ToInt32(cellValue) <= 0)
                        {
                            DG_ProjData.Rows[i].Cells[22].Style.BackColor = Color.Red;
                            jud_WireBundle = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[22].Style.BackColor = Color.White; }
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[23].Value;//导线平均运行张力系数，如果不是数字或是数字大于1或小于0，或如果为空，报警
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[23].Style.BackColor = Color.Red;
                        jud_WireEverydayTension = true;
                    }
                    else
                    {
                        if (Convert.ToDouble(cellValue) >= 1 || Convert.ToDouble(cellValue) <= 0)
                        {
                            DG_ProjData.Rows[i].Cells[23].Style.BackColor = Color.Red;
                            jud_WireEverydayTension = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[23].Style.BackColor = Color.White; }
                    }
                    //耐张塔前侧导线耐张串不能是空
                    if (DG_ProjData.Rows[i].Cells[1].Value?.ToString() == "2" && IsCellEmpty(DG_ProjData.Rows[i].Cells[29]))
                    {
                        DG_ProjData.Rows[i].Cells[29].Style.BackColor = Color.Red;
                        jud_WireStr02_Type = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[29].Style.BackColor = Color.White; }

                    //耐张塔前侧地线耐张串不能是空
                    if (DG_ProjData.Rows[i].Cells[1].Value?.ToString() == "2" && IsCellEmpty(DG_ProjData.Rows[i].Cells[43]))
                    {
                        DG_ProjData.Rows[i].Cells[43].Style.BackColor = Color.Red;
                        jud_BWireStr02_Type = true;
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[35].Value;//地线挂点高差，如果不是空，且不是数字
                    if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                    {
                        DG_ProjData.Rows[i].Cells[35].Style.BackColor = Color.White;
                    }
                    else
                    {
                        if (!IsNumeric(cellValue.ToString()))
                        {
                            DG_ProjData.Rows[i].Cells[35].Style.BackColor = Color.Red;
                            jud_BWireHeightDifference = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[35].Style.BackColor = Color.White; }
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[36].Value;//地线分裂数，如果不是数字（为空已包含在内）或是数字但数字不是1
                    if (!IsNumeric(cellValue.ToString()))//如果不是数字
                    {
                        DG_ProjData.Rows[i].Cells[36].Style.BackColor = Color.Red;
                        jud_Wirefsafety = true;
                    }
                    else
                    {
                        if (Convert.ToInt32(cellValue) != 1)
                        {
                            DG_ProjData.Rows[i].Cells[36].Style.BackColor = Color.Red;
                            jud_BWireBundle = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[36].Style.BackColor = Color.White; }
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[37].Value;//地线安全系数，如果不是数字（为空已包含在内）或是数字但数字为负数
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[37].Style.BackColor = Color.Red;
                        jud_Wirefsafety = true;
                    }
                    else
                    {
                        if (Convert.ToInt32(cellValue) <= 0)
                        {
                            DG_ProjData.Rows[i].Cells[37].Style.BackColor = Color.Red;
                            jud_BWireBundle = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[37].Style.BackColor = Color.White; }
                    }

                    cellValue = DG_ProjData.Rows[i].Cells[38].Value;//地线平均运行张力系数，如果不是数字（为空已包含在内）或是数字大于1或小于0
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[38].Style.BackColor = Color.Red;
                        jud_WireEverydayTension = true;
                    }
                    else
                    {
                        if (Convert.ToDouble(cellValue) >= 1 || Convert.ToDouble(cellValue) <= 0)
                        {
                            DG_ProjData.Rows[i].Cells[38].Style.BackColor = Color.Red;
                            jud_BWireEverydayTension = true;
                        }
                        else
                        { DG_ProjData.Rows[i].Cells[38].Style.BackColor = Color.White; }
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
                    DG_ProjData.Rows[i].Cells[21].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[22].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[23].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[29].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[35].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[36].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[37].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[38].Style.BackColor = Color.White;
                    DG_ProjData.Rows[i].Cells[43].Style.BackColor = Color.White;
                }
            }

            for (int i = 1; i < DG_ProjData.Rows.Count; i++)//如下几列，第1行可以为空，从第2行到最后一行都不能为空，
            {
                object cellValue = DG_ProjData.Rows[i].Cells[24].Value;//导线串1型号，如果是空，报警
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    DG_ProjData.Rows[i].Cells[24].Style.BackColor = Color.Red;
                    jud_WireStr01_Type = true;
                }

                cellValue = DG_ProjData.Rows[i].Cells[26].Value;//导线串1绝缘子材质，如果是空，报警
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    DG_ProjData.Rows[i].Cells[26].Style.BackColor = Color.Red;
                    jud_WireStr01_insMaterial = true;
                }

                cellValue = DG_ProjData.Rows[i].Cells[27].Value;//导线串1绝缘子型号，如果是空，报警
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    DG_ProjData.Rows[i].Cells[27].Style.BackColor = Color.Red;
                    jud_WireStr01_insType = true;
                }

                cellValue = DG_ProjData.Rows[i].Cells[28].Value;//导线串1绝缘子片数，如果是空，或不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue) || !IsNumeric(cellValue.ToString()))
                {
                    DG_ProjData.Rows[i].Cells[28].Style.BackColor = Color.Red;
                    jud_WireStr01_insNum = true;
                }
                else
                { DG_ProjData.Rows[i].Cells[28].Style.BackColor = Color.White; }

                cellValue = DG_ProjData.Rows[i].Cells[39].Value;//地线串1，如果是空,报警
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    DG_ProjData.Rows[i].Cells[39].Style.BackColor = Color.Red;
                    jud_BWireStr01_Type = true;
                }
            }

            for (int i = 0; i < DG_ProjData.Rows.Count; i++)//如下几列，可以为空，但有些其他的具体要求，比如必须是数字、
            {
                object cellValue = DG_ProjData.Rows[i].Cells[25].Value;//导线串1夹角，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[25].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[25].Style.BackColor = Color.Red;
                        jud_WireStr01_Vangle = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[25].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[30].Value;//导线串2夹角，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[30].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[30].Style.BackColor = Color.Red;
                        jud_WireStr02_VAngle = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[30].Style.BackColor = Color.White; }
                }
                //31、32不要了，因为如果是直线塔，则可以为空，至于判断材质的问题，在前面的代码中已经考虑了。

                cellValue = DG_ProjData.Rows[i].Cells[33].Value;//导线串2片数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[33].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[33].Style.BackColor = Color.Red;
                        jud_WireStr02_insNum = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[33].Style.BackColor = Color.White; }
                }

                //40、41不要了，因为地线串有可能不需要绝缘子

                cellValue = DG_ProjData.Rows[i].Cells[42].Value;//地线串1片数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[42].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[42].Style.BackColor = Color.Red;
                        jud_BWireStr01_insNum = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[42].Style.BackColor = Color.White; }
                }
                //43、44、45不要了，因为地线串有可能不需要绝缘子，直线塔地线串也不需要

                cellValue = DG_ProjData.Rows[i].Cells[46].Value;//地线串2片数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[46].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[46].Style.BackColor = Color.Red;
                        jud_BWireStr02_insNum = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[46].Style.BackColor = Color.White; }
                }
                //47不需要了，直线塔没有跳线串，耐张塔也可能没有
                cellValue = DG_ProjData.Rows[i].Cells[48].Value;//跳线串V串夹角，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[48].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[48].Style.BackColor = Color.Red;
                        jud_TxStr_VAngle = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[48].Style.BackColor = Color.White; }
                }

                //49、50不需要了，直线塔没有跳线串，耐张塔也可能没有，绝缘子当然也就没有了

                cellValue = DG_ProjData.Rows[i].Cells[51].Value;//跳线串每肢绝缘子片数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[51].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[51].Style.BackColor = Color.Red;
                        jud_TxStr_insNum = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[51].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[52].Value;//悬垂串重锤片数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[52].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[52].Style.BackColor = Color.Red;
                        jud_XcHeavyHamNum = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[52].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[53].Value;//导线间隔棒数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[53].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[53].Style.BackColor = Color.Red;
                        jud_WireSpacerNum = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[53].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[54].Value;//后导每相防振锤数如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[54].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[54].Style.BackColor = Color.Red;
                        jud_WireHammer01_Num = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[54].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[55].Value;//前导每相防振锤数如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[55].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[55].Style.BackColor = Color.Red;
                        jud_WireHammer02_Num = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[55].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[56].Value;//后地每相防振锤数如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[56].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[56].Style.BackColor = Color.Red;
                        jud_BWireHammer01_Num = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[56].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[57].Value;//前地每相防振锤数如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[57].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[57].Style.BackColor = Color.Red;
                        jud_BWireHammer02_Num = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[57].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[58].Value;//转角度数，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[58].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[58].Style.BackColor = Color.Red;
                        jud_LineAngle = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[58].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[59].Value;//后侧垂直档距，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[59].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[59].Style.BackColor = Color.Red;
                        jud_LineAngle = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[59].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[60].Value;//前侧垂直档距，如果不是数字（为空已包含在内）
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[60].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[60].Style.BackColor = Color.Red;
                        jud_LineAngle = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[60].Style.BackColor = Color.White; }
                }

                cellValue = DG_ProjData.Rows[i].Cells[61].Value;//防舞增重系数 %，如果不是空，且不是数字
                if (MathLibrary.IsNullOrEmpty(cellValue))// 可为空
                {
                    DG_ProjData.Rows[i].Cells[61].Style.BackColor = Color.White;
                }
                else
                {
                    if (!IsNumeric(cellValue.ToString()))
                    {
                        DG_ProjData.Rows[i].Cells[61].Style.BackColor = Color.Red;
                        jud_Galloping_weight = true;
                    }
                    else
                    { DG_ProjData.Rows[i].Cells[61].Style.BackColor = Color.White; }
                }
            }

            if (jud_TowerNum == true)
            {
                DG_ProjData.Columns[0].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("杆塔编号列红色单元格有错误(不能是空)，请修改");
            }
            else
            { DG_ProjData.Columns[0].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TowerType == true)
            {
                DG_ProjData.Columns[1].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("杆塔类型列红色单元格有错误(只能是1或2)，请修改");
            }
            else
            { DG_ProjData.Columns[1].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TowerModel == true)
            {
                DG_ProjData.Columns[2].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("杆塔形式列红色单元格有错误(不能是空)，请修改");
            }
            else
            { DG_ProjData.Columns[2].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_PracticalH == true)
            {
                DG_ProjData.Columns[3].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("呼高列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[3].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Span == true)
            {
                DG_ProjData.Columns[4].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("档距列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[4].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Hs == true)
            {
                DG_ProjData.Columns[5].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("水平档距列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[5].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Vs == true)
            {
                DG_ProjData.Columns[6].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("垂直档距列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[6].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RulingSpan == true)
            {
                DG_ProjData.Columns[7].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("代表档距列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[7].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WeatherName == true)
            {
                DG_ProjData.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("气象区列红色单元格有错误(不能是空，或不能是数据库中不存在的气象区)，请修改");
            }
            else
            { DG_ProjData.Columns[8].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Terrain == true)
            {
                DG_ProjData.Columns[9].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地形列红色单元格有错误(只能是山地或平丘)，请修改");
            }
            else
            { DG_ProjData.Columns[9].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_ThreeDance == true)
            {
                DG_ProjData.Columns[10].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("是否为舞动区列红色单元格有错误(只能是“是”或“否”)，请修改");
            }
            else
            { DG_ProjData.Columns[10].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_ThreeCrossOver == true)
            {
                DG_ProjData.Columns[11].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("是否为三跨区列红色单元格有错误(只能是“是”或“否”)，请修改");
            }
            else
            { DG_ProjData.Columns[11].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea == true)
            {
                DG_ProjData.Columns[12].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("是否为稀有覆冰区列红色单元格有错误(只能是“是”或“否”)，请修改");
            }
            else
            { DG_ProjData.Columns[12].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea_Temp == true)
            {
                DG_ProjData.Columns[13].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("稀有覆冰区温度列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[13].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea_Wind == true)
            {
                DG_ProjData.Columns[14].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("稀有覆冰区风速列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[14].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea_WireIceThickness == true)
            {
                DG_ProjData.Columns[15].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("稀有覆冰区导线覆冰厚度列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[15].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_RareIceArea_BWireIceThickness == true)
            {
                DG_ProjData.Columns[16].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("稀有覆冰区地线覆冰厚度列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[16].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireHjz == true)
            {
                DG_ProjData.Columns[17].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线计算平均对地高度列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[17].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireHjz == true)
            {
                DG_ProjData.Columns[18].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线计算平均对地高度列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[18].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireName == true)
            {
                DG_ProjData.Columns[19].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线型号列红色单元格有错误(不能是空，或不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[19].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireHeightDifference == true)
            {
                DG_ProjData.Columns[20].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线挂点高差列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[20].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireBundle == true)
            {
                DG_ProjData.Columns[21].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线分裂数列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[21].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Wirefsafety == true)
            {
                DG_ProjData.Columns[22].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线安全系数列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[22].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireEverydayTension == true)
            {
                DG_ProjData.Columns[23].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线平均运行张力系数列红色单元格有错误(只能是数字且小于1)，请修改");
            }
            else
            { DG_ProjData.Columns[23].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr01_Type == true)
            {
                DG_ProjData.Columns[24].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串1 型号列红色单元格有错误(不能是空，或不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[24].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr01_Vangle == true)
            {
                DG_ProjData.Columns[25].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串1 V串夹角列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[25].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr01_insMaterial == true)
            {
                DG_ProjData.Columns[26].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串1 绝缘子材质列红色单元格有错误(不能是空，必须是玻璃、瓷或复合)，请修改");
            }
            else
            { DG_ProjData.Columns[26].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr01_insType == true)
            {
                DG_ProjData.Columns[27].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串1 绝缘子型号列红色单元格有错误(不能是空，不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[27].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr01_insNum == true)
            {
                DG_ProjData.Columns[28].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串1 每肢绝缘子片数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[28].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr02_Type == true)
            {
                DG_ProjData.Columns[29].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串2 型号列红色单元格有错误(如为耐张塔则不能是空，不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[29].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr02_VAngle == true)
            {
                DG_ProjData.Columns[30].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串2 V串夹角列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[30].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr02_insMaterial == true)
            {
                DG_ProjData.Columns[31].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串2 绝缘子材质列红色单元格有错误(只能是空，或玻璃、瓷、复合)，请修改");
            }
            else
            { DG_ProjData.Columns[31].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr02_insType == true)
            {
                DG_ProjData.Columns[32].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串2 绝缘子型号列红色单元格有错误(不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[32].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireStr02_insNum == true)
            {
                DG_ProjData.Columns[33].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线金具串2 每肢绝缘子片数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[33].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireName == true)
            {
                DG_ProjData.Columns[34].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线型号列红色单元格有错误(不能是空，或不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[34].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireHeightDifference == true)
            {
                DG_ProjData.Columns[35].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线挂点高差列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[35].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireBundle == true)
            {
                DG_ProjData.Columns[36].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线分裂数列红色单元格有错误(只能是数字，只能是1)，请修改");
            }
            else
            { DG_ProjData.Columns[36].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWirefsafety == true)
            {
                DG_ProjData.Columns[37].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线安全系数列红色单元格有错误(只能是数字)，请修改");
            }
            else
            { DG_ProjData.Columns[37].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireEverydayTension == true)
            {
                DG_ProjData.Columns[38].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线平均运行张力系数列红色单元格有错误(只能是数字且小于1)，请修改");
            }
            else
            { DG_ProjData.Columns[38].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireStr01_Type == true)
            {
                DG_ProjData.Columns[39].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线金具串1 型号列红色单元格有错误(不能是空，不能是数据库中不存在的型号，请修改");
            }
            else
            { DG_ProjData.Columns[39].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireStr01_insMaterial == true)
            {
                DG_ProjData.Columns[40].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线金具串1 绝缘子材质列红色单元格有错误(只能是空，或玻璃、瓷或复合)，请修改");
            }
            else
            { DG_ProjData.Columns[40].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireStr01_insType == true)
            {
                DG_ProjData.Columns[41].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线金具串1 绝缘子型号列红色单元格有错误(只能是空，不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[41].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireStr01_insNum == true)
            {
                DG_ProjData.Columns[42].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线金具串1 每肢绝缘子片数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[42].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireStr02_Type == true)
            {
                DG_ProjData.Columns[43].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线金具串2 型号列红色单元格有错误(如为耐张塔则不能是空，不能是数据库中不存在的型号，请修改");
            }
            else
            { DG_ProjData.Columns[43].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireStr02_insMaterial == true)
            {
                DG_ProjData.Columns[44].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线金具串2 绝缘子材质列红色单元格有错误(只能是空，或玻璃、瓷或复合)，请修改");
            }
            else
            { DG_ProjData.Columns[44].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireStr02_insType == true)
            {
                DG_ProjData.Columns[45].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线金具串2 绝缘子型号列红色单元格有错误(只能是空，不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[45].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireStr02_insNum == true)
            {
                DG_ProjData.Columns[46].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("地线金具串2 每肢绝缘子片数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[46].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TxStr_Type == true)
            {
                DG_ProjData.Columns[47].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("跳线金具串 型号列红色单元格有错误(只能是空或数据库已有型号)，请修改");
            }
            else
            { DG_ProjData.Columns[47].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TxStr_VAngle == true)
            {
                DG_ProjData.Columns[48].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("跳线金具串 V串夹角列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[48].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TxStr_insMaterial == true)
            {
                DG_ProjData.Columns[49].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("跳线金具串 绝缘子材质列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[49].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_TxStr_insType == true)
            {
                DG_ProjData.Columns[50].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("跳线金具串 绝缘子型号列红色单元格有错误(不能是数据库中不存在的型号)，请修改");
            }
            else
            { DG_ProjData.Columns[50].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色   


            if (jud_TxStr_insNum == true)
            {
                DG_ProjData.Columns[51].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("跳线金具串 每肢绝缘子片数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[51].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_XcHeavyHamNum == true)
            {
                DG_ProjData.Columns[52].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线悬垂串重锤片数量列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[52].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireSpacerNum == true)
            {
                DG_ProjData.Columns[53].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("导线间隔棒数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[53].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireHammer01_Num == true)
            {
                DG_ProjData.Columns[54].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("后导防振锤数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[54].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_WireHammer02_Num == true)
            {
                DG_ProjData.Columns[55].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("前导防振锤数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[55].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireHammer01_Num == true)
            {
                DG_ProjData.Columns[56].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("后地防振锤数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[56].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BWireHammer02_Num == true)
            {
                DG_ProjData.Columns[57].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("前地防振锤数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[57].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_LineAngle == true)
            {
                DG_ProjData.Columns[58].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("转角度数列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[58].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Vs_Rear == true)
            {
                DG_ProjData.Columns[59].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("后侧垂直档距列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[59].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Vs_Front == true)
            {
                DG_ProjData.Columns[60].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("前侧垂直档距列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[60].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_Galloping_weight == true)
            {
                DG_ProjData.Columns[61].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
                //MessageBox.Show("防舞增重系数 %列红色单元格有错误(只能是空或数字)，请修改");
            }
            else
            { DG_ProjData.Columns[61].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            progressForm.Close();

            bool isAllValid = (jud_TowerNum
                || jud_TowerType
                || jud_TowerModel
                || jud_PracticalH
                || jud_Span
                || jud_Hs
                || jud_Vs
                || jud_RulingSpan
                || jud_WeatherName
                || jud_Terrain
                || jud_ThreeDance
                || jud_ThreeCrossOver
                || jud_RareIceArea
                || jud_RareIceArea_Temp
                || jud_RareIceArea_Wind
                || jud_RareIceArea_WireIceThickness
                || jud_RareIceArea_BWireIceThickness
                || jud_WireHjz
                || jud_BWireHjz
                || jud_WireName
                || jud_WireHeightDifference
                || jud_WireBundle
                || jud_Wirefsafety
                || jud_WireEverydayTension
                || jud_WireStr01_Type
                || jud_WireStr01_Vangle
                || jud_WireStr01_insMaterial
                || jud_WireStr01_insType
                || jud_WireStr01_insNum
                || jud_WireStr02_Type//导线绝缘子串2
                || jud_WireStr02_VAngle//串2V串夹角°
                || jud_WireStr02_insMaterial//串2绝缘子类型
                || jud_WireStr02_insType//串2绝缘子型号
                || jud_WireStr02_insNum//串2每肢绝缘子片数
                || jud_BWireName//地线型号
                || jud_BWireHeightDifference//地线挂点高差m
                || jud_BWireBundle//地线分裂数
                || jud_BWirefsafety//地线安全系数
                || jud_BWireEverydayTension//地线平均运行张力系数
                || jud_BWireStr01_Type//地线绝缘子串1
                || jud_BWireStr01_insMaterial//地线串1绝缘子类型
                || jud_BWireStr01_insType//地线串1绝缘子型号
                || jud_BWireStr01_insNum//地线串1每肢绝缘子片数
                || jud_BWireStr02_Type//地线绝缘子串2
                || jud_BWireStr02_insMaterial//地线串2绝缘子类型
                || jud_BWireStr02_insType//地线串2绝缘子型号
                || jud_BWireStr02_insNum//地线串2每肢绝缘子片数
                || jud_TxStr_Type//跳线串型号
                || jud_TxStr_VAngle//V型跳线串夹角
                || jud_TxStr_insMaterial//跳线串绝缘子类型
                || jud_TxStr_insType//跳线绝缘子型号
                || jud_TxStr_insNum//跳线串绝缘子每肢片数
                || jud_XcHeavyHamNum //导线悬垂串重锤片数量
                || jud_WireSpacerNum//导线间隔棒数量
                || jud_WireHammer01_Num//后侧导线防振锤数量
                || jud_WireHammer02_Num//前侧导线防振锤数量
                || jud_BWireHammer01_Num//后侧地线防振锤数量
                || jud_BWireHammer02_Num//前侧地线防振锤数量
                || jud_LineAngle//转角度数
                || jud_Vs_Rear//后侧垂直档距
                || jud_Vs_Front//前侧垂直档距
                || jud_Galloping_weight);//防舞增重系数 %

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
        public static bool IsNumeric(string value)//其他模块也要用所以用了public static
        {
            return double.TryParse(value, out _);
        }

        private void SetDataValidations(Excel.Worksheet worksheet, int rowCount)
        {
            worksheet.Range["B2:B" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "1,2");// 杆塔类型
            worksheet.Range["J2:J" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "平丘,山地");// J列地形列
            worksheet.Range["K2:M" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "是,否");// 舞动区、三跨区、稀有覆冰区
            worksheet.Range["AA2:AA" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "复合,瓷,玻璃");// 绝缘子材质
            worksheet.Range["AF2:AF" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "复合,瓷,玻璃");// 绝缘子材质
            worksheet.Range["V2:V" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "1,2,3,4,5,6,7,8,9,10");// 绝缘子材质
            worksheet.Range["AK2:AK" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "1,2");// 地线分裂数
            worksheet.Range["AO2:AO" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "复合,瓷,玻璃");// 绝缘子材质
            worksheet.Range["AS2:AS" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "复合,瓷,玻璃");// 绝缘子材质
            worksheet.Range["AX2:AX" + rowCount].Validation.Add(Excel.XlDVType.xlValidateList, Excel.XlDVAlertStyle.xlValidAlertStop, Excel.XlFormatConditionOperator.xlBetween, "复合,瓷,玻璃");// 绝缘子材质
        }
        /// <summary>
        /// 根据绝缘子串参数查询绝缘子串参数反馈SL_CHUAN所用的数组
        /// </summary>
        /// <param name="DstrARR"></param>
        /// <returns></returns>
        private static object[,] DstrARRtoNewDstrARR(object[,] DstrARR)
        {
            int SL_CHUANrow = DstrARR.GetLength(0);
            object[,] NewDstrARR = new object[SL_CHUANrow, 15];
            for (int i = 0; i < SL_CHUANrow; i++)//填表
            {
                NewDstrARR[i, 0] = DstrARR[i, 0];
                NewDstrARR[i, 12] = DstrARR[i, 1];//V串夹角
                NewDstrARR[i, 13] = DstrARR[i, 2];//绝缘子材质
                NewDstrARR[i, 14] = DstrARR[i, 3];//绝缘子型式
                NewDstrARR[i, 4] = DstrARR[i, 4];//单肢绝缘子片数

                int insnum = 0;
                if (!MathLibrary.IsNullOrEmpty(DstrARR[i, 4]))//如果片数不是空就读取数字，默认为0
                { insnum = Convert.ToInt16(DstrARR[i, 4]); }
                string strtype = Convert.ToString(DstrARR[i, 0]);
                double strangle = 0;
                if (!MathLibrary.IsNullOrEmpty(DstrARR[i, 1]))
                { strangle = Convert.ToDouble(DstrARR[i, 1]); }
                string insmaterial = Convert.ToString(DstrARR[i, 2]);
                string instype = Convert.ToString(DstrARR[i, 3]);
                Insulator strdata01 = new Insulator();
                strdata01.CalInsPara(strtype, insmaterial, instype, insnum, strangle); //调用方法CalInsPara,查询绝缘子串参数

                NewDstrARR[i, 1] = strdata01.len;//串长
                NewDstrARR[i, 2] = strdata01.weight;//串重
                NewDstrARR[i, 3] = strdata01.unitnum;//联数
                NewDstrARR[i, 5] = strdata01.windarea;//单片绝缘子受风面积（m2/片）
                //6是单片覆冰厚度，这个参数与气象区有关，没法填写，只能空着
                NewDstrARR[i, 7] = strdata01.strength;//串强度
                NewDstrARR[i, 8] = strdata01.coffMaxload;//运行安全系数
                NewDstrARR[i, 9] = strdata01.coffEverydayload;//年平均气温安全系数
                NewDstrARR[i, 10] = strdata01.coffLinebreakage;//断线安全系数
                NewDstrARR[i, 11] = strdata01.coffStrbreakage;//断联安全系数
            }
            return NewDstrARR;
        }
        /// <summary>
        /// 删除excel的列
        /// </summary>
        /// <param name="sheet"></param>
        /// <param name="startCol"></param>
        /// <param name="endCol"></param>
        private static void DeleteColumnRange(Excel.Worksheet sheet, int startCol, int endCol)
        {
            // 从右向左删除避免索引变化
            for (int i = endCol; i >= startCol; i--)
            {
                sheet.Columns[i].Delete();
            }
        }

        /// <summary>
        /// 获取指定列的唯一值
        /// </summary>
        /// <param name="dataGridView"></param>
        /// <param name="col23"></param>
        /// <param name="col25"></param>
        /// <param name="col26"></param>
        /// <param name="col27"></param>
        /// <returns></returns>
        public static object[,] GetDistinctFourColumns(DataGridView dataGridView, int col23, int col25, int col26, int col27)
        {
            // 检查输入有效性
            if (dataGridView == null || dataGridView.Rows.Count == 0)
            {
                return new object[0, 4];
            }

            // 验证列索引
            int maxCol = Math.Max(Math.Max(col23, col25), Math.Max(col26, col27));
            if (maxCol >= dataGridView.Columns.Count)
            {
                return new object[0, 4];
            }

            // 使用四列组合作为唯一键
            var uniqueValues = new HashSet<Tuple<object, object, object, object>>();

            // 收集不重复项
            foreach (DataGridViewRow row in dataGridView.Rows)
            {
                if (!row.IsNewRow)
                {
                    object val23 = row.Cells[col23].Value;
                    object val25 = row.Cells[col25].Value;
                    object val26 = row.Cells[col26].Value;
                    object val27 = row.Cells[col27].Value;

                    uniqueValues.Add(Tuple.Create(val23, val25, val26, val27));
                }
            }

            // 构建结果数组
            object[,] result = new object[uniqueValues.Count, 4];
            int index = 0;

            foreach (var tuple in uniqueValues)
            {
                result[index, 0] = tuple.Item1; // 第23列
                result[index, 1] = tuple.Item2; // 第25列
                result[index, 2] = tuple.Item3; // 第26列
                result[index, 3] = tuple.Item4; // 第27列
                index++;
            }

            return result;

        }
        /// <summary>
        /// 获取DataGridView指定5列的唯一值，并返回一个二维数组
        /// </summary>
        /// <param name="dataGridView"></param>
        /// <param name="col23"></param>
        /// <param name="col24"></param>
        /// <param name="col25"></param>
        /// <param name="col26"></param>
        /// <param name="col27"></param>
        /// <returns></returns>
        public static object[,] GetDistinctFiveColumns(DataGridView dataGridView, int col23, int col24, int col25, int col26, int col27)
        {
            // 检查输入有效性
            if (dataGridView == null || dataGridView.Rows.Count == 0)
            {
                return new object[0, 5];
            }

            // 验证列索引
            int maxCol = Math.Max(Math.Max(col23, col25), Math.Max(col26, col27));
            if (maxCol >= dataGridView.Columns.Count)
            {
                return new object[0, 5];
            }

            // 使用四列组合作为唯一键
            var uniqueValues = new HashSet<Tuple<object, object, object, object, object>>();

            // 收集不重复项
            foreach (DataGridViewRow row in dataGridView.Rows)
            {
                if (!row.IsNewRow)
                {
                    object val23 = row.Cells[col23].Value;
                    object val24 = row.Cells[col24].Value;
                    object val25 = row.Cells[col25].Value;
                    object val26 = row.Cells[col26].Value;
                    object val27 = row.Cells[col27].Value;

                    uniqueValues.Add(Tuple.Create(val23, val24, val25, val26, val27));
                }
            }
            // 构建结果数组
            object[,] result = new object[uniqueValues.Count, 5];
            int index = 0;

            foreach (var tuple in uniqueValues)
            {
                result[index, 0] = tuple.Item1; // 第23列
                result[index, 1] = tuple.Item2; // 第24列
                result[index, 2] = tuple.Item3; // 第25列
                result[index, 3] = tuple.Item4; // 第26列
                result[index, 4] = tuple.Item5; // 第27列
                index++;
            }
            return result;
        }
        /// <summary>
        /// 已知两个列数相同均为cols的数组，合并成一个数组
        /// </summary>
        /// <param name="DstrARR1">数组1</param>
        /// <param name="DstrARR2">数组2</param>
        /// <param name="cols">列数</param>
        /// <returns></returns>
        public static object[,] MergeArrays(object[,] DstrARR1, object[,] DstrARR2, int cols)
        {
            // 获取两个数组的行数
            int rows1 = DstrARR1.GetLength(0);
            int rows2 = DstrARR2.GetLength(0);

            // 创建新数组
            object[,] DstrARR = new object[rows1 + rows2, cols];

            // 复制第一个数组
            for (int i = 0; i < rows1; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    DstrARR[i, j] = DstrARR1[i, j];
                }
            }

            // 复制第二个数组
            for (int i = 0; i < rows2; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    DstrARR[rows1 + i, j] = DstrARR2[i, j];
                }
            }

            return DstrARR;
        }

        /// <summary>
        /// 获取数组中不重复的行，这个可以适用object类型的数组，每个元素的内容格式为空、为数值、字符串都可以过滤
        /// </summary>
        /// <param name="arr"></param>
        /// <returns></returns>
        public static object[,] GetDistinctColumns(object[,] arr)
        {
            if (arr == null || arr.GetLength(0) == 0)
                return new object[0, 5];

            if (arr.GetLength(1) < 5)
                return new object[0, 5];

            // 使用自定义比较器解决类型差异问题
            var uniqueValues = new HashSet<string>(new CustomStringComparer());
            var distinctRows = new List<object[]>();

            for (int i = 0; i < arr.GetLength(0); i++)
            {
                // 1. 标准化数据类型
                object[] row = new object[5];
                for (int j = 0; j < 5; j++)
                {
                    object val = arr[i, j];
                    if (val == null || val is DBNull)// 处理空值统一化
                        val = "∅"; // 统一空值标记                    
                    else if (IsNumeric(val))// 数值类型标准化
                        val = Convert.ToDecimal(val);
                    else if (val is string str)// 字符串标准化（去除隐藏字符）
                        val = str.Trim();
                    row[j] = val;
                }

                // 2. 生成标准化哈希键
                string key = $"{row[0]}|{row[1]}|{row[2]}|{row[3]}|{row[4]}";

                // 3. 通过哈希键去重
                if (uniqueValues.Add(key))
                    distinctRows.Add(new object[] { arr[i, 0], arr[i, 1], arr[i, 2], arr[i, 3], arr[i, 4] });
            }

            // 构建结果数组
            object[,] result = new object[distinctRows.Count, 5];
            for (int i = 0; i < distinctRows.Count; i++)
                for (int j = 0; j < 5; j++)
                    result[i, j] = distinctRows[i][j];
            return result;
        }

        // 自定义比较器忽略大小写
        private class CustomStringComparer : IEqualityComparer<string>
        {
            public bool Equals(string x, string y)
                => string.Equals(x, y, StringComparison.OrdinalIgnoreCase);

            public int GetHashCode(string obj)
                => obj.ToLowerInvariant().GetHashCode();
        }

        // 数值类型检测
        private static bool IsNumeric(object value)
        {
            return value is int || value is decimal
                || value is double || value is float
                || value is long || value is short;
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
            ToolStripMenuItem exportItemD = new ToolStripMenuItem("导出定位检查表");
            ToolStripMenuItem deleteItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem SaveProjItem = new ToolStripMenuItem("保存");

            contextMenu1.Items.AddRange(new ToolStripItem[] { importProjItem, checkProjItem, exportProjItem, exportItemD, deleteItem, SaveProjItem });
            DG_ProjData.ContextMenuStrip = contextMenu1;// 为DataGridView分配右键菜单

            importProjItem.Click += (sender, e) =>
            {
                Imput_projData(); // 这里添加导入逻辑
            };// 这里添加导入逻辑
            checkProjItem.Click += (sender, e) =>
            {
                bool isDataValid = CheckProjData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };

            exportProjItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("工程数据", DG_ProjData); };// 这里添加导出逻辑
            exportItemD.Click += (sender, e) => { ExportPositionChecklist(); };//添加导出逻辑
            deleteItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_ProjData);// 这里添加删除逻辑
            };
            SaveProjItem.Click += (sender, e) =>
            {
                DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_ProjData, "towerload_projdata", Global.LocalConnectionString);
            };//添加保存逻辑

            ContextMenuStrip contextMenu2 = new ContextMenuStrip();
            ToolStripMenuItem importTowerItem = new ToolStripMenuItem("导入杆塔数据");
            ToolStripMenuItem checkTowerItem = new ToolStripMenuItem("检查杆塔数据");
            ToolStripMenuItem exportTowerItem = new ToolStripMenuItem("导出杆塔数据");
            ToolStripMenuItem deleteTowerItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem SaveTowerItem = new ToolStripMenuItem("保存");
            contextMenu2.Items.AddRange(new ToolStripItem[] { importTowerItem, checkTowerItem, exportTowerItem, deleteTowerItem, SaveTowerItem });// 将菜单项添加到菜单中
            DG_TowerData.ContextMenuStrip = contextMenu2;// 为DataGridView分配右键菜单

            importTowerItem.Click += (sender, e) =>
            {
                string sheetName = "荷载计算用杆塔参数表";
                bool importSuccess = ExcelHelper.ImportExcel(sheetName, TowerDataHead, DG_TowerData);
                if (!importSuccess)
                {
                    return;
                }
                tabControl1.SelectedTab = tabPage2;//切换到第1个选项卡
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
            exportTowerItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("荷载计算用杆塔参数表", DG_TowerData); };//添加导出逻辑
            deleteTowerItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_TowerData);// 这里添加删除逻辑
            };
            SaveTowerItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerData, "towerload_towerdata", Global.LocalConnectionString); };//添加保存逻辑                                                                                                  //

            ContextMenuStrip contextMenu3 = new ContextMenuStrip();
            ToolStripMenuItem importUnbalanceItem = new ToolStripMenuItem("导入不平衡张力数据");
            ToolStripMenuItem checkUnbalanceItem = new ToolStripMenuItem("检查不平衡张力数据");
            ToolStripMenuItem exportUnbalanceItem = new ToolStripMenuItem("导出不平衡张力数据");
            ToolStripMenuItem deleteUnbalanceItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem SaveUnbalanceItem = new ToolStripMenuItem("保存");
            contextMenu3.Items.AddRange(new ToolStripItem[] { importUnbalanceItem, checkUnbalanceItem, exportUnbalanceItem, deleteUnbalanceItem, SaveUnbalanceItem });// 将菜单项添加到菜单中
            DG_Unbalance.ContextMenuStrip = contextMenu3;// 为DataGridView分配右键菜单

            importUnbalanceItem.Click += (sender, e) =>
            {
                string sheetName = "纵向不平衡张力";
                bool importSuccess = ExcelHelper.ImportExcel(sheetName, UnbalanceDataHead, DG_Unbalance);
                if (!importSuccess)
                {
                    return;
                }
                bool isDataValid = CheckUnbalanceData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
                MessageBox.Show($"已完成导入。");
            };// 添加导入逻辑
            checkUnbalanceItem.Click += (sender, e) =>
            {
                bool isDataValid = CheckUnbalanceData();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };
            exportUnbalanceItem.Click += (sender, e) => { DataGridViewHelper.PutOutExcel("纵向不平衡张力", DG_Unbalance); };//添加导出逻辑
            deleteUnbalanceItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_Unbalance);// 这里添加删除逻辑
            };

            SaveUnbalanceItem.Click += (sender, e) => { DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_Unbalance, "towerload_unbalancedata", Global.LocalConnectionString); };//添加保存逻辑                                                                                                  //

        }

        private void releaseObject(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            { Marshal.ReleaseComObject(obj); }
            obj = null;
        }
        /// <summary>
        /// 求单侧垂直档距对应线长
        /// </summary>
        /// <param name="towerM01">>本塔塔型</param>
        /// <param name="towerM02">>前侧塔型</param>
        /// <param name="fls">>导线分裂数</param>
        /// <param name="span">档距m</param>
        /// <param name="wireWeight">导线单位质量kg</param>
        /// <param name="strlength01">后侧绝缘子串长度m</param>
        /// <param name="strweight01">>后侧绝缘子串质量kg</param>
        /// <param name="strlength02">前侧绝缘子串长度m</param>
        /// <param name="strweight02">>前侧绝缘子串质量kg</param>
        /// <param name="h">挂点高差m，相邻侧比塔高为正，比本塔低为负</param>
        /// <param name="T0">导线水平张力N</param>
        /// <returns>返回一个数组，包括这一档内后侧杆塔挂点到弧垂最低点线长、弧垂最低点到前侧挂点处的线长、档距中间的弧垂</returns>
        public static double[] LV(int towerM01, int towerM02, int fls, double span, double h, double wireWeight, double strlength01, double strweight01, double strlength02, double strweight02, double T0)
        {
            double g = Global.CalPara.TxG;
            if (towerM01 == 1)
            {
                h += strlength01;
                strlength01 = 0;
                strweight01 = 0;
            }
            if (towerM02 == 1)
            {
                h -= strlength02;
                strlength02 = 0;
                strweight02 = 0;
            }

            double f0 = f0X(span, wireWeight, T0, h);//√不计耐张串影响的档距中央导线弧垂
            double cos = span / Math.Sqrt(span * span + h * h);//√
            //这里LVZ代表的意思是：将导线近似认为是一条抛物线的话，如果有高差或耐张绝缘子串，则LVZ代表高差和耐张绝缘子串对垂直档距的影响值单位（m）
            //具体说来，就是高差h为正(即本塔垂直档距就会减小)，本塔有耐张串，则本塔垂直档距也会变小。对侧有耐张串，则本塔的垂直档距就会变大。
            //用一半的档距减LVZ就得到本塔向前档单侧垂直档距数值。
            double LVZ = span * h / (8 * f0) + ((strweight01 / fls - wireWeight * strlength01) * strlength01 - (strweight02 / fls - wireWeight * strlength02) * strlength02) * cos * cos / (2 * span * wireWeight);
            //考虑耐张串影响时的档距中央导线弧垂
            double f1 = f0 +((strweight01 / fls - wireWeight * strlength01) * strlength01 + (strweight02 / fls - wireWeight * strlength02) * strlength02) * cos / (4 * T0);

            double a = wireWeight * g / (2 * T0 * cos);//导线形成的抛物线曲线函数中，X2的系数a√
            double b = -span * wireWeight * g / (2 * T0 * cos) + h / span + ((strweight01 / fls - wireWeight * strlength01) * strlength01 - (strweight02 / fls - wireWeight * strlength02) * strlength02) * g * cos / (2 * T0 * span);//导线形成的抛物线曲线函数中，X的系数b√
            double c = -(strweight01 / fls - wireWeight * strlength01) * strlength01 * cos / (2 * T0);//导线形成的抛物线曲线函数中，常数c
            double LVH = span / 2 - LVZ;//本塔前侧单侧垂直档距m
            double LVQ = span / 2 + LVZ;//本塔前侧塔的后侧单侧垂直档距m
            //return new double[] { LVH, LVQ };
            double[] result = linelength_LVH(a, b, LVH, span);
            //return result;
            return new double[] { result[0], result[1], f1 };

        }

        /// <summary>
        /// 不计耐张串影响的档距中央导线弧垂，也就是这一档的最大弧垂m
        /// </summary>
        /// <param name="span">档距</param>
        /// <param name="wireWeight">导线单位自重力</param>
        /// <param name="T0">导线水平张力N</param>
        /// <param name="h">挂点高差m</param>
        /// <returns></returns>
        public static double f0X(double span, double wireWeight, double T0, double h)
        {
            double cos = span / Math.Sqrt(span * span + h * h);
            double sag = wireWeight * Global.CalPara.TxG * span * span / (8 * T0 * cos);
            return sag;
        }
        /// <summary>
        /// 计算抛物线最低点两侧线长m。查阅算法：对于函数f(x)=ax2+bx+c，任意x=t0至x=t1两点之间的弧长需要采用积分算法。L=[（2at1+b）*√((2at1+b)^2+1)+ln(（2at1+b）+√((2at1+b)^2+1))]/4a-[（2at0+b）*√((2at0+b)^2+1)+ln(（2at0+b）+√((2at0+b)^2+1))]/4a
        /// </summary>
        /// <param name="a">二次项系数</param>
        /// <param name="b">一次项系数</param>
        /// <param name="x">弧垂最低点x值</param>
        /// <param name="span">档距</param>
        /// <returns></returns>
        public static double[] linelength_LVH(double a, double b, double x, double span)
        {
            double zx = 2 * a * x + b;
            double zspan = 2 * a * span + b;
            double denominator = 4 * Math.Abs(a);
            double resultQian = (zspan * Math.Sqrt(zspan * zspan + 1) + Math.Log(zspan + Math.Sqrt(zspan * zspan + 1)) - zx * Math.Sqrt(zx * zx + 1) - Math.Log(zx + Math.Sqrt(zx * zx + 1))) / denominator;
            double resultHou = (zx * Math.Sqrt(zx * zx + 1) + Math.Log(zx + Math.Sqrt(zx * zx + 1)) - b * Math.Sqrt(b * b + 1) - Math.Log(b + Math.Sqrt(b * b + 1))) / denominator;
            return new double[] { Math.Round(resultHou, 1), Math.Round(resultQian, 1) };
        }
        /// <summary>
        /// 杆塔荷载计算
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void ALLstart_Click(object sender, EventArgs e)
        {
            
            bool isDataValid = CheckProjData();
            if (isDataValid)//如果有错误则无法开始计算
            {
                return;
            }
            foreach (DataGridViewColumn column in DG_ProjData.Columns)
            {
                if (column.HeaderCell.Style.BackColor == Color.Red)
                {
                    MessageBox.Show("红色表头列有错误：" + column.HeaderText + "请修改并检查工程数据表后再重新进行荷载计算。");
                    return;
                }
            }
            if (DG_ProjData.Rows.Count < 3)//1判断数据表里到底有几行数据，如果ProjData有三行或三行以上数据才能开始计算，否则就要退出
            {
                MessageBox.Show($"至少导入连续的三个塔才能进行荷载计算，请重新导入数据。");
                return;
            }
            if (DG_TowerData.Rows.Count == 0)
            {
                MessageBox.Show($"杆塔数据为空，请导入杆塔数据后再进行荷载计算。");
                return;
            }
            int StarttowerNum = 0;
            for (int i = 1; i <= DG_ProjData.Rows.Count - 1; i++)//2判断起始塔号和终止他号谁先谁后，如果终止塔号在起始塔号前面，就要提示并退出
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
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerData, "towerload_towerdata", Global.LocalConnectionString);//接下来要在本地数据库中查询杆塔数据，所以这里需将杆塔数据导入到本地数据库中
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_Unbalance, "towerload_unbalancedata", Global.LocalConnectionString);
            // 3 弹出文件夹选择对话框，先下载到本地一个excel模板，写入基本的工程参数.接下来的批量计算均以这个模板为基础，修改、复制、另存
            FolderBrowserDialog folderDialog = new FolderBrowserDialog();
            folderDialog.Description = $"请选择或新建保存杆塔荷载文件的文件夹";
            folderDialog.ShowNewFolderButton = true; // 允许显示新建文件夹按钮
            string selectedPath = "";
            if (folderDialog.ShowDialog() != DialogResult.OK)// 如果点取消，确保后续代码不执行
            { return; }
            selectedPath = folderDialog.SelectedPath;
            string fileNameSource = "MB_安徽院批量开杆塔荷载模板.xlsx";//模板名称
            string newFixedFileName = $"{Global.Config.ProInf.ProjNum}安徽院杆塔荷载_{DateTime.Now.ToString("yyyyMMdd_HHmmss")}.xlsx";
            string outputPath = Path.Combine(selectedPath, newFixedFileName);
            ProgressBarForm progressForm1 = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
            progressForm1.Show();
            progressForm1.Text = "开始处理表格模板，请稍等……";

            string fileCreateTime;
            // 1. 从数据库查询文件数据（核心：数据库操作与文件下载分离）
            byte[] fileData = GetFileDataFromDb("files_mb", fileNameSource, out fileCreateTime);
            if (fileData == null)
            {
                MessageBox.Show($"云端数据库中没有找到名为“{fileNameSource}”的模板文件，请联系管理员");
                return;
            }
            File.WriteAllBytes(outputPath, fileData);// 2. 下载文件（将数据库二进制数据写入本地文件）

            Excel.Application xlApp = null;
            xlApp = new Excel.Application();
            if (xlApp == null)
            {
                MessageBox.Show($"无法启动Excel，可能没有安装Excel或者安装不正确。");
                return;
            }
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Worksheet xlWorkSheet01 = null;
            Excel.Worksheet xlWorkSheet02 = null;
            Excel.Worksheet xlWorkSheet03 = null;
            object misValue = System.Reflection.Missing.Value;


            try
            {
                CacheHelper.InsulatorStringCache = DataGridViewHelper.LoadAllInsulatorStringCache();
                CacheHelper.InsulatorXCache = DataGridViewHelper.LoadAllInsulatorXCache();

                xlWorkBook = xlApp.Workbooks.Open(outputPath);//打开这个excel表格，
                xlWorkSheet = xlWorkBook.Sheets["杆塔荷载"];
                xlWorkSheet02 = xlWorkBook.Sheets["工程数据"];
                xlWorkSheet03 = xlWorkBook.Sheets["导地线参数"];//后来增加的，用于查看导线参数，因为荷载中显示的导线参数不全，万一错了，这里有个检查的机会
                //打开这个excel表格，开始写入基本的工程参数
                ExcelHelper.SetCellValue(xlWorkSheet, 4, 4, Global.Config.ProInf.ProjName); //工程名称
                ExcelHelper.SetCellValue(xlWorkSheet, 7, 4, Global.Config.ProInf.ProjNum); //工程号
                ExcelHelper.SetCellValue(xlWorkSheet, 10, 5, ProjVoltage.Text); //电压等级
                ExcelHelper.SetCellValue(xlWorkSheet, 34, 5, Global.Username);//计算人
                if (NewVersion.Checked == true) //如果采用新国标DLT 5582-2020计算
                {
                    ExcelHelper.SetCellValue(xlWorkSheet, 16, 4, "DLT 5582-2020《架空输电线路电气设计规范》、DL/T 5551-2018《架空输电线路荷载规范》");
                }
                else
                {
                    ExcelHelper.SetCellValue(xlWorkSheet, 16, 4, "GB 50545-2010《110kV~750kV架空输电线路设计规范》等");
                }
                ExcelHelper.SetRangeValue(xlWorkSheet, 48, 3, 3, 1, new int[3, 1] { { Convert.ToInt16(ProjCircuit.Text) }, { Convert.ToInt16(ProjPhase.Text) }, { Convert.ToInt16(ProjGroundwire.Value) } }); //回路\相数\地线根数是普通地线+光缆
                ExcelHelper.SetCellValue(xlWorkSheet, 86, 1, TyphoonArea.Text); //是否处于沿海受台风影响地区
                ExcelHelper.SetRangeValue(xlWorkSheet, 86, 4, 1, 7, new object[] { Global.CalPara.TxG, Grh.Text, RearGroundWire.Text, FrontGroundWire.Text, LineType.Text, Convert.ToDouble(DistanceMidToLow.Text), Bwire5mm.Text }); //重力加速度、地面粗糙度类别、后侧地线是否参与计算、地面粗糙度类别、线路重要等级、线路平均中下导线垂距、地线是否加5mm
                //将工程数据导入到工程数据表中
                object[,] Projd = DataGridViewHelper.PutOutArr(DG_ProjData, DG_ProjData.Columns.Count);
                ExcelHelper.SetRangeValue(xlWorkSheet02, 1, 1, Projd.GetLength(0), Projd.GetLength(1), Projd);

                //将导地线线参数导入到参数表中
                Dictionary<string, Conductor> wireCache = new Dictionary<string, Conductor>();// 1. 创建导地线缓存字典
                // 2. 分别获取 导线、地线 数据
                List<(string name, object[] data)> wireList = DataGridViewHelper.GetConductorParamList(DG_ProjData, 19, wireCache,"导线");
                List<(string name, object[] data)> bWireList = DataGridViewHelper.GetConductorParamList(DG_ProjData, 34, wireCache, "地线");
                // 3. 写入 Excel（你原来的逻辑，完全自由）
                int rowIndex = 2;
                foreach (var item in wireList)// 写入导线
                {
                    ExcelHelper.SetCellValue(xlWorkSheet03, rowIndex, 1, item.name);
                    ExcelHelper.SetRangeValue(xlWorkSheet03, rowIndex, 2, 1, 10, item.data);
                    rowIndex++;
                }                
                foreach (var item in bWireList)// 写入地线
                {
                    ExcelHelper.SetCellValue(xlWorkSheet03, rowIndex, 1, item.name);
                    ExcelHelper.SetRangeValue(xlWorkSheet03, rowIndex, 2, 1, 10, item.data);
                    rowIndex++;
                }

                //✅ 优化：全局缓存所有地线金具串（一次计算，全表复用）
                Dictionary<string, Insulator> BWireInsulatorString = DataGridViewHelper.GetBWingInsulatorCache(DG_ProjData);// 1. 创建地线绝缘子串缓存字典
                Dictionary<string, Insulator> WireInsulatorString = DataGridViewHelper.GetWingInsulatorCache(DG_ProjData);// 1. 创建导线绝缘子串缓存字典

                string[] headerArray = TowerDataHead.ToArray();
                string TowerTypeStr = "";
                bool judjement_TowerDesignModel = true;//这个布尔型变量用于判断录入到本地数据库中的杆塔数据，里面是不是有这个塔型
                double[] Te0 = new double[10];//定义二维数字，用于存放后侧导线、前侧导线、后侧地线、前侧地线的张力
                double[] Te1 = new double[10];//定义二维数字，用于存放后侧导线、前侧导线、后侧地线、前侧地线的张
                double[] Te2 = new double[10];//定义二维数字，用于存放后侧导线、前侧导线、后侧地线、前侧地线的张
                double[] Te3 = new double[10];//定义二维数字，用于存放后侧导线、前侧导线、后侧地线、前侧地线的张
                double[] LVline0 = new double[10];//定义二维数字，用于存放后侧导线、前侧导线、后侧地线、前侧地线单侧垂直档距内的线长
                double[] LVline1 = new double[10];//定义二维数字，用于存放后侧导线、前侧导线、后侧地
                double[] LVline2 = new double[10];//定义二维数字，用于存放后侧导线、前侧导线、后侧地
                double[] LVline3 = new double[10];//定义二维数字，用于存放后侧导线、前侧导线、后侧地
                double distanceMidToLow = Convert.ToDouble(DistanceMidToLow.Text);

                progressForm1.Close();
                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();

                for (int i = StarttowerNum; i <= EndtowerNum; i++)
                {
                    int progress = 100 * (i + 1 - StarttowerNum) / (EndtowerNum - StarttowerNum + 1);
                    progressForm.Text = "完成荷载计算：第" + (i - StarttowerNum) + "本/合计" + (EndtowerNum - StarttowerNum + 1) + "本";
                    progressForm.UpdateProgress(progress);//进度条启动更新
                    System.Threading.Thread.Sleep(100); // 模拟耗时操作

                    object TWDesignNum = DG_ProjData.Rows[i].Cells[0].Value;
                    string TWNum = TWDesignNum == null || TWDesignNum == DBNull.Value ? "" : TWDesignNum.ToString().Trim(); // 去除空格，避免"   "被误认为有效数据
                    if (string.IsNullOrEmpty(TWNum))
                    {
                        MessageBox.Show("存在杆塔编号为空情况，已标注红色，请先录入数据再进行计算！");
                        DG_ProjData.Rows[i].Cells[0].Style.ForeColor = Color.Red;
                        break;
                    }
                    //4.1做个判断，如果塔型中写的是1，则是直线塔，如果塔型中写的是2，则是耐张塔，放在变量TowerType内，开荷载后作为荷载表的文件名的一部分使用
                    object judTowerType = DG_ProjData.Rows[i].Cells[1].Value;
                    if (Convert.ToInt16(judTowerType) == 1)
                    { TowerTypeStr = "_直线塔"; }
                    else
                    { TowerTypeStr = "_耐张塔"; }

                    string newTableName = $"{TWDesignNum}_{Convert.ToString(DG_ProjData.Rows[i].Cells[2].Value)}_{TowerTypeStr}";
                    newTableName = newTableName.Replace("/", "").Replace("\\", "").Replace("?", "").Replace("*", "").Replace("[", "").Replace("]", "").Replace(":", "").Replace("|", "").Replace("\"", "");
                    if (newTableName.Length > 31)
                    { newTableName = newTableName.Substring(0, 31); }
                    xlWorkSheet.Copy(After: xlWorkBook.Sheets[xlWorkBook.Sheets.Count]);//在后方复制一个表                                    
                    xlWorkSheet01 = (Excel.Worksheet)xlWorkBook.Sheets[xlWorkBook.Sheets.Count]; // 获取刚复制出的新工作表（通过 Sheets 集合的最后一个元素获取）
                    xlWorkSheet01.Name = newTableName;// 2. 重命名新工作表

                    //4.2提取具体塔型，以便在本地数据库towerload_towerdata中找到有没有录入这个塔                
                    string TowerDesignModel = DG_ProjData.Rows[i].Cells[2].Value.ToString();//指的是杆塔具体型号                        
                    string query = "SELECT * FROM towerLoad_towerdata WHERE TowerDesignModel = ?";//注意从Access数据库中查询用问号
                    OleDbParameter[] parameters = new OleDbParameter[]
                    {
                        new OleDbParameter
                        {
                            OleDbType =OleDbType.VarChar,// 可选：指定参数类型（增强稳定性，推荐加）                                
                            Value = TowerDesignModel ?? string.Empty// 核心：只需要赋值，Access按顺序匹配，加空值处理，避免null异常
                        }
                    };
                    // 3. 执行参数化查询（传递参数数组，而非null）
                    TowerLoadTower towerLoadTower = Global.dbProject.GetDataTable(query, parameters).ToSingleModel<TowerLoadTower>();
                    if (towerLoadTower == null)
                    {
                        judjement_TowerDesignModel = false;//部分塔型没有，最后完成计算时做个提醒
                        DG_ProjData.Rows[i].Cells[2].Style.ForeColor = Color.Red;
                        continue;
                    }

                    judjement_TowerDesignModel = true;
                    ExcelHelper.SetCellValue(xlWorkSheet01, 39, 4, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));//加入生成表格的时间
                    ExcelHelper.SetCellValue(xlWorkSheet01, 39, 11, fileCreateTime + "上传版本");//版本
                    ExcelHelper.SetCellValue(xlWorkSheet01, 43, 3, TWDesignNum);

                    object[,] TWArray = new object[3, 61];
                    for (int j = 0; j <= 60; j++)// 填写"工程数据"表相关内容，输出查询结果
                    {
                        TWArray[0, j] = DG_ProjData.Rows[i - 1].Cells[j].Value?.ToString(); // 对应第2行
                        TWArray[1, j] = DG_ProjData.Rows[i].Cells[j].Value?.ToString();     // 对应第3行
                        TWArray[2, j] = DG_ProjData.Rows[i + 1].Cells[j].Value?.ToString(); // 对应第4行
                    }
                    TowerLoadProj TW01 = new TowerLoadProj();//后侧塔的工程参数
                    TowerLoadProj TW = new TowerLoadProj();//本塔的工程参数
                    TowerLoadProj TW02 = new TowerLoadProj();//前侧塔的工程参数
                    var towers = new[] { TW01, TW, TW02 };
                    // 获取TowerLoadProj的所有公共属性（按声明顺序）
                    var properties = typeof(TowerLoadProj).GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance).OrderBy(p => p.MetadataToken).ToList(); // 按声明顺序排列
                                                                                                                                                                                                  // 转换辅助方法（同上，处理null和类型转换）
                    for (int row = 0; row < 3; row++)
                    {
                        var tower = towers[row];
                        for (int col = 0; col < properties.Count && col < 61; col++)
                        {
                            var prop = properties[col];
                            var value = TWArray[row, col]; // 原始值（可能为null、数字、字符串等）                                        
                            object convertedValue;// 处理值：只对null或空白字符串替换，有值则正常转换
                            if (value == null || (value is string str && string.IsNullOrWhiteSpace(str)))
                            {
                                if (prop.PropertyType == typeof(int) || prop.PropertyType == typeof(double))// 无效值：按类型替换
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
                                catch// 转换失败（如字符串无法转数字）：按无效值处理
                                {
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
                    // 填写"杆塔荷载"单元格相关内容，输出查询结果

                    if (towerLoadTower.PlanHs.HasValue)//规划水平档距，单位m//使用HasValue看它是不是空值，如果不是则：
                    { ExcelHelper.SetCellValue(xlWorkSheet01, 45, 8, towerLoadTower.PlanHs.Value); }
                    if (towerLoadTower.PlanVs.HasValue)//规划垂直档距，单位m//使用HasValue看它是不是空值，如果不是则：
                    { ExcelHelper.SetCellValue(xlWorkSheet01, 48, 8, towerLoadTower.PlanVs.Value); }
                    int wire_arm_layer = 1;//导线横担层数
                    if (towerLoadTower.PhaseMidWire.HasValue && towerLoadTower.PhaseMidWire != 0)//有中相
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 53, 3, towerLoadTower.WiresDisMid_Low); //中下导线距m
                        wire_arm_layer = 2;//说明有两层横担
                    }
                    if (towerLoadTower.PhaseUpWire.HasValue && towerLoadTower.PhaseUpWire != 0)//有上相
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 52, 3, towerLoadTower.WiresDisUp_Low); //上下导线距m
                        wire_arm_layer++;//导线横担层数再加1层
                        ExcelHelper.SetCellValue(xlWorkSheet01, 55, 3, towerLoadTower.WiresDisGroung_Up + towerLoadTower.WiresDisUp_Low); //如果有上相，就地线支架+上相对下相距离
                    }
                    else
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 55, 3, towerLoadTower.WiresDisGroung_Up + towerLoadTower.WiresDisMid_Low); //如果没有上相，就地线支架+中相对下相距离
                    }
                    ExcelHelper.SetCellValue(xlWorkSheet01, 51, 3, wire_arm_layer);//最终确定导线横担层数，填写到表里

                    for (int j = 66; j <= 69; j++) //查询导地线参数，给防护金具等参数赋值
                    {
                        object cellValueObj = ExcelHelper.GetCellValue(xlWorkSheet01, j, 3);
                        string cellValue = cellValueObj?.ToString() ?? "";//EXCEL表里用的函数是：INDEX(工程数据!S:S,MATCH($C$43,工程数据!$A:$A,0)-1)，如果为空，则单元格里显示0
                        if (cellValue != "0" && cellValue != "")
                        {
                            string wirename = cellValue;
                            wireCache.TryGetValue(wirename, out Conductor conductor);

                            if (conductor != null)
                            {
                                ExcelHelper.SetCellValue(xlWorkSheet01, j, 5, conductor.diameter);//直径
                                ExcelHelper.SetCellValue(xlWorkSheet01, j, 6, conductor.weight);//单位质量
                                ExcelHelper.SetCellValue(xlWorkSheet01, j, 17, conductor.coolvalue);//新线降温值

                                if (j == 66) //后侧导线
                                {
                                    ExcelHelper.SetCellValue(xlWorkSheet01, j + 216, 4, "=" + conductor.RTS + "*0.95*$D$66/$H$66");
                                }
                                if (j == 67) //前侧导线
                                {
                                    ExcelHelper.SetCellValue(xlWorkSheet01, j + 216, 4, "=" + conductor.RTS + "*0.95*$D$67/$H$67");
                                }
                            }
                            string query01 = "SELECT Model,Weight FROM hardware_protective WHERE ApplicableWire = @Name AND Type = '防振锤'";//查询导地线对应的防振锤型号和质量
                            var parameters01 = new List<MySqlParameter> { new MySqlParameter("@Name", cellValue) };
                            HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query01, parameters01.ToArray()).ToSingleModel<HardwProtect>();
                            if (hardwareP01 != null)
                            {
                                ExcelHelper.SetCellValue(xlWorkSheet01, j, 10, hardwareP01.Model ?? string.Empty); // 防振锤名称
                                ExcelHelper.SetCellValue(xlWorkSheet01, j, 11, hardwareP01.Weight);//防振锤质量kg
                            }
                            else
                            {
                                ExcelHelper.SetCellValue(xlWorkSheet01, j, 10, "无导线对应的防振锤型号");
                            }

                            if (j == 66 || j == 67)//导线才加装间隔棒
                            {
                                ExcelHelper.SetCellValue(xlWorkSheet01, j, 18, Global.CalPara.DRlen);//将导线过牵引长度写入表4中
                            }
                            else
                            {
                                ExcelHelper.SetCellValue(xlWorkSheet01, j, 18, Global.CalPara.BRlen); //将地线过牵引长度写入表4中
                            }
                            ExcelHelper.SetCellValue(xlWorkSheet01, j, 19, Global.CalPara.Rtemp);//将导地线过牵引温度写入表4中
                            if (j == 66)//后侧导线
                            {
                                if (TW01.WireSpacerNum != 0)//后侧如果有间隔棒
                                {
                                    query01 = "SELECT Wirespacing FROM insulator_string WHERE Model = @Model";//根据绝缘子串1，查询绝缘子串导线分裂间距
                                    parameters01 = new List<MySqlParameter> { new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = TW.WireStr01_Type ?? string.Empty } };
                                    InsulatorString insulatorString = Global.dbSystem.GetDataTable(query01, parameters01.ToArray()).ToSingleModel<InsulatorString>();

                                    double wireSpacingValue = insulatorString?.Wirespacing ?? 0.0;

                                    query01 = @"SELECT Model,Weight 
                                                FROM hardware_protective 
                                                WHERE ApplicableWire = @ApplicableWire 
                                                    AND WireBundle = @WireBundle 
                                                    AND WireSpacing = @WireSpacing 
                                                    AND Type = '导线间隔棒'";//查询导线间隔棒型号和质量

                                    var parameters02 = new List<MySqlParameter>
                                    {
                                        new MySqlParameter("@ApplicableWire", MySqlDbType.VarChar) { Value = wirename ?? string.Empty },
                                        new MySqlParameter("@WireBundle", MySqlDbType.Int32) { Value = TW01.WireBundle }, // 假设WireBundle是整数，根据实际类型调整
                                        new MySqlParameter("@WireSpacing", MySqlDbType.Double) { Value = wireSpacingValue } // 假设Wirespacing是浮点数，根据实际类型调整
                                    };
                                    HardwProtect hardwareP02 = Global.dbSystem.GetDataTable(query01, parameters02.ToArray()).ToSingleModel<HardwProtect>();
                                    if (hardwareP02 != null)
                                    {
                                        ExcelHelper.SetCellValue(xlWorkSheet01, j, 13, hardwareP02.Model ?? string.Empty);//间隔棒名称
                                        ExcelHelper.SetCellValue(xlWorkSheet01, j, 14, hardwareP02.Weight);//间隔棒质量kg
                                    }
                                    else
                                    {
                                        ExcelHelper.SetCellValue(xlWorkSheet01, j, 13, "无导线对应的间隔棒型号");
                                    }
                                }
                            }

                            if (j == 67)//前侧导线
                            {
                                if (TW.WireSpacerNum != 0)//前侧如果有间隔棒
                                {
                                    string DstrModel = "";
                                    if (TW.TowerType == 1)//如果本塔是直线塔
                                    { DstrModel = TW.WireStr01_Type; } //绝缘子串1
                                    else//如果是耐张塔
                                    { DstrModel = TW.WireStr02_Type; }//绝缘子串2
                                    query01 = "SELECT Wirespacing FROM insulator_string WHERE Model = @Model";//根据绝缘子串1，查询绝缘子串导线分裂间距
                                    parameters01 = new List<MySqlParameter> { new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = DstrModel } };
                                    InsulatorString insulatorString = Global.dbSystem.GetDataTable(query01, parameters01.ToArray()).ToSingleModel<InsulatorString>();
                                    double wireSpacingValue = insulatorString?.Wirespacing ?? 0.0;

                                    query01 = @"SELECT Model,Weight 
                                                FROM hardware_protective 
                                                WHERE ApplicableWire = @ApplicableWire 
                                                    AND WireBundle = @WireBundle 
                                                    AND WireSpacing = @WireSpacing 
                                                    AND Type = '导线间隔棒'";//查询导线间隔棒型号和质量

                                    var parameters02 = new List<MySqlParameter>
                                    {
                                        new MySqlParameter("@ApplicableWire", MySqlDbType.VarChar) { Value = wirename ?? string.Empty },
                                        new MySqlParameter("@WireBundle", MySqlDbType.Int32) { Value = TW.WireBundle }, // 假设WireBundle是整数，根据实际类型调整
                                        new MySqlParameter("@WireSpacing", MySqlDbType.Double) { Value = wireSpacingValue } // 假设Wirespacing是浮点数，根据实际类型调整
                                    };

                                    HardwProtect hardwareP02 = Global.dbSystem.GetDataTable(query01, parameters02.ToArray()).ToSingleModel<HardwProtect>();//查询导线间隔棒型号和质量
                                    if (hardwareP02 != null)
                                    {
                                        ExcelHelper.SetCellValue(xlWorkSheet01, j, 13, hardwareP02.Model ?? string.Empty);//间隔棒名称
                                        ExcelHelper.SetCellValue(xlWorkSheet01, j, 14, hardwareP02.Weight);//间隔棒质量kg
                                    }
                                    else
                                    {
                                        ExcelHelper.SetCellValue(xlWorkSheet01, j, 13, "无导线对应的间隔棒型号");
                                    }
                                }
                            }
                        }
                    }

                    int[,] arr0 = new int[3, 1] { { 0 }, { 0 }, { 0 } };
                    int[,] arrTX = new int[3, 1] { { Convert.ToInt16(Txstr.Text) }, { Convert.ToInt16(Txstr.Text) }, { Convert.ToInt16(Txstr.Text) } };
                    int[,] arrXC = new int[3, 1] { { Convert.ToInt16(XcStr.Text) }, { Convert.ToInt16(XcStr.Text) }, { Convert.ToInt16(XcStr.Text) } };
                    //金具串数量、是否需要重锤等参数
                    if (TW.TowerType == 2)//如果本塔是耐张塔
                    {
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 73, 3, 3, 1, arr0);//悬垂串数
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 78, 3, 3, 1, arrTX);//悬垂串数 //上、中、下相每相跳线串数
                        ExcelHelper.SetCellValue(xlWorkSheet01, 80, 20, TxHammerWeight.Text); //下相跳线串重锤片质量，上相和中相的重锤靠excel中的公式
                    }
                    else //如果是直线塔，跳线串数就填写0，悬垂串的重锤要体现出来
                    {
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 73, 3, 3, 1, arrXC);//悬垂串数
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 78, 3, 3, 1, arr0);//跳线串数为0
                        if (TW.XcWeightPlateNum != 0)//如果有悬垂串重锤片的话
                        {
                            string query01 = @"SELECT Weight 
                                                FROM hardware_protective 
                                                WHERE ApplicableWire = @ApplicableWire 
                                                    AND WireBundle = @WireBundle 
                                                    AND Type = '悬垂串用重锤片'";//查询导线对应的悬垂串用重锤片型号和质量

                            var parameters01 = new List<MySqlParameter>
                                    {
                                        new MySqlParameter("@ApplicableWire", MySqlDbType.VarChar) { Value = TW.WireName ?? string.Empty },
                                        new MySqlParameter("@WireBundle", MySqlDbType.Int32) { Value = TW.WireBundle }, // 假设WireBundle是整数，根据实际类型调整
                                    };
                            HardwProtect hardwareProtect01 = Global.dbSystem.GetDataTable(query01, parameters01.ToArray()).ToSingleModel<HardwProtect>();
                            if (hardwareProtect01 != null)
                            { ExcelHelper.SetCellValue(xlWorkSheet01, 75, 20, Convert.ToDouble(hardwareProtect01.Weight.ToString()) * TW.XcWeightPlateNum); }
                            else
                            { ExcelHelper.SetCellValue(xlWorkSheet01, 75, 20, 0); }
                        }
                    }
                    //查询并计算金具串参数
                    for (int j = 73; j <= 83; j++)
                    {
                        object cellValueObj = ExcelHelper.GetCellValue(xlWorkSheet01, j, 4);
                        string cellValue = cellValueObj?.ToString() ?? "";//如果金具串型号列有串型，则开始金具串参数的查询和填写
                        if (cellValue != "")
                        {
                            string strtype = cellValue;
                            double strangle = 0;
                            object angleObj = ExcelHelper.GetCellValue(xlWorkSheet01, j, 5);
                            if (angleObj != null && Convert.ToString(angleObj) != "")//如果夹角不为空，将夹角转化为double型
                            { strangle = Convert.ToDouble(ExcelHelper.GetCellValue(xlWorkSheet01, j, 5)); }
                            object insMaterialObj = ExcelHelper.GetCellValue(xlWorkSheet01, j, 6);
                            string insmaterial = Convert.ToString(insMaterialObj);//绝缘子材料
                            object insTypeObj = ExcelHelper.GetCellValue(xlWorkSheet01, j, 7);
                            string instype = Convert.ToString(insTypeObj); //绝缘子串型
                            object insNumObj = ExcelHelper.GetCellValue(xlWorkSheet01, j, 8);
                            int insnum = Convert.ToInt16(insNumObj);//绝缘子片数
                            object[] strweight = new object[22];
                            strweight = new StrPara().Strweight(strtype, insmaterial, instype, insnum, strangle); //调用方法strweight，这个方法写在模块的StrWeight里
                            object[] strweightFirst11 = new object[11];
                            Array.Copy(strweight, strweightFirst11, 11); // 从原数组复制前11个元素到新数组

                            ExcelHelper.SetRangeValue(xlWorkSheet01, j, 9, 1, 11, strweightFirst11);
                            ExcelHelper.SetRangeNumberFormat(xlWorkSheet01, j, 9, 1, 11, "0.00");
                            ExcelHelper.SetCellValue(xlWorkSheet01, j, 21, strweight[11]); //越过重锤片列，在I列说明这个金具串参数有没有被计算
                        }
                    }

                    //查询并计算前后侧气象条件
                    bool judgementX = false;//用于判断前后侧气象区是否一模一样
                    bool judgementD01 = false;//用于判断后侧导线气象条件weatherLS02是不是已经计算，如果计算了则后侧地线就不用计算直接用
                    bool judgementD02 = false;//用于判断前侧导线气象条件weatherLS01是不是已经计算，如果计算了则前侧地线就不用计算直接用
                    WeatherCondition weatherS01 = new WeatherCondition();
                    WeatherCondition weatherS02 = new WeatherCondition();
                    ResultOfCalTension Tcalculate_1 = new ResultOfCalTension();
                    ResultOfCalTension TgldCalculate_1 = new ResultOfCalTension();
                    double DRlen = Global.CalPara.DRlen;// 导线过牵引长度
                    double BRlen = Global.CalPara.BRlen;// 地线过牵引长度
                    double Rtemp = Global.CalPara.Rtemp;// 导线和地线过牵引温度

                    string[] weathercondname = new string[] { "荷载覆冰", "荷载大风", "最低气温", "安装降温", "V=5m/s", "断线", "稀有覆冰", "舞动", "不均匀冰", "不均匀冰-三跨验冰" };//定义临时二维数组，用于存放10个气象区工况名称
                    int GroundType01 = TW01.TowerType;
                    if (TW01.BWireStr02_Type != "Empty")//后侧塔，只要这个塔挂两种地线串，就默认其地线为耐张形式
                    { GroundType01 = 2; }
                    int GroundType = TW.TowerType;
                    if (TW.BWireStr02_Type != "Empty")//本塔，只要这个塔挂两种地线串，默认其地线为耐张形式
                    { GroundType = 2; }
                    int GroundType02 = TW02.TowerType;
                    if (TW02.BWireStr02_Type != "Empty")//前侧塔，只要这个塔挂两种地线串，默认其地线为耐张形式
                    { GroundType02 = 2; }
                    double[,] weatherLS01 = new double[10, 4];//定义临时二维数组，用于存放10个气象区工况的气温、风速、冰厚（导线冰厚、地线冰厚）参数
                    double[] rareicevalue01 = new double[4];//稀有覆冰工况的4个参数
                    if (TW01.RareIceArea == "是")//稀有覆冰的参数放进来
                    {
                        rareicevalue01[0] = TW01.RareIceArea_Temp;
                        rareicevalue01[1] = TW01.RareIceArea_Wind;
                        rareicevalue01[2] = TW01.RareIceArea_WireIceThickness;
                        rareicevalue01[3] = TW01.RareIceArea_BWireIceThickness;
                    }
                    Insulator strdata01 = new Insulator();//后侧塔前侧绝缘子串参数表
                    Insulator Bstrdata01 = new Insulator();

                    double[,] weatherLS02 = new double[10, 4];//定义临时二维数组，用于存放10个气象区工况的气温、风速、冰厚（导线冰厚、地线冰厚）参数
                    double[] rareicevalue02 = new double[4];//稀有覆冰工况的三个参数
                    if (TW.RareIceArea == "是")
                    {
                        rareicevalue02[0] = TW.RareIceArea_Temp;
                        rareicevalue02[1] = TW.RareIceArea_Wind;
                        rareicevalue02[2] = TW.RareIceArea_WireIceThickness;
                        rareicevalue02[3] = TW.RareIceArea_BWireIceThickness;
                    }
                    Insulator strdata02 = new Insulator();//本塔后侧绝缘子串参数表
                    Insulator Bstrdata02 = new Insulator();

                    //☆1后侧大风弧垂、导线对应气象区、断线张力、覆冰不平衡张力、金具串、单侧垂直档距、水平张力计算
                    if (TW01.WireName != "" && TW01.WireName != "Empty") //只要后侧导线有参数，默认可以进行这些计算
                    {
                        wireCache.TryGetValue(TW01.WireName, out Conductor wirename);//读取已经一次性将所有导地线放在字典里的数据
                        weatherS01 = WeatherCondition.GetWeatherCondition(TW01.WeatherName, wirename.coolvalue, Grh.Text, TW01.WireHjz);//调用WeatherCondition，这个方法写在模块的weatherCondition里
                        Tcalculate_1 = CalFunction.Tcalculate(wirename, weatherS01, TW01.Wirefsafety, TW01.WireEverydayTension, TW01.RulingSpan, weatherS01.calweather[2]);//weatherS.calweather[2]是最大风工况
                        
                        //1、该塔两侧导线最大风工况下平均弧垂按照连续档计算，采用这个塔的水平档距 *$I$45当做代表档距进行计算
                        ExcelHelper.SetCellValue(xlWorkSheet01, 94, 6, "=$F$66*$D$86/2/" + Tcalculate_1.T0 + "*$I$45^2/4");//F列94行

                        //2、调用WeatherReconstruction方法，重新调整数组顺序
                        weatherLS01 = WeatherReconstruction(weatherS01, TW01.RareIceArea, TW01.ThreeDance, TW01.ThreeCrossOver, rareicevalue01);//后侧气象区重构
                        judgementD01 = true;//如果这里完成了weatherLS01的计算，地线就可以直接用weatherLS01了
                        double[,] weatherToxl = TransformWeatherData(weatherLS01);
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 113, 3, 3, 10, weatherToxl);//2、导线对应气象区计算，共计10个工况赋值给excel表
                        ExcelHelper.SetCellValue(xlWorkSheet01, 114, 4, "=ROUND($C$60*($G$66/10)^$C$89,2)");//最大风工况要折算高度

                        //3、断线张力百分比的计算；4、覆冰不平衡张力百分比的计算                
                        ExcelHelper.SetCellValue(xlWorkSheet01, 257, 4, DisconnectTen(TW.TowerType, TW01.WeatherName, TW01.Terrain, TW01.WireBundle));//调用断线张力百分比选择方法
                        ExcelHelper.SetCellValue(xlWorkSheet01, 257, 5, DUnbalancedIceTen(TW.TowerType, TW01.WeatherName, LineType.Text));//调用覆冰不不平衡张力百分比选择方法

                        //5、金具串长度和质量计算
                        string keyA = "";
                        if (TW01.TowerType == 1)//如果后侧塔是直线塔，取该塔后侧导线金具串参与计算
                        {
                            keyA = $"{TW01.WireStr01_Type}_{TW01.WireStr01_insMaterial}_{TW01.WireStr01_insType}_{TW01.WireStr01_insNum}_{TW01.WireStr01_Vangle}";
                        }
                        else//如果后侧塔是耐张塔，取该塔前侧导线金具串参与计算
                        {
                            keyA = $"{TW01.WireStr02_Type}_{TW01.WireStr02_insMaterial}_{TW01.WireStr02_insType}_{TW01.WireStr02_insNum}_{TW01.WireStr02_VAngle}";
                        }
                        strdata01 = WireInsulatorString[keyA];
                        //本塔不管是直线还是耐张都取其后侧导线金具串参与计算
                        string keyB = $"{TW.WireStr01_Type}_{TW.WireStr01_insMaterial}_{TW.WireStr01_insType}_{TW.WireStr01_insNum}_{TW.WireStr01_Vangle}";
                        strdata02 = WireInsulatorString[keyB];

                        //6、张力和单侧垂直档距计算
                        for (int j = 0; j <= 9; j++)
                        {
                            double coolTemp = weatherLS01[j, 0];
                            if (j == 3) //安装降温工况，需要单独处理导线降温值
                            { coolTemp -= wirename.coolvalue; } //后侧导线降温值
                            CalCondition calCondition = new CalCondition(weathercondname[j], coolTemp, weatherLS01[j, 1], weatherLS01[j, 2]);//工况名称、气温、风速、冰厚（没有直接用excel表232行的数据完全是为了避免引用excel数据导致的速度变慢）
                            double HjzX = 10;//荷载覆冰和荷载大风工况折算至中相高度
                            double HjzStr01 = TW01.PracticalH; ;//后侧绝缘子串荷载覆冰和荷载大风工况折算至中相高度
                            double HjzStr02 = TW.PracticalH; ;//前侧绝缘子串荷载覆冰和荷载大风工况折算至中相高度
                            if (j <= 1) //荷载覆冰和荷载大风工况位于第0、第1、两个位置，根据安徽院对规程规范精神的理解，取中相高度
                            {
                                HjzX = TW01.WireHjz + distanceMidToLow;//导线
                                HjzStr01 = TW01.PracticalH + distanceMidToLow;//绝缘子串
                                HjzStr02 = TW.PracticalH + distanceMidToLow;//绝缘子串
                            }
                            if (TW01.TowerType == 1 || TW.TowerType == 1) //如果是非孤立档
                            {
                                Tcalculate_1 = CalFunction.TcalculateHZ(wirename, weatherS01, TW01.Wirefsafety, TW01.WireEverydayTension, TW01.RulingSpan, calCondition, HjzX);//配合荷载覆冰和荷载大风工况的计算，这两个工况需要考虑折算中相高度
                                Te0[j] = Tcalculate_1.T0;//将后侧导线张力放在Te数组的第1行
                            }
                            else
                            {
                                TgldCalculate_1 = CalFunction.TgldCalculateHZ(TW01.Span, TW01.WireHeightDifference, weatherS01, wirename, TW01.WireBundle, TW01.Wirefsafety, TW01.WireEverydayTension, strdata01, strdata02, calCondition, DRlen, Rtemp, HjzX);
                                Te0[j] = TgldCalculate_1.T0;//将后侧导线张力放在Te数组的第1行
                            }
                            double strdataLoad01 = CalFunction.CalStrUnitLoad(strdata01, calCondition, HjzStr01).StrG0 / Global.CalPara.TxG;//后侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg
                            double strdataLoad02 = CalFunction.CalStrUnitLoad(strdata02, calCondition, HjzStr02).StrG0 / Global.CalPara.TxG;//前侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg                              
                            double wireLoad = CalFunction.CalWireUnitLoadHZ(wirename, HjzX, calCondition).g0 / Global.CalPara.TxG;//导线综合荷载，单位从原来的N改为kg

                            LVline0[j] = LV(TW01.TowerType, TW.TowerType, TW01.WireBundle, TW01.Span, TW01.WireHeightDifference, wireLoad, strdata01.len, strdataLoad01, strdata02.len, strdataLoad02, Te0[j])[1];
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 237, 3, 1, 10, Te0);//水平张力
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 107, 3, 1, 10, LVline0);//该塔后侧单侧垂直档距
                    }

                    //☆2前侧大风弧垂、导线对应气象区、断线张力、覆冰不平衡张力、金具串、单侧垂直档距、水平张力计算
                    if (TW.WireName != "" && TW.WireName != "Empty") //只要前侧导线有参数，默认可以进行这些计算
                    {
                        wireCache.TryGetValue(TW.WireName, out Conductor wirename);//读取已经一次性将所有导地线放在字典里的数据
                        weatherS02 = WeatherCondition.GetWeatherCondition(TW.WeatherName, wirename.coolvalue, Grh.Text, TW.WireHjz); //调用WeatherCondition，这个方法写在模块的weatherCondition里
                        if (TW01.WeatherName == "Empty" || TW01.WireName == "Empty")//如果用后侧导线计算弧垂这个工作没有做，本次就需要计算导线最大风工况下弧垂，否则本次就不用做。
                        {
                            Tcalculate_1 = CalFunction.Tcalculate(wirename, weatherS02, TW.Wirefsafety, TW.WireEverydayTension, TW.RulingSpan, weatherS02.calweather[2]);//weatherS.calweather[2]是最大风工况
                            ExcelHelper.SetCellValue(xlWorkSheet01, 94, 6, "=$F$67*$D$86/2/" + Tcalculate_1.T0 + "*$I$45^2/4");// 导线最大风工况下弧垂计算结束--
                        }
                        if (TW01.RareIceArea == TW.RareIceArea && TW01.ThreeDance == TW.ThreeDance && TW01.ThreeCrossOver == TW.ThreeCrossOver && rareicevalue01[0] == rareicevalue02[0] && rareicevalue01[1] == rareicevalue02[1] && rareicevalue01[2] == rareicevalue02[2])
                        { judgementX = true; }//说明后侧算得了weatherLS01，且前后侧气象区一模一样

                        //2、调用WeatherReconstruction方法，重新调整数组顺序
                        if (judgementX == true)//如果气象条件和后侧一样，且后侧有导线（说明后侧气象区计算过了），就沿用后侧的weatherLS，否则就要重构weatherLS，
                        {
                            for (int j = 0; j <= 9; j++)//2、导线对应气象区计算，共计10个工况赋值给excel表
                            {
                                for (int k = 0; k <= 3; k++)//每个工况4个数值
                                { weatherLS02[j, k] = weatherLS01[j, k]; }
                            }
                        }
                        else
                        { weatherLS02 = WeatherReconstruction(weatherS02, TW.RareIceArea, TW.ThreeDance, TW.ThreeCrossOver, rareicevalue02); }//气象区重构
                        judgementD02 = true;//这里完成了weatherLS02的计算，地线就可以直接用weatherLS02了
                        double[,] weatherToxl = TransformWeatherData(weatherLS02);
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 121, 3, 3, 10, weatherToxl);//2、导线对应气象区计算，共计10个工况赋值给excel表
                        ExcelHelper.SetCellValue(xlWorkSheet01, 122, 4, "=ROUND($C$61*($G$67/10)^$C$89,2)");//最大风工况要折算高度


                        //3、断线张力百分比的计算
                        if (TW01.WeatherName != "Empty" && TW01.WeatherName == TW.WeatherName && TW01.WireBundle == TW.WireBundle && TW01.Terrain == TW.Terrain)//如果后侧气象区不为空，且后侧气象区与前侧气象区一样,且后侧分裂数与前侧分裂数一样
                        { ExcelHelper.SetCellValue(xlWorkSheet01, 272, 4, "=D257"); }
                        else//如果后侧没有算、或者前侧和后侧的气象区不一样、或者前侧和后侧的分裂数不一样，那就要再算一次前侧断线张力
                        { ExcelHelper.SetCellValue(xlWorkSheet01, 272, 4, DisconnectTen(TW.TowerType, TW.WeatherName, TW.Terrain, TW.WireBundle)); }//调用断线张力百分比选择方法

                        //4、覆冰不不平衡张力百分比的计算
                        if (TW01.WeatherName != "Empty" && TW01.WeatherName == TW.WeatherName)//如果后侧气象区不为空，且后侧气象区与前侧气象区一样
                        { ExcelHelper.SetCellValue(xlWorkSheet01, 272, 5, "=E257"); }
                        else//如果后侧没有算、或者前侧和后侧的气象区不一样，那就要再算一次
                        {
                            ExcelHelper.SetCellValue(xlWorkSheet01, 272, 5, DUnbalancedIceTen(TW.TowerType, TW.WeatherName, LineType.Text));//调用覆冰不不平衡张力百分比选择方法
                        }
                        //5、金具串长度和质量计算
                        string keyA = "";
                        if (TW.TowerType == 1)//如果本塔是直线塔，取该塔后侧导线金具串参与计算（前侧导线金具串为空）
                        {
                            keyA = $"{TW.WireStr01_Type}_{TW.WireStr01_insMaterial}_{TW.WireStr01_insType}_{TW.WireStr01_insNum}_{TW.WireStr01_Vangle}";
                            //string calcResult = strdata01.CalInsPara(TW.WireStr01_Type, TW.WireStr01_insMaterial, TW.WireStr01_insType, TW.WireStr01_insNum, TW.WireStr01_Vangle); //调用方法strweight，这个方法写在模块的StrWeight里
                        }
                        else//如果本塔是耐张塔，取该塔前导线金具串参与计算
                        {
                            keyA = $"{TW.WireStr02_Type}_{TW.WireStr02_insMaterial}_{TW.WireStr02_insType}_{TW.WireStr02_insNum}_{TW.WireStr02_VAngle}";
                            //string calcResult = strdata01.CalInsPara(TW.WireStr02_Type, TW.WireStr02_insMaterial, TW.WireStr02_insType, TW.WireStr02_insNum, TW.WireStr02_VAngle); //调用方法strweight，这个方法写在模块的StrWeight里
                        }
                        strdata01 = WireInsulatorString[keyA];
                        //前侧塔不管是直线还是耐张都取其后侧导线金具串参与计算
                        string keyB = $"{TW02.WireStr01_Type}_{TW02.WireStr01_insMaterial}_{TW02.WireStr01_insType}_{TW02.WireStr01_insNum}_{TW02.WireStr01_Vangle}";
                        strdata02 = WireInsulatorString[keyB];
                        //strdata02.CalInsPara(TW02.WireStr01_Type, TW02.WireStr01_insMaterial, TW02.WireStr01_insType, TW02.WireStr01_insNum, TW02.WireStr01_Vangle); //调用方法strweight，这个方法写在模块的StrWeight里
                        //6、张力和单侧垂直档距计算
                        for (int j = 0; j <= 9; j++)
                        {
                            double coolTemp = weatherLS02[j, 0];
                            if (j == 3) //安装降温工况，需要单独处理导线降温值
                            { coolTemp -= wirename.coolvalue; } //前侧导线降温值
                            CalCondition calCondition = new CalCondition(weathercondname[j], coolTemp, weatherLS02[j, 1], weatherLS02[j, 2]);//工况名称、气温、风速、冰厚（没有直接用excel表232行的数据完全是为了避免引用excel数据导致的速度变慢）
                            double HjzX = 10;//折算中相高度
                            double HjzStr01 = TW.PracticalH;//后侧绝缘子串折算中相高度
                            double HjzStr02 = TW02.PracticalH;//前侧绝缘子串折算中相高度
                            if (j <= 1) //荷载覆冰和荷载大风工况位于第0,第1两个位置，根据安徽院对规程规范精神的理解，取中相高度
                            {
                                HjzX = TW.WireHjz + distanceMidToLow;
                                HjzStr01 = TW.PracticalH + distanceMidToLow;//绝缘子串
                                HjzStr02 = TW02.PracticalH + distanceMidToLow;//绝缘子串
                            }

                            if (TW.TowerType == 1 && judgementX == true)//如果本塔是直线塔且该塔前后侧气象条件完全一样
                            {
                                Te1[j] = Te0[j]; //5、共计10个工况张力直接copy前侧张力                                          
                            }
                            else
                            {
                                if (TW.TowerType == 1 || TW02.TowerType == 1) //如果前侧是连续档，但前后侧气象条件不完全一样，或者本塔是耐张塔，那就要重新计算导线张力
                                {
                                    Tcalculate_1 = CalFunction.TcalculateHZ(wirename, weatherS02, TW.Wirefsafety, TW.WireEverydayTension, TW.RulingSpan, calCondition, HjzX);//配合荷载覆冰和荷载大风工况的计算，这两个工况需要考虑折算中相高度
                                    Te1[j] = Tcalculate_1.T0;//将前侧导线张力放在Te数组的第2行
                                }
                                else//如果下一基塔也是耐张塔，则说明前侧导线是孤立档，那就需要按照孤立档的方式计算
                                {
                                    TgldCalculate_1 = CalFunction.TgldCalculateHZ(TW.Span, TW.WireHeightDifference, weatherS02, wirename, TW.WireBundle, TW.Wirefsafety, TW.WireEverydayTension, strdata01, strdata02, calCondition, DRlen, Rtemp, HjzX);
                                    Te1[j] = TgldCalculate_1.T0;//将前侧导线张力放在Te数组
                                }
                            }
                            double strdataLoad01 = CalFunction.CalStrUnitLoad(strdata01, calCondition, HjzStr01).StrG0 / Global.CalPara.TxG;//后侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg
                            double strdataLoad02 = CalFunction.CalStrUnitLoad(strdata02, calCondition, HjzStr02).StrG0 / Global.CalPara.TxG;//前侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg
                            double wireWeight_synthetic = CalFunction.CalWireUnitLoadHZ(wirename, HjzX, calCondition).g0 / Global.CalPara.TxG;//导线综合荷载，单位从原来的N改为kg

                            LVline1[j] = LV(TW.TowerType, TW02.TowerType, TW.WireBundle, TW.Span, TW.WireHeightDifference, wireWeight_synthetic, strdata01.len, strdataLoad01, strdata02.len, strdataLoad02, Te1[j])[0];
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 247, 3, 1, 10, Te1);//该塔前侧导线张力
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 108, 3, 1, 10, LVline1);//该塔前侧单侧垂直档距
                    }

                    int BwireAdd5orNot;//计算地线张力时，其覆冰厚度到底是跟导线覆冰厚度一样，还是在导线基础上加5mm。
                    if (Bwire5mm.Text == "是")
                    { BwireAdd5orNot = 3; }
                    else
                    { BwireAdd5orNot = 2; }
                    double wireDisUpLow = towerLoadTower.WiresDisUp_Low ?? 0;    // 最上-最下导线高差
                    double wireDisMidLow = towerLoadTower.WiresDisMid_Low ?? 0;   // 中间-最下导线高差
                    double groundDisUpWire = towerLoadTower.WiresDisGroung_Up ?? 0; // 地线-最上导线高差
                    double TowerHead = Math.Max(wireDisUpLow, wireDisMidLow) + groundDisUpWire;    // 本塔塔头高差，也就是地线到最下层导线挂点的高差
                    double BHjzStr01 = TW01.PracticalH + TowerHead; // 后侧塔地线金具串挂点高度，我没有给前侧塔和后侧塔分别计算塔头高度，实在是太麻烦了，就取本塔塔头高度
                    double BHjzStr = TW.PracticalH + TowerHead;// 本塔地线金具串挂点高度，我没有给前侧塔和后侧塔分别计算塔头高度，实在是太麻烦了，就取本塔塔头高度
                    double BHjzStr02 = TW02.PracticalH + TowerHead; //前侧塔地线金具串挂点高度，我没有给前侧塔和后侧塔分别计算塔头高度，实在是太麻烦了，就取本塔塔头高度

                    //☆3后侧地线对应气象区、大风弧垂、覆冰不平衡张力、水平张力、单侧垂直档距计算，后侧地线断线张力不用计算，因为很明确是100%
                    if (RearGroundWire.Text == "是" && TW01.BWireName != "Empty") //如果后侧地线需要计算，且后侧有地线
                    {
                        wireCache.TryGetValue(TW01.BWireName, out Conductor Bwirename);//读取已经一次性将所有导地线放在字典里的数据
                        weatherS01 = WeatherCondition.GetWeatherCondition(TW01.WeatherName, Bwirename.coolvalue, Grh.Text, TW01.BWireHjz);//调用WeatherCondition，这个方法写在模块的weatherCondition里
                        Tcalculate_1 = CalFunction.Tcalculate(Bwirename, weatherS01, TW01.BWirefsafety, TW01.BWireEverydayTension, TW01.RulingSpan, weatherS01.calweather[2]);//weatherS.calweather[2]是最大风工况
                        ExcelHelper.SetCellValue(xlWorkSheet01, 96, 6, "=$F$68*$D$86/2/" + Tcalculate_1.T0 + "*$I$45^2/4");// 1、地线大风工况下弧垂计算结束
                        ExcelHelper.SetCellValue(xlWorkSheet01, 261, 5, BUnbalancedIceTen(TW.TowerType, TW01.WeatherName, LineType.Text, GroundType));//4、覆冰不不平衡张力百分比的计算

                        if (judgementD01 == false)//这里需要判断后侧导线有没有计算，如果算过了，则沿用导线的weatherLS01，否则需要计算得到weatherLS01
                        {
                            weatherLS01 = WeatherReconstruction(weatherS01, TW01.RareIceArea, TW01.ThreeDance, TW01.ThreeCrossOver, rareicevalue01);//后侧气象区重构
                            double[,] weatherToxl = TransformWeatherData(weatherLS01);
                            ExcelHelper.SetRangeValue(xlWorkSheet01, 113, 3, 3, 10, weatherToxl);//假如后侧导线没有计算，excel里需要强制填写后侧导线气象条件，只有这样才能让地线气象条件得到参数
                            ExcelHelper.SetCellValue(xlWorkSheet01, 114, 4, "=ROUND($C$60*($G$66/10)^$C$89,2)");//最大风工况要折算高度
                        }
                        Func<string, string> safe = (input) =>
                        {
                            return string.IsNullOrWhiteSpace(input) ? "Empty" : input.Trim();
                        };
                        string keyA="";
                        if (GroundType01 == 1)//如果对地线来说是直线塔
                        {
                            keyA = $"{safe(TW01.BWireStr01_Type)}_{safe(TW01.BWireStr01_insMaterial)}_{safe(TW01.BWireStr01_insType)}_{TW01.BWireStr01_insNum}";                           
                        }
                        else//如果对地线来说是耐张塔
                        {
                            keyA = $"{safe(TW01.BWireStr02_Type)}_{safe(TW01.BWireStr02_insMaterial)}_{safe(TW01.BWireStr02_insType)}_{TW01.BWireStr02_insNum}";                           
                        }
                        Bstrdata01 = BWireInsulatorString[keyA];
                        string keyB = $"{safe(TW.BWireStr01_Type)}_{safe(TW.BWireStr01_insMaterial)}_{safe(TW.BWireStr01_insType)}_{TW.BWireStr01_insNum}";
                        Bstrdata02 = BWireInsulatorString[keyB];
                        //5、地线张力和垂直档距计算
                        for (int j = 0; j <= 9; j++)//共计10个工况需要计算，开始计算后侧地线
                        {
                            double BcoolTemp = weatherLS01[j, 0];//温度
                            if (j == 3) //安装降温工况，需要单独处理导线降温值
                            { BcoolTemp -= Bwirename.coolvalue; } //后侧地线降温值
                            CalCondition calCondition = new CalCondition(weathercondname[j], BcoolTemp, weatherLS01[j, 1], weatherLS01[j, BwireAdd5orNot]);//工况名称、气温、风速、冰厚（没有直接用excel表232行的数据完全是为了避免引用excel数据导致的速度变慢）
                            double BHjzX = 10;
                            if (j <= 1) //荷载覆冰和荷载大风工况位于第0,第1两个位置，根据安徽院对规程规范精神的理解，地线的荷载覆冰和荷载大风工况的计算取地线平均高度
                            { BHjzX = TW01.BWireHjz; }

                            if (GroundType01 == 1 || GroundType == 1) //如果是非孤立档则需要进行连续档的张力计算
                            {
                                Tcalculate_1 = CalFunction.TcalculateHZ(Bwirename, weatherS01, TW01.BWirefsafety, TW01.BWireEverydayTension, TW01.RulingSpan, calCondition, BHjzX);//配合荷载覆冰和荷载大风工况的计算，这两个工况需要考虑地线平均高度处的张力，其余按照10m基准高度计算
                                Te2[j] = Tcalculate_1.T0;//将后侧导线张力放在Te数组的第3行
                            }
                            else//否则，则说明是孤立档
                            {
                                TgldCalculate_1 = CalFunction.TgldCalculateHZ(TW01.Span, TW01.BWireHeightDifference, weatherS01, Bwirename, TW01.BWireBundle, TW01.BWirefsafety, TW01.BWireEverydayTension, Bstrdata01, Bstrdata02, calCondition, BRlen, Rtemp, BHjzX);
                                Te2[j] = TgldCalculate_1.T0;//将后侧地线张力放在Te数组的第3行
                            }
                            double BstrdataLoad01 = CalFunction.CalStrUnitLoad(Bstrdata01, calCondition, BHjzStr01).StrG0 / Global.CalPara.TxG;//后侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg
                            double BstrdataLoad02 = CalFunction.CalStrUnitLoad(Bstrdata02, calCondition, BHjzStr).StrG0 / Global.CalPara.TxG;//前侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg
                            double BwireWeight_synthetic = CalFunction.CalWireUnitLoadHZ(Bwirename, BHjzX, calCondition).g0 / Global.CalPara.TxG;//地线综合荷载，单位从原来的N改为kg

                            LVline2[j] = LV(GroundType01, GroundType, TW01.BWireBundle, TW01.Span, TW01.BWireHeightDifference, BwireWeight_synthetic, Bstrdata01.len, BstrdataLoad01, Bstrdata02.len, BstrdataLoad02, Te2[j])[1];
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 239, 3, 1, 10, Te2);//该塔后侧地线水平张力
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 109, 3, 1, 10, LVline2);//该塔后侧单侧垂直档距
                    }

                    //☆4前侧地线对应气象区、大风弧垂、覆冰不平衡张力、水平张力、单侧垂直档距张力计算
                    if (FrontGroundWire.Text == "是" && TW.BWireName != "Empty") //如果前侧地线需要计算，且前侧有地线
                    {
                        wireCache.TryGetValue(TW.BWireName, out Conductor Bwirename);//读取已经一次性将所有导地线放在字典里的数据
                        weatherS02 = WeatherCondition.GetWeatherCondition(TW.WeatherName, Bwirename.coolvalue, Grh.Text, TW.BWireHjz);//调用WeatherCondition，这个方法写在模块的weatherCondition里
                        if (RearGroundWire.Text == "否" || TW01.WeatherName == "Empty" || TW01.BWireName == "Empty")//如果后侧地线大风工况弧垂计算这个工作没有做，本次就需要计算地线最大风工况下弧垂
                        {
                            Tcalculate_1 = CalFunction.Tcalculate(Bwirename, weatherS02, TW.BWirefsafety, TW.BWireEverydayTension, TW.RulingSpan, weatherS02.calweather[2]);//weatherS.calweather[2]是最大风工况
                            ExcelHelper.SetCellValue(xlWorkSheet01, 96, 6, "=$F$69*$D$86/2/" + Tcalculate_1.T0 + "*$I$45^2/4");// 地线大风工况下弧垂计算结束--
                        }
                        //4、覆冰不不平衡张力百分比的计算
                        if (TW01.WeatherName != "Empty" && TW01.WeatherName == TW.WeatherName)//如果后侧气象区不为空，且后侧气象区与前侧气象区一样
                        {
                            ExcelHelper.SetCellValue(xlWorkSheet01, 276, 5, "=E261");
                        }
                        else//如果后侧没有算、或者前侧和后侧的气象区不一样，那就要再算一次
                        {
                            ExcelHelper.SetCellValue(xlWorkSheet01, 276, 5, BUnbalancedIceTen(TW.TowerType, TW.WeatherName, LineType.Text, GroundType));//调用覆冰不不平衡张力百分比选择方法
                        }
                        if (judgementD02 == false)//这里需要判断前侧导线有没有计算，如果算过了，则沿用导线的weatherLS02，否则需要计算得到weatherLS02
                        {
                            weatherLS02 = WeatherReconstruction(weatherS02, TW.RareIceArea, TW.ThreeDance, TW.ThreeCrossOver, rareicevalue02);
                            double[,] weatherToxl = TransformWeatherData(weatherLS02);
                            ExcelHelper.SetRangeValue(xlWorkSheet01, 121, 3, 3, 10, weatherToxl);//假如前侧导线没有计算，excel里需要强制填写前侧导线气象条件，只有这样才能让地线气象条件得到参数
                            ExcelHelper.SetCellValue(xlWorkSheet01, 122, 4, "=ROUND($C$61*($G$67/10)^$C$89,2)");//最大风工况要折算高度
                        }
                        Func<string, string> safe = (input) =>
                        {
                            return string.IsNullOrWhiteSpace(input) ? "Empty" : input.Trim();
                        };
                        string keyA = "";
                        if (GroundType == 1)//如果本塔对地线来说是直线塔
                        {
                            keyA = $"{safe(TW.BWireStr01_Type)}_{safe(TW.BWireStr01_insMaterial)}_{safe(TW.BWireStr01_insType)}_{TW.BWireStr01_insNum}";
                            //Bstrdata01.CalInsPara(TW.BWireStr01_Type, TW.BWireStr01_insMaterial, TW.BWireStr01_insType, TW.BWireStr01_insNum); //调用方法strweight，这个方法写在模块的StrWeight里
                        }
                        else//如果对地线来说是耐张塔
                        {
                            keyA = $"{safe(TW.BWireStr02_Type)}_{safe(TW.BWireStr02_insMaterial)}_{safe(TW.BWireStr02_insType)}_{TW.BWireStr02_insNum}"; 
                        }
                        Bstrdata01 = BWireInsulatorString[keyA];
                        //3、需要提供导线耐张绝缘子串的参数，以下行是本耐张塔后侧导线耐张绝缘子串参数计算
                        string keyB = $"{safe(TW02.BWireStr01_Type)}_{safe(TW02.BWireStr01_insMaterial)}_{safe(TW02.BWireStr01_insType)}_{TW02.BWireStr01_insNum}";
                        Bstrdata02 = BWireInsulatorString[keyB];                       

                        //5、地线张力和垂直档距计算
                        for (int j = 0; j <= 9; j++)
                        {
                            double BcoolTemp = weatherLS02[j, 0];
                            if (j == 3) //安装降温工况，需要单独处理导线降温值
                            { BcoolTemp -= Bwirename.coolvalue; } //前侧导线降温值
                            CalCondition calCondition = new CalCondition(weathercondname[j], BcoolTemp, weatherLS02[j, 1], weatherLS02[j, BwireAdd5orNot]);//工况名称、气温、风速、冰厚（没有直接用excel表232行的数据完全是为了避免引用excel数据导致的速度变慢）
                            double BHjzX = 10;
                            if (j <= 1) //荷载覆冰和荷载大风工况位于第0,第1两个位置，根据安徽院对规程规范精神的理解，地线的荷载覆冰和荷载大风工况的计算取地线平均高度
                            { BHjzX = TW.BWireHjz; }//按说地线的金具串挂点比地线平均挂点还要高一点，但是代码写起来太麻烦，对垂直档距计算影响又不大，所以直接用了地线平均高度

                            if (GroundType == 1 && judgementX == true)//如果本塔是直线塔且该塔前后侧气象条件完全一样，本塔都是直线塔了说明后侧地线张力百分之百算过了
                            {
                                Te3[j] = Te2[j];//将前侧导线张力放在Te数组的第3行
                            }
                            else
                            {
                                if (GroundType == 1 || GroundType02 == 1) //如果前侧地线是连续档，虽然本塔是直线塔但前后侧气象条件不完全一样，或者本塔是耐张塔，那就要重新计算导线张力
                                {
                                    Tcalculate_1 = CalFunction.TcalculateHZ(Bwirename, weatherS02, TW.BWirefsafety, TW.BWireEverydayTension, TW.RulingSpan, calCondition, BHjzX);//配合荷载覆冰和荷载大风工况的计算，这两个工况需要考虑地线平均高度处的张力，其余按照10m基准高度计算
                                    Te3[j] = Tcalculate_1.T0;//将前侧地线张力放在Te数组的第2行
                                }
                                else//如果前侧导线是孤立档，那就需要按照孤立档的方式计算
                                {
                                    TgldCalculate_1 = CalFunction.TgldCalculateHZ(TW.Span, TW.BWireHeightDifference, weatherS02, Bwirename, TW.BWireBundle, TW.BWirefsafety, TW.BWireEverydayTension, Bstrdata01, Bstrdata02, calCondition, BRlen, Rtemp, BHjzX);
                                    Te3[j] = TgldCalculate_1.T0;//将前侧地线张力放在Te3数组
                                }
                            }
                            double BstrdataLoad01 = CalFunction.CalStrUnitLoad(Bstrdata01, calCondition, BHjzStr).StrG0 / Global.CalPara.TxG;//后侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg
                            double BstrdataLoad02 = CalFunction.CalStrUnitLoad(Bstrdata02, calCondition, BHjzStr02).StrG0 / Global.CalPara.TxG;//前侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg
                            double BwireWeight_synthetic = CalFunction.CalWireUnitLoadHZ(Bwirename, BHjzX, calCondition).g0 / Global.CalPara.TxG;//地线综合荷载，单位从原来的N改为kg

                            LVline3[j] = LV(GroundType, GroundType01, TW.BWireBundle, TW.Span, TW.BWireHeightDifference, BwireWeight_synthetic, Bstrdata01.len, BstrdataLoad01, Bstrdata02.len, BstrdataLoad02, Te3[j])[0];
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 249, 3, 1, 10, Te3);//该塔前侧地线水平张力
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 110, 3, 1, 10, LVline3);//该塔前侧地线单侧垂直档距
                    }

                    // 1连接本地数据库towerload_unbalancedata表,填写后侧纵向不平衡张力参数
                    string queryB = "SELECT * FROM towerload_unbalancedata WHERE TowerDesignNumber = ?";
                    OleDbParameter[] parameters_B1 = new OleDbParameter[]
                    {
                        new OleDbParameter
                        {
                            OleDbType =OleDbType.VarChar,// 可选：指定参数类型（增强稳定性，推荐加）                                
                            Value = TW.TowerDesignNumber ?? string.Empty// 核心：只需要赋值，Access按顺序匹配，加空值处理，避免null异常
                        }
                    };
                    OleDbParameter[] parameters_B2 = new OleDbParameter[]//必须再写一次，因为这个代码是一次性的，不能复用
                    {
                        new OleDbParameter
                        {
                            OleDbType =OleDbType.VarChar,// 可选：指定参数类型（增强稳定性，推荐加）                                
                            Value = TW.TowerDesignNumber ?? string.Empty// 核心：只需要赋值，Access按顺序匹配，加空值处理，避免null异常
                        }
                    };
                    object[] UnbalWire_B = IceUnbance_Wire(queryB, TW.WireBundle, parameters_B1);
                    ExcelHelper.SetRangeValue(xlWorkSheet01, 260, 5, 1, 3, UnbalWire_B);

                    object[] UnbalBWire_B = IceUnbance_BWire(queryB, 1, parameters_B2);
                    ExcelHelper.SetRangeValue(xlWorkSheet01, 264, 5, 1, 3, UnbalBWire_B);

                    // 2连接本地数据库towerload_unbalancedata表,填写前侧纵向不平衡张力参数
                    //根据2026年4月25日郑治祥、柴盛丛、鲍松、连文翰、耀中我们几人视频会商定，前侧暂时不单独填写内容，就让他等于后侧的值即可
                    //string queryF = "SELECT * FROM towerload_unbalancedata WHERE TowerDesignNumber = ?";
                    //OleDbParameter[] parameters_F1 = new OleDbParameter[]
                    //{
                    //    new OleDbParameter
                    //    {
                    //        OleDbType =OleDbType.VarChar,// 可选：指定参数类型（增强稳定性，推荐加）                                
                    //        Value = TW.TowerDesignNumber ?? string.Empty// 核心：只需要赋值，Access按顺序匹配，加空值处理，避免null异常
                    //    }
                    //};
                    //OleDbParameter[] parameters_F2 = new OleDbParameter[]//必须再写一次，因为这个代码是一次性的，不能复用
                    //{
                    //    new OleDbParameter
                    //    {
                    //        OleDbType =OleDbType.VarChar,// 可选：指定参数类型（增强稳定性，推荐加）                                
                    //        Value = TW.TowerDesignNumber ?? string.Empty// 核心：只需要赋值，Access按顺序匹配，加空值处理，避免null异常
                    //    }
                    //};
                    //object[] UnbalWire_F = IceUnbance_Wire(queryF, TW.WireBundle, parameters_F1);                     
                    //ExcelHelper.SetRangeValue(xlWorkSheet01, 275, 5, 1, 3, UnbalWire_F);// 前侧导线纵向不平衡张力参数实际计算值

                    //object[] UnbalBWire_F = IceUnbance_BWire(queryF, 1, parameters_F2);
                    //ExcelHelper.SetRangeValue(xlWorkSheet01, 279, 5, 1, 3, UnbalBWire_F);// 前侧地线纵向不平衡张力参数实际计算值

                    // 荷载结果表相关内容，杆塔模块、杆塔编号、杆塔模块类别、杆塔类型、呼高m、规划水平档距m、规划垂直档距m、中下导线距m、上下导线距m、地线支架高m、下导线相数、中导线相数、上导线相数、地线根数、该塔的转角度数
                    object[] data1 = { towerLoadTower.WiresDisMid_Low, towerLoadTower.WiresDisUp_Low, towerLoadTower.WiresDisGroung_Up, towerLoadTower.PhaseLowWire, towerLoadTower.PhaseMidWire, towerLoadTower.PhaseUpWire, towerLoadTower.GroungWire };
                    ExcelHelper.SetCellValue(xlWorkSheet01, 303, 1, towerLoadTower.TowerModule);
                    ExcelHelper.SetRangeValue(xlWorkSheet01, 303, 8, 1, 7, data1);

                    // 将荷载结果表无用的行删除
                    if (Convert.ToString(DG_ProjData.Rows[i].Cells[1].Value) == "1")//如果是直线塔，直接把所有跳线的行都删掉
                    {
                        ExcelHelper.DeleteRows(xlWorkSheet01, "337:348");//删除第337行到第348行
                    }
                    else//如果是耐张塔，需要处理跳线所在行
                    {
                        object insNumObj = ExcelHelper.GetCellValue(xlWorkSheet01, 303, 11);
                        var cellValue = insNumObj == null ? "" : Convert.ToString(insNumObj);

                        switch (cellValue) //处理下相跳线
                        {
                            case "2":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "347:348");
                                break;
                            case "1":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "346:348");
                                break;
                            case "3":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "348:348");
                                break;
                        }
                        insNumObj = ExcelHelper.GetCellValue(xlWorkSheet01, 303, 12);
                        cellValue = insNumObj == null ? "" : Convert.ToString(insNumObj);
                        if (string.IsNullOrEmpty(cellValue) || cellValue == "0")
                        {
                            ExcelHelper.DeleteRows(xlWorkSheet01, "341:344");
                        }// 替换为实际需删除的行                                    
                        else
                        {
                            switch (cellValue)//处理中相跳线
                            {
                                case "2":
                                    ExcelHelper.DeleteRows(xlWorkSheet01, "343:344");
                                    break;
                                case "1":
                                    ExcelHelper.DeleteRows(xlWorkSheet01, "342:344");
                                    break;
                                case "3":
                                    ExcelHelper.DeleteRows(xlWorkSheet01, "344:344");
                                    break;
                            }
                        }
                        insNumObj = ExcelHelper.GetCellValue(xlWorkSheet01, 303, 13);
                        cellValue = insNumObj == null ? "" : Convert.ToString(insNumObj);
                        if (string.IsNullOrEmpty(cellValue) || cellValue == "0")
                        {
                            ExcelHelper.DeleteRows(xlWorkSheet01, "337:340");
                        } // 替换为实际需删除的行                                    
                        else
                        {
                            switch (cellValue) //处理上相跳线
                            {
                                case "2":
                                    ExcelHelper.DeleteRows(xlWorkSheet01, "339:340");
                                    break;
                                case "1":
                                    ExcelHelper.DeleteRows(xlWorkSheet01, "338:340");
                                    break;
                                case "3":
                                    ExcelHelper.DeleteRows(xlWorkSheet01, "340:340");
                                    break;
                            }
                        }
                    }
                    object txNum = ExcelHelper.GetCellValue(xlWorkSheet01, 303, 11);
                    var cell = txNum == null ? "" : Convert.ToString(txNum);
                    switch (cell) //处理下相
                    {
                        case "2":
                            ExcelHelper.DeleteRows(xlWorkSheet01, "333:336");
                            break;
                        case "1":
                            ExcelHelper.DeleteRows(xlWorkSheet01, "331:336");
                            break;
                        case "3":
                            ExcelHelper.DeleteRows(xlWorkSheet01, "335:336");
                            break;
                    }

                    txNum = ExcelHelper.GetCellValue(xlWorkSheet01, 303, 12);
                    cell = txNum == null ? "" : Convert.ToString(txNum);
                    if (string.IsNullOrEmpty(cell) || cell == "0")
                    {
                        ExcelHelper.DeleteRows(xlWorkSheet01, "321:328");
                    } // 替换为实际需删除的行                                
                    else
                    {
                        switch (cell) //处理中相
                        {
                            case "2":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "325:328");
                                break;
                            case "1":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "323:328");
                                break;
                            case "3":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "327:328");
                                break;
                        }
                    }
                    txNum = ExcelHelper.GetCellValue(xlWorkSheet01, 303, 13);
                    cell = txNum == null ? "" : Convert.ToString(txNum);
                    if (string.IsNullOrEmpty(cell) || cell == "0")
                    {
                        ExcelHelper.DeleteRows(xlWorkSheet01, "313:320");
                    } // 替换为实际需删除的行                                
                    else
                    {
                        switch (cell)//处理上相
                        {
                            case "2":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "317:320");
                                break;
                            case "1":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "315:320");
                                break;
                            case "3":
                                ExcelHelper.DeleteRows(xlWorkSheet01, "319:320");
                                break;
                        }
                    }
                    txNum = ExcelHelper.GetCellValue(xlWorkSheet01, 303, 14);
                    cell = txNum == null ? "" : Convert.ToString(txNum);

                    if (string.IsNullOrEmpty(cell) || cell == "0")
                    {
                        ExcelHelper.DeleteRows(xlWorkSheet01, "309:312");
                    } // 替换为实际需删除的行
                    if (cell == "0")
                    {
                        ExcelHelper.DeleteRows(xlWorkSheet01, "311:312");
                    }

                }
                Program.UpdateLoginCount("全线路荷载计算");//开了多少次荷载
                progressForm.UpdateProgress(100);//进度条启动更新
                System.Threading.Thread.Sleep(100); // 模拟耗时操作
                progressForm.Close();

                if (judjement_TowerDesignModel == false)//这个布尔型变量用于判断录入到本地数据库中的杆塔数据，里面是不是有这个塔型
                { MessageBox.Show($"完成荷载计算，部分塔型没有录入参数信息，具体见 工程数据 红色行，请补充塔型参数后再重新计算"); }
                else
                { MessageBox.Show("完成荷载计算，请查阅文件夹。"); }
                xlWorkBook.Save();
                string excelFilePath = Path.Combine(selectedPath, newFixedFileName);

                // 1. 先关闭并释放所有Excel COM对象（关键：释放文件句柄）
                if (xlWorkBook != null)
                {
                    try { xlWorkBook.Close(false); } catch { }
                    ExcelHelper.ReleaseObject(xlWorkBook);
                }
                if (xlApp != null)
                {
                    try { xlApp.Quit(); } catch { }
                    ExcelHelper.ReleaseObject(xlApp);
                }

                // 2. 按“子→父”顺序释放所有工作表对象
                ExcelHelper.ReleaseObject(xlWorkSheet02);
                ExcelHelper.ReleaseObject(xlWorkSheet01);
                ExcelHelper.ReleaseObject(xlWorkSheet);

                // 3. 置空变量 + 强制GC回收COM对象
                xlWorkSheet02 = null;
                xlWorkSheet01 = null;
                xlWorkSheet = null;
                xlWorkBook = null;
                xlApp = null;

                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
                try
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(excelFilePath)// 直接打开Excel文件（系统会用默认的Excel程序打开）
                    {
                        UseShellExecute = true // 必须设置为true才能正确打开文件
                    });
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"打开Excel文件失败：{ex.Message}\n请手动前往文件夹查看：{selectedPath}");// 打开文件失败时的友好提示
                    System.Diagnostics.Process.Start("explorer.exe", selectedPath);// 兜底方案：如果打开文件失败，还是打开文件夹
                }
            }
            catch (Exception ex)
            {
                // 友好的异常提示
                MessageBox.Show($"处理失败：{ex.Message}\n{ex.StackTrace}", "程序异常", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                // 兜底：防止意外情况下未释放的COM对象
                if (xlApp != null) { try { xlApp.DisplayAlerts = true; } catch { } }

                if (xlWorkBook != null)
                {
                    try { xlWorkBook.Close(false); } catch { }
                    ExcelHelper.ReleaseObject(xlWorkBook);
                }
                if (xlApp != null)
                {
                    try { xlApp.Quit(); } catch { }
                    ExcelHelper.ReleaseObject(xlApp);
                }

                ExcelHelper.ReleaseObject(xlWorkSheet02);
                ExcelHelper.ReleaseObject(xlWorkSheet01);
                ExcelHelper.ReleaseObject(xlWorkSheet);

                xlWorkSheet02 = null;
                xlWorkSheet01 = null;
                xlWorkSheet = null;
                xlWorkBook = null;
                xlApp = null;

                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }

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
        private double GetSafeDouble(DataGridViewCell cell)
        {
            if (cell == null || cell.Value == null)
                return 0.0;

            if (double.TryParse(cell.Value.ToString().Trim(), out double result))
                return result;

            return 0.0;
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
        private void winddeflection_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckProjData();
            if (isDataValid)//如果有错误，则要退出
            {
                return;
            }
            //如果有红色的行，就退出。
            foreach (DataGridViewColumn column in DG_ProjData.Columns)
            {
                if (column.HeaderCell.Style.BackColor == Color.Red)
                {
                    MessageBox.Show("红色表头列有错误：" + column.HeaderText + "请修改并检查工程数据表后再重新进行荷载计算。");
                    return;
                }
            }
            if (DG_ProjData.Rows.Count < 3)//1判断数据表里到底有几行数据，如果ProjData有三行或三行以上数据才能开始计算，否则就要退出
            {
                MessageBox.Show($"至少导入连续的三个塔才能进行计算，请重新导入数据。");
                return;
            }
            if (DG_TowerData.Rows.Count == 0)
            {
                MessageBox.Show($"杆塔数据为空，请导入杆塔数据后再进行计算。");
                return;
            }
            int StarttowerNum = 0;
            for (int i = 1; i <= DG_ProjData.Rows.Count - 1; i++)//2判断起始塔号和终止他号谁先谁后，如果终止塔号在起始塔号前面，就要提示并退出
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
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerData, "towerload_towerdata", Global.LocalConnectionString);//接下来要在本地数据库中查询杆塔数据，所以这里需将杆塔数据导入到本地数据库中
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_Unbalance, "towerload_unbalancedata", Global.LocalConnectionString);
            // 3 弹出文件夹选择对话框，先下载到本地一个excel模板，写入基本的工程参数.接下来的批量计算均以这个模板为基础，修改、复制、另存
            FolderBrowserDialog folderDialog = new FolderBrowserDialog();
            folderDialog.Description = $"请选择或新建保存杆塔间隙计算文件的文件夹";
            folderDialog.ShowNewFolderButton = true; // 允许显示新建文件夹按钮
            string selectedPath = "";
            if (folderDialog.ShowDialog() != DialogResult.OK)// 如果点取消，确保后续代码不执行
            { return; }
            selectedPath = folderDialog.SelectedPath;
            string fileNameSource = "MB_安徽院杆塔批量风偏计算模板.xlsx";//模板名称
            string newFixedFileName = $"{Global.Config.ProInf.ProjNum}安徽院风偏计算_{DateTime.Now.ToString("yyyyMMdd.HHmmss")}.xlsx";
            string outputPath = Path.Combine(selectedPath, newFixedFileName);

            ProgressBarForm progressForm1 = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。                                                                 
            progressForm1.Show();
            progressForm1.Text = "开始处理表格模板，请稍等……";

            string fileCreateTime;
            // 1. 从数据库查询文件数据（核心：数据库操作与文件下载分离）
            byte[] fileData = GetFileDataFromDb("files_mb", fileNameSource, out fileCreateTime);
            if (fileData == null)
            {
                MessageBox.Show($"云端数据库中没有找到名为“{fileNameSource}”的模板文件，请联系管理员");
                return;
            }
            File.WriteAllBytes(outputPath, fileData);// 2. 下载文件（将数据库二进制数据写入本地文件）

            Excel.Application xlApp = null;
            xlApp = new Excel.Application();
            if (xlApp == null)
            {
                MessageBox.Show($"无法启动Excel，可能没有安装Excel或者安装不正确。");
                return;
            }
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheetX = null;
            Excel.Worksheet xlWorkSheet02 = null;
            Excel.Worksheet xlWorkSheet03 = null;
            Excel.Worksheet xlWorkSheet04 = null;
            object misValue = System.Reflection.Missing.Value;
            bool keepExcelOpen = false; // ✅ 声明在try外面，默认false（异常时默认关闭Excel）
            try
            {
                CacheHelper.InsulatorStringCache = DataGridViewHelper.LoadAllInsulatorStringCache();
                CacheHelper.InsulatorXCache = DataGridViewHelper.LoadAllInsulatorXCache();

                xlWorkBook = xlApp.Workbooks.Open(outputPath);//打开这个excel表格，
                string xlName = NewVersion.Checked ? "杆塔间隙2020年版" : "杆塔间隙2010年版";
                xlWorkSheetX = xlWorkBook.Sheets[xlName];
                xlWorkSheet02 = xlWorkBook.Sheets["工程数据"];
                xlWorkSheet03 = xlWorkBook.Sheets["风偏汇总"];
                xlWorkSheet04 = xlWorkBook.Sheets["导地线参数"];

                //打开这个excel表格，开始写入基本的工程参数
                ExcelHelper.SetCellValue(xlWorkSheetX, 4, 4, Global.Config.ProInf.ProjName); //工程名称
                ExcelHelper.SetCellValue(xlWorkSheetX, 7, 4, Global.Config.ProInf.ProjNum); //工程号
                ExcelHelper.SetCellValue(xlWorkSheetX, 10, 5, ProjVoltage.Text); //电压等级
                ExcelHelper.SetCellValue(xlWorkSheetX, 28, 5, Global.Username);//计算人
                ExcelHelper.SetCellValue(xlWorkSheetX, 16, 4, NewVersion.Checked ? "DLT 5582-2020《架空输电线路电气设计规范》" : "GB 50545-2010《110kV~750kV架空输电线路设计规范》等");
                ExcelHelper.SetCellValue(xlWorkSheetX, 43, 3, Convert.ToInt16(ProjPhase.Text)); //相数
                ExcelHelper.SetCellValue(xlWorkSheetX, 61, 1, TyphoonArea.Text); //是否处于沿海受台风影响地区
                ExcelHelper.SetCellValue(xlWorkSheetX, 61, 4, Global.CalPara.TxG);
                ExcelHelper.SetCellValue(xlWorkSheetX, 61, 5, Grh.Text); //重力加速度
                ExcelHelper.SetCellValue(xlWorkSheet03, 1, 1, Global.Config.ProInf.ProjNum + "__" + Global.Config.ProInf.ProjName + "杆塔信息"); //工程号+工程名称+基本信息

                //1将导线参数导入到导线参数表中
                Dictionary<string, Conductor> wireCache = new Dictionary<string, Conductor>();// 1. 创建导地线缓存字典
                // 2. 分别获取 导线、地线 数据
                List<(string name, object[] data)> wireList = DataGridViewHelper.GetConductorParamList(DG_ProjData, 19, wireCache, "导线");
                // 3. 写入 Excel（你原来的逻辑，完全自由）
                int rowIndex = 2;
                foreach (var item in wireList)// 写入导线
                {
                    ExcelHelper.SetCellValue(xlWorkSheet04, rowIndex, 1, item.name);
                    ExcelHelper.SetRangeValue(xlWorkSheet04, rowIndex, 2, 1, 10, item.data);
                    rowIndex++;
                }

                //2将工程数据导入到地线参数表中
                object[,] Projd = DataGridViewHelper.PutOutArr(DG_ProjData, DG_ProjData.Columns.Count);
                ExcelHelper.SetRangeValue(xlWorkSheet02, 1, 1, Projd.GetLength(0), Projd.GetLength(1), Projd);

                string[] headerArray = TowerDataHead.ToArray();
                string TowerTypeStr = "";
                bool judjement_TowerDesignModel = true;//这个布尔型变量用于判断录入到本地数据库中的杆塔数据，里面是不是有这个塔型

                progressForm1.Close();
                ProgressBarForm progressForm = new ProgressBarForm();//对进度条重新实例化，如没这一句则重复操作时会报错。    
                progressForm.Show();

                ////3.将导线金具串一次性完成不同绝缘子串的统计
                //Dictionary<string, Insulator> WireInsulatorString = new Dictionary<string, Insulator>();
                //// 第一步：遍历全表，收集所有唯一的导线金具串（5个参数）
                //for (int i = 0; i < DG_ProjData.Rows.Count; i++)
                //{
                //    var row = DG_ProjData.Rows[i];
                //    if (row.IsNewRow) continue;

                //    // 后侧 BWireStr02
                //    string type2 = GetSafeStr(row.Cells["WireStr02_Type"]);
                //    string mat2 = GetSafeStr(row.Cells["WireStr02_insMaterial"]);
                //    string model2 = GetSafeStr(row.Cells["WireStr02_insType"]);
                //    int num2 = GetSafeInt(row.Cells["WireStr02_insNum"]);
                //    double vangle2 = GetSafeDouble(row.Cells["WireStr02_Vangle"]); // ⭐️ double 角度

                //    // 前侧 BWireStr01
                //    string type1 = GetSafeStr(row.Cells["WireStr01_Type"]);
                //    string mat1 = GetSafeStr(row.Cells["WireStr01_insMaterial"]);
                //    string model1 = GetSafeStr(row.Cells["WireStr01_insType"]);
                //    int num1 = GetSafeInt(row.Cells["WireStr01_insNum"]);
                //    double vangle1 = GetSafeDouble(row.Cells["WireStr01_Vangle"]); // ⭐️ double 角度

                //    // 生成 KEY：5个参数（type_mat_model_num_vangle）
                //    string key2 = $"{type2}_{mat2}_{model2}_{num2}_{vangle2}";
                //    string key1 = $"{type1}_{mat1}_{model1}_{num1}_{vangle1}";

                //    // 加入缓存
                //    AddToInsulatorCache(WireInsulatorString, key2);
                //    AddToInsulatorCache(WireInsulatorString, key1);
                //}

                //// 第二步：一次性计算所有导线金具串
                //foreach (var kvp in WireInsulatorString)
                //{
                //    string key = kvp.Key;
                //    var parts = key.Split('_');

                //    // 必须 5 个参数才解析
                //    if (parts.Length >= 5)
                //    {
                //        string type = parts[0];
                //        string mat = parts[1];
                //        string model = parts[2];
                //        string numStr = parts[3];
                //        string vangleStr = parts[4]; // ⭐️ 第5个参数

                //        // 数字转换
                //        int.TryParse(numStr, out int num);
                //        double.TryParse(vangleStr, out double vangle); // ⭐️ 转 double

                //        // 调用 5 参数 CalInsPara
                //        kvp.Value.CalInsPara(type, mat, model, num, vangle);
                //    }
                //}


                for (int i = StarttowerNum; i <= EndtowerNum; i++)
                {
                    int progress = 100 * (i + 1 - StarttowerNum) / (EndtowerNum - StarttowerNum + 1);
                    progressForm.Text = "完成间隙计算：第" + (i - StarttowerNum) + "本/合计" + (EndtowerNum - StarttowerNum + 1) + "本";
                    progressForm.UpdateProgress(progress);//进度条启动更新
                    System.Threading.Thread.Sleep(100); // 模拟耗时操作

                    object TWDesignNum = DG_ProjData.Rows[i].Cells[0].Value;
                    string TWNum = TWDesignNum == null || TWDesignNum == DBNull.Value
                        ? ""
                        : TWDesignNum.ToString().Trim(); // 去除空格，避免"   "被误认为有效数据

                    if (string.IsNullOrEmpty(TWNum))
                    {
                        MessageBox.Show("存在杆塔编号为空情况，已标注红色，请先录入数据再进行计算！");
                        DG_ProjData.Rows[i].Cells[0].Style.ForeColor = Color.Red;
                        break;
                    }
                    //4.1做个判断，如果塔型中写的是1，则是直线塔，如果塔型中写的是2，则是耐张塔，放在变量TowerType内，开荷载后作为荷载表的文件名的一部分使用
                    object judTowerType = DG_ProjData.Rows[i].Cells[1].Value;
                    object judSTR = "";//同时判断这个串是不是找不到串型或者不是"I型悬垂串、I型跳线串，则执行下一次循环。                        
                    ExcelHelper.SetCellValue(xlWorkSheet03, i - StarttowerNum + 4, 1, DG_ProjData.Rows[i].Cells[0].Value);

                    if (Convert.ToInt16(judTowerType) == 1)
                    {
                        TowerTypeStr = "_直线塔";
                        judSTR = DG_ProjData.Rows[i].Cells[24].Value;//程序启动前对数据进行检查，已经确保这里绝缘子必须有内容
                        CacheHelper.InsulatorStringCache.TryGetValue(judSTR?.ToString() ?? string.Empty, out InsulatorString insStr);//使用缓存字典
                        //这里不需要判断有没有这个串型，因为在程序开始阶段检查的时候已经做了检查，保证程序能运行到这里必然是有串型且在数据库中能够找到
                        if (insStr.Type != "I型悬垂串")
                        {
                            DG_ProjData.Rows[i].Cells[24].Style.BackColor = Color.Red;//只能是I型悬垂串或I型跳线串                                
                            ExcelHelper.SetCellValue(xlWorkSheet03, i - StarttowerNum + 4, 22, "悬垂串型不对，只能是I型悬垂串");//这里是在汇总表里填写备注，就是22列V列
                            continue;
                        }
                    }
                    else
                    {
                        TowerTypeStr = "_耐张塔";
                        judSTR = DG_ProjData.Rows[i].Cells[47].Value;

                        if (judSTR != null && judSTR != DBNull.Value && !string.IsNullOrWhiteSpace(Convert.ToString(judSTR)))//跳线不见得一定会有，所以这里要进行如果不为空的判断
                        {
                            CacheHelper.InsulatorStringCache.TryGetValue(judSTR?.ToString() ?? string.Empty, out InsulatorString insStr);//使用缓存字典
                            //这里不需要判断有没有这个串型，因为在程序开始阶段检查的时候已经做了检查，保证程序能运行到这里必然是有串型且在数据库中能够找到
                            if (insStr.Type != "I型悬垂串" && insStr.Type != "I型跳线串")
                            {
                                DG_ProjData.Rows[i].Cells[47].Style.BackColor = Color.Red;//只能是I型悬垂串或I型跳线串
                                ExcelHelper.SetCellValue(xlWorkSheet03, i - StarttowerNum + 4, 22, "跳线串型不对，只能是I型悬垂串或I型跳线串 ");//这里是在汇总表里填写备注，就是22列V列
                                continue;
                            }
                        }
                        //这里没有else，因为跳线串为空，是可以的。
                    }

                    string newTableName = $"{TWDesignNum}_{Convert.ToString(DG_ProjData.Rows[i].Cells[2].Value)}_{TowerTypeStr}";
                    newTableName = newTableName.Replace("/", "").Replace("\\", "").Replace("?", "").Replace("*", "").Replace("[", "").Replace("]", "").Replace(":", "").Replace("|", "").Replace("\"", "");
                    if (newTableName.Length > 31)
                    {
                        newTableName = newTableName.Substring(0, 31);
                    }
                    xlWorkSheetX.Copy(After: xlWorkBook.Sheets[xlWorkBook.Sheets.Count]);//在后方复制一个表                                    
                    Excel.Worksheet xlWorkSheet01 = (Excel.Worksheet)xlWorkBook.Sheets[xlWorkBook.Sheets.Count]; // 获取刚复制出的新工作表（通过 Sheets 集合的最后一个元素获取）
                    xlWorkSheet01.Name = newTableName;// 2. 重命名新工作表

                    //4.2提取具体塔型，以便在本地数据库towerload_towerdata中找到有没有录入这个塔                
                    string TowerDesignModel = DG_ProjData.Rows[i].Cells[2].Value.ToString();//指的是杆塔具体型号
                    string queryTW = "SELECT * FROM towerLoad_towerdata WHERE TowerDesignModel = ?";//注意从Access数据库中查询用问号
                    OleDbParameter[] parametersTW = new OleDbParameter[]
                    {
                        new OleDbParameter
                        {
                            OleDbType =OleDbType.VarChar,// 可选：指定参数类型（增强稳定性，推荐加）                                
                            Value = TowerDesignModel ?? string.Empty// 核心：只需要赋值，Access按顺序匹配，加空值处理，避免null异常
                        }
                    };
                    // 3. 执行参数化查询（传递参数数组，而非null）
                    TowerLoadTower towerLoadTower = Global.dbProject.GetDataTable(queryTW, parametersTW).ToSingleModel<TowerLoadTower>();
                    if (towerLoadTower == null)
                    {
                        judjement_TowerDesignModel = false;//部分塔型没有，最后完成计算时做个提醒
                        DG_ProjData.Rows[i].Cells[2].Style.ForeColor = Color.Red;
                        continue;
                    }
                    judjement_TowerDesignModel = true;
                    ExcelHelper.SetCellValue(xlWorkSheet01, 33, 4, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));//加入生成表格的时间
                    ExcelHelper.SetCellValue(xlWorkSheet01, 33, 8, fileCreateTime + "上传版本");//版本
                    ExcelHelper.SetCellValue(xlWorkSheet01, 37, 3, TWDesignNum);

                    object[,] TWArray = new object[3, 61];
                    for (int j = 0; j <= 60; j++)// 填写"工程数据"表相关内容，输出查询结果
                    {
                        TWArray[0, j] = DG_ProjData.Rows[i - 1].Cells[j].Value?.ToString(); // 对应第2行
                        TWArray[1, j] = DG_ProjData.Rows[i].Cells[j].Value?.ToString();     // 对应第3行
                        TWArray[2, j] = DG_ProjData.Rows[i + 1].Cells[j].Value?.ToString(); // 对应第4行
                    }
                    TowerLoadProj TW01 = new TowerLoadProj();//后侧塔的工程参数
                    TowerLoadProj TW = new TowerLoadProj();//本塔的工程参数
                    TowerLoadProj TW02 = new TowerLoadProj();//前侧塔的工程参数
                    var towers = new[] { TW01, TW, TW02 };

                    // 获取TowerLoadProj的所有公共属性（按声明顺序）
                    var properties = typeof(TowerLoadProj).GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance).OrderBy(p => p.MetadataToken).ToList(); // 按声明顺序排列
                    // 转换辅助方法（同上，处理null和类型转换）
                    for (int row = 0; row < 3; row++)
                    {
                        var tower = towers[row];
                        for (int col = 0; col < properties.Count && col < 61; col++)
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
                    object[] Arrtower;
                    if (TW.TowerType == 1)//直线塔录入悬垂串
                    {
                        Arrtower = new object[] { TW.TowerDesignNumber, TW.TowerType, TW.TowerDesignModel, TW.PracticalH, TW.LineAngle, TW.WireStr01_Type, TW.WireStr01_insMaterial, TW.WireStr01_insType, TW.WireStr01_insNum };
                    }
                    else////耐张塔录入跳线串
                    {
                        Arrtower = new object[] { TW.TowerDesignNumber, TW.TowerType, TW.TowerDesignModel, TW.PracticalH, TW.LineAngle, TW.TxStr_Type, TW.TxStr_insMaterial, TW.TxStr_insType, TW.TxStr_insNum };
                    }
                    ExcelHelper.SetRangeValue(xlWorkSheet03, i - StarttowerNum + 4, 1, 1, 9, Arrtower);
                    // 填写"杆塔荷载"单元格相关内容，输出查询结果
                    int wire_arm_layer = 1;//导线横担层数
                    if (towerLoadTower.PhaseMidWire.HasValue && towerLoadTower.PhaseMidWire != 0)//有中相
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 46, 3, towerLoadTower.WiresDisMid_Low); //中下导线距m
                        wire_arm_layer = 2;//说明有两层横担
                    }
                    if (towerLoadTower.PhaseUpWire.HasValue && towerLoadTower.PhaseUpWire != 0)//有上相
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 45, 3, towerLoadTower.WiresDisUp_Low); //上下导线距m
                        wire_arm_layer++;//导线横担层数再加1层
                    }
                    ExcelHelper.SetCellValue(xlWorkSheet01, 44, 3, wire_arm_layer);//最终确定导线横担层数，填写到表里

                    wireCache.TryGetValue(TW01.WireName, out Conductor conductor);//读取已经一次性将所有导地线放在字典里的数据
                    //程序开始时已经判断了导线必须是数据库中能查到的，所以这里就不需要判断数据库有没有了
                    ExcelHelper.SetCellValue(xlWorkSheet01, 41, 7, conductor.diameter);//直径
                    ExcelHelper.SetCellValue(xlWorkSheet01, 42, 7, conductor.weight);//单位质量

                    string query01 = "SELECT Model, Weight FROM hardware_protective WHERE ApplicableWire = @ApplicableWire AND Type = '防振锤'";
                    var parameters01 = new List<MySqlParameter>{new MySqlParameter("@ApplicableWire", TW01.WireName.ToString())};
                    HardwProtect hardwareP01 = Global.dbSystem.GetDataTable(query01, parameters01.ToArray()).ToSingleModel<HardwProtect>();
                    if (hardwareP01 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 44, 7, hardwareP01.Model.ToString());//防振锤型号
                        ExcelHelper.SetCellValue(xlWorkSheet01, 45, 7, hardwareP01.Weight.ToString());//防振锤质量kg
                    }
                    else
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 44, 8, "无对应的防振锤型号");
                    }

                    string hardwareType = TW.TowerType == 1 ? "导线间隔棒" : "跳线间隔棒";

                    // 第一个查询：根据绝缘子串1查询导线分裂间距（参数化改造）使用全局缓存，不再查库
                    CacheHelper.InsulatorStringCache.TryGetValue(TW.WireStr01_Type?.ToString() ?? string.Empty, out InsulatorString insulatorString);

                    // 处理insulatorString为空的边界情况（避免空引用异常）
                    double wireSpacing = insulatorString?.Wirespacing ?? 0.0;
                    // 第二个查询：查询间隔棒型号和质量（全参数化改造）
                    string queryHardware = @"SELECT Model,Weight FROM hardware_protective WHERE ApplicableWire = @ApplicableWire 
                        AND WireBundle = @WireBundle 
                        AND WireSpacing = @WireSpacing 
                        AND Type = @Type";
                    var paramHardware = new List<MySqlParameter>
                    {
                        new MySqlParameter("@ApplicableWire", MySqlDbType.VarChar){Value = TW01.WireName?.ToString() ?? string.Empty},
                        new MySqlParameter("@WireBundle", MySqlDbType.Int32){Value = TW01.WireBundle},
                        new MySqlParameter("@WireSpacing", MySqlDbType.Double){Value = wireSpacing},
                        new MySqlParameter("@Type", MySqlDbType.VarChar){Value = hardwareType}
                    };
                    HardwProtect hardwareP02 = Global.dbSystem.GetDataTable(queryHardware, paramHardware.ToArray()).ToSingleModel<HardwProtect>();

                    if (hardwareP02 != null)
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 47, 7, hardwareP02.Model.ToString());//间隔棒型号
                        ExcelHelper.SetCellValue(xlWorkSheet01, 48, 7, hardwareP02.Weight);//间隔棒质量kg
                    }
                    else
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 47, 8, "无对应的间隔棒型号");
                    }

                    //金具串数量、是否需要重锤等参数
                    string strtype;
                    object[] strweight = new object[22];

                    if (TW.TowerType == 2)//如果本塔是耐张塔
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 49, 7, SpacerUpDown1.Value);//跳线间隔棒数量                                
                        ExcelHelper.SetCellValue(xlWorkSheet01, 56, 2, Convert.ToInt16(Txstr.Text));//跳线串数
                        ExcelHelper.SetCellValue(xlWorkSheet01, 58, 3, TxTension1.Value);//单根跳线张力
                        ExcelHelper.SetCellValue(xlWorkSheet01, 58, 4, TxHammerWeight.Text); //跳线串重锤片质量


                        strtype = TW.TxStr_Type?.ToString() ?? "";
                        if (!string.IsNullOrEmpty(strtype))//如果金具串型号列有串型，则开始金具串参数的查询和填写
                            strweight = new StrPara().Strweight(strtype, TW.TxStr_insMaterial, TW.TxStr_insType, TW.TxStr_insNum);
                        object[] TxstrData = new object[]
                        {
                            strweight[15],  // 56,7 → 硬跳支撑管型号
                            strweight[16],  // 56,8 → 硬跳支撑管质量(kg)
                            strweight[17], // 56,9 → 硬跳支撑管长度(m)
                            strweight[18],  // 56,10 → 硬跳支撑管受风面积(m2)
                            strweight[11],  // 56,11 → 在o列说明一下这个金具串参数有没有被计算
                        };
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 58, 5, 1, TxstrData.Length, TxstrData);
                        ExcelHelper.SetRangeNumberFormat(xlWorkSheet01, 58, 5, 1, TxstrData.Length, "0.0");
                    }
                    else //如果是直线塔，悬垂串的重锤要体现出来
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet01, 56, 2, Convert.ToInt16(XcStr.Text));//悬垂串数                   
                        if (TW.XcWeightPlateNum != 0)//如果有悬垂串重锤片的话
                        {
                            query01 = @"SELECT Weight FROM hardware_protective WHERE ApplicableWire = @ApplicableWire AND WireBundle = @WireBundle AND Type = '悬垂串用重锤片'";//查询导地线对应的悬垂串用重锤片型号和质量
                            parameters01 = new List<MySqlParameter>
                            {
                                new MySqlParameter("@ApplicableWire", MySqlDbType.VarChar){Value = TW.WireName?.ToString() ?? string.Empty},
                                new MySqlParameter("@WireBundle", MySqlDbType.Int32){Value = TW.WireBundle}
                            };
                            HardwProtect hardwareProtect03 = Global.dbSystem.GetDataTable(query01, parameters01.ToArray()).ToSingleModel<HardwProtect>();
                            if (hardwareProtect03 != null)
                            {
                                ExcelHelper.SetCellValue(xlWorkSheet01, 58, 4, hardwareProtect03.Weight * TW.XcWeightPlateNum);
                            }
                            else
                            {
                                ExcelHelper.SetCellValue(xlWorkSheet01, 58, 4, 0);
                            }
                        }
                        strtype = TW.WireStr01_Type?.ToString() ?? "";
                        if (!string.IsNullOrEmpty(strtype))//如果金具串型号列有串型，则开始金具串参数的查询和填写
                            strweight = new StrPara().Strweight(strtype, TW.WireStr01_insMaterial, TW.WireStr01_insType, TW.WireStr01_insNum);
                    }

                    object[] strWeightData = new object[]
                    {
                        strweight[5],  // 56,7 → 总质量
                        strweight[7],  // 56,8 → 总长度
                        strweight[10], // 56,9 → 总受风面积
                        strweight[4],  // 56,10 → 金具质量（kg）
                        strweight[2],  // 56,11 → 单片绝缘子质量（kg）
                        strweight[6],  // 56,12 → 金具长度(m)
                        strweight[3],  // 56,13 → 单片绝缘子长度(m)
                        strweight[9],  // 56,14 → 金具受风面积（m2/片）
                        strweight[13]  // 56,15 → 单片绝缘子受风面积（m2/片）
                    };
                    ExcelHelper.SetRangeValue(xlWorkSheet01, 56, 7, 1, strWeightData.Length, strWeightData);
                    ExcelHelper.SetRangeNumberFormat(xlWorkSheet01, 56, 7, 1, strWeightData.Length, "0.0");

                    WeatherCondition weatherS01 = new WeatherCondition();//查询并计算气象条件
                    ResultOfCalTension Tcalculate_1 = new ResultOfCalTension();
                    string[] weathercondname = new string[] { "风偏计算最大风", "操作过电压", "外过电压有风", "平均气温" };//定义临时二维数组，用于存放10个气象区工况名称
                    double[,] weatherLS01 = new double[4, 3];//定义临时二维数组，用于存放4个气象区工况的气温、风速、冰厚参数

                    Insulator strdata01 = new Insulator();//后侧塔前侧绝缘子串参数表
                    Insulator strdata = new Insulator();//本塔后侧绝缘子串参数表
                    Insulator strdata02 = new Insulator();//前侧塔后侧绝缘子串参数表

                    //☆1后侧大风弧垂、导线对应气象区、金具串、单侧垂直档距、水平张力计算
                    if (TW.TowerType == 1) //只要是直线塔，默认可以进行这些计算
                    {
                        weatherS01 = WeatherCondition.GetWeatherCondition(TW01.WeatherName, conductor.coolvalue, Grh.Text, TW01.WireHjz);//调用WeatherCondition，这个方法写在模块的weatherCondition里
                        Tcalculate_1 = CalFunction.Tcalculate(conductor, weatherS01, TW01.Wirefsafety, TW01.WireEverydayTension, TW01.RulingSpan, weatherS01.calweather[2]);//weatherS.calweather[2]是最大风工况
                        ExcelHelper.SetCellValue(xlWorkSheet01, 64, 5, "=$G$42*$D$61/2/" + Tcalculate_1.T0 + "*$C$48^2/4");

                        weatherLS01[0, 0] = weatherS01.calweather[2].Temperature;//大风工况是第2个
                        weatherLS01[0, 1] = weatherS01.calweather[2].WindSpeed;
                        weatherLS01[0, 2] = weatherS01.calweather[2].IceValue;

                        weatherLS01[1, 0] = weatherS01.calweather[8].Temperature;//操作过电压是第8个
                        weatherLS01[1, 1] = weatherS01.calweather[8].WindSpeed;
                        weatherLS01[1, 2] = weatherS01.calweather[8].IceValue;

                        weatherLS01[2, 0] = weatherS01.calweather[7].Temperature;//外过电压有风是第7个
                        weatherLS01[2, 1] = weatherS01.calweather[7].WindSpeed;
                        weatherLS01[2, 2] = weatherS01.calweather[7].IceValue;

                        weatherLS01[3, 0] = weatherS01.calweather[1].Temperature;//平均温工况是第1个
                        weatherLS01[3, 1] = weatherS01.calweather[1].WindSpeed;
                        weatherLS01[3, 2] = weatherS01.calweather[1].IceValue;

                        double[,] weatherToxl = new double[3, 4];
                        for (int k = 0; k < 4; k++)// 遍历原数组的行（转置后成为新数组的列）
                        {
                            for (int j = 0; j < 3; j++)// 遍历原数组的列（转置后成为新数组的行）
                            {
                                weatherToxl[j, k] = weatherLS01[k, j];
                            }
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 68, 3, 3, 4, weatherToxl);//2、导线对应气象区计算，共计4个工况赋值给excel表
                        ExcelHelper.SetCellValue(xlWorkSheet01, 69, 3, "=ROUND($G$38*($G$43/10)^$C$62,2)");//最大风工况要折算高度
       
                        //5、金具串长度和质量计算
                        if (TW01.TowerType == 1)//如果后侧塔是直线塔，取该塔后侧导线金具串参与计算
                        {
                            strdata01.CalInsPara(TW01.WireStr01_Type,TW01.WireStr01_insMaterial,TW01.WireStr01_insType,TW01.WireStr01_insNum,                       TW01.WireStr01_Vangle);
                        }
                        else//如果后侧塔是耐张塔，取该塔前侧导线金具串参与计算
                        {
                            strdata01.CalInsPara(TW01.WireStr02_Type,TW01.WireStr02_insMaterial,TW01.WireStr02_insType,TW01.WireStr02_insNum, TW01.WireStr02_VAngle);
                        }
                        // 本塔肯定是直线，取其后侧导线金具串参与计算
                        strdata.CalInsPara(TW.WireStr01_Type,TW.WireStr01_insMaterial,TW.WireStr01_insType,TW.WireStr01_insNum,TW.WireStr01_Vangle);

                        // 前侧塔不管是直线还是耐张都取其后侧导线金具串参与计算
                        strdata02.CalInsPara(TW02.WireStr01_Type, TW02.WireStr01_insMaterial,TW02.WireStr01_insType,TW02.WireStr01_insNum, TW02.WireStr01_Vangle);
                        double[] Te0 = new double[4];//定义二维数字，用于存放下相导线张力
                        double[] TeMid = new double[4];//定义二维数字，用于存放中相导线张力
                        double[] TeUp = new double[4];//定义二维数字，用于存放上相导线张力

                        double[] RearLVline = new double[4];//定义二维数字，用于存放后侧导线垂直档距对应的线长
                        double[] RearLHline = new double[4];//定义二维数字，用于存放后侧导线水平档距对应的线长
                        double[] FrontLVline = new double[4];//定义二维数字，用于存放前侧导线垂直档距对应的线长
                        double[] FrontLHline = new double[4];//定义二维数字，用于存放前侧导线水平档距对应的线长

                        double wiresDisMid_Low = ToDoubleSafe(towerLoadTower.WiresDisMid_Low);
                        double wiresDisUp_Low = ToDoubleSafe(towerLoadTower.WiresDisUp_Low);
                        for (int j = 0; j <= 3; j++)//肯定是非孤立档，共计4个工况，张力计算和单侧垂直档距计算
                        {
                            CalCondition calCondition = new CalCondition(weathercondname[j], weatherLS01[j, 0], weatherLS01[j, 1], weatherLS01[j, 2]);//工况名称、气温、风速、冰厚（没有直接用excel表232行的数据完全是为了避免引用excel数据导致的速度变慢）

                            double HjzX = TW01.WireHjz;
                            Tcalculate_1 = CalFunction.TcalculateHZ(conductor, weatherS01, TW01.Wirefsafety, TW01.WireEverydayTension, TW01.RulingSpan, calCondition, HjzX);//考虑向上折算高度
                            Te0[j] = Tcalculate_1.T0;//下相导线张力放在Te数组的第1行
                            if (towerLoadTower.PhaseMidWire.HasValue && towerLoadTower.PhaseMidWire != 0)//有中相
                            {
                                HjzX = TW01.WireHjz + wiresDisMid_Low;
                                Tcalculate_1 = CalFunction.TcalculateHZ(conductor, weatherS01, TW01.Wirefsafety, TW01.WireEverydayTension, TW01.RulingSpan, calCondition, HjzX);//考虑向上折算高度
                                TeMid[j] = Tcalculate_1.T0;//中相导线张力放在Te数组的第1行
                            }
                            if (towerLoadTower.PhaseUpWire.HasValue && towerLoadTower.PhaseUpWire != 0)//有上相
                            {
                                HjzX = TW01.WireHjz + wiresDisUp_Low;
                                Tcalculate_1 = CalFunction.TcalculateHZ(conductor, weatherS01, TW01.Wirefsafety, TW01.WireEverydayTension, TW01.RulingSpan, calCondition, HjzX);//考虑向上折算高度
                                TeUp[j] = Tcalculate_1.T0;//上相导线张力放在Te数组的第1行
                            }
                            double strdataLoad01 = CalFunction.CalStrUnitLoad(strdata01, calCondition, TW01.PracticalH).StrG0 / Global.CalPara.TxG;//后侧绝缘子串考虑风影响后的综合荷载，单位从原来的N改为kg
                            double strdataLoad = CalFunction.CalStrUnitLoad(strdata, calCondition, TW.PracticalH).StrG0 / Global.CalPara.TxG;//本塔绝缘子串考虑风影响后的综合荷载，单位从原来的N改为kg
                            double strdataLoad02 = CalFunction.CalStrUnitLoad(strdata02, calCondition, TW02.PracticalH).StrG0 / Global.CalPara.TxG;//前侧绝缘子串考虑风影响后的综合荷载，单位从原来的N改为kg
                            double wireLoad = CalFunction.CalWireUnitLoadHZ(conductor, HjzX, calCondition).g0 / Global.CalPara.TxG;//导线综合荷载，单位从原来的N改为kg
                            double[] rearLVResult = LV(TW01.TowerType, TW.TowerType, TW01.WireBundle, TW01.Span, TW01.WireHeightDifference, wireLoad, strdata01.len, strdataLoad01, strdata.len, strdataLoad, Te0[j]);
                            RearLVline[j] = rearLVResult[1];//后侧档前侧垂直档距对应线长
                            RearLHline[j] = (rearLVResult[0] + rearLVResult[1]) / 2;//后侧档线长的一半

                            double[] frontLVResult = LV(TW.TowerType, TW02.TowerType, TW.WireBundle, TW.Span, TW.WireHeightDifference, wireLoad, strdata.len, strdataLoad, strdata02.len, strdataLoad02, Te0[j]);
                            FrontLVline[j] = frontLVResult[0];//前侧档后侧垂直档距对应线长
                            FrontLHline[j] = (frontLVResult[0] + frontLVResult[1]) / 2;//前侧档线长的一半
                        }
                        if (towerLoadTower.PhaseUpWire.HasValue && towerLoadTower.PhaseUpWire != 0)//有中相
                        { ExcelHelper.SetRangeValue(xlWorkSheet01, 74, 3, 1, 4, TeUp); }//水平张力                            
                        if (towerLoadTower.PhaseMidWire.HasValue && towerLoadTower.PhaseMidWire != 0)//有中相
                        { ExcelHelper.SetRangeValue(xlWorkSheet01, 75, 3, 1, 4, TeMid); }//水平张力

                        ExcelHelper.SetRangeValue(xlWorkSheet01, 76, 3, 1, 4, Te0);//水平张力
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 106, 3, 1, 4, RearLVline);//该塔后侧单侧垂直档距对应线长                            
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 107, 3, 1, 4, FrontLVline);//该塔前侧单侧垂直档距对应线长
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 109, 3, 1, 4, RearLHline);//该塔后侧单侧水平档距对应线长
                        ExcelHelper.SetRangeValue(xlWorkSheet01, 110, 3, 1, 4, FrontLHline);//该塔前侧单侧水平档距对应线长
                    }
                    object[] ARRUP01 = new object[]
                    {
                        ExcelHelper.GetCellValue(xlWorkSheet01, 156, 3),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 156, 4),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 156, 5),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 156, 6)
                    };
                    ExcelHelper.SetRangeValue(xlWorkSheet03, i - StarttowerNum + 4, 10, 1, 4, ARRUP01);//

                    object[] ARRUP02 = new object[]
                    {
                        ExcelHelper.GetCellValue(xlWorkSheet01, 157, 3),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 157, 4),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 157, 5),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 157, 6)
                    };
                    ExcelHelper.SetRangeValue(xlWorkSheet03, i - StarttowerNum + 4, 14, 1, 4, ARRUP02);//

                    object[] ARRUP03 = new object[]
                    {
                        ExcelHelper.GetCellValue(xlWorkSheet01, 158, 3),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 158, 4),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 158, 5),
                        ExcelHelper.GetCellValue(xlWorkSheet01, 158, 6)
                    };
                    ExcelHelper.SetRangeValue(xlWorkSheet03, i - StarttowerNum + 4, 18, 1, 4, ARRUP03);//
                    ExcelHelper.SetCellValue(xlWorkSheet03, i - StarttowerNum + 4, 22, NewVersion.Checked ? "DLT 5582-2020《架空输电线路电气设计规范》" : "GB 50545-2010《110kV~750kV架空输电线路设计规范》等");

                }
                Program.UpdateLoginCount("全线路风偏计算");//开了多少次风偏计算
                progressForm.UpdateProgress(100);//进度条启动更新
                System.Threading.Thread.Sleep(100); // 模拟耗时操作
                progressForm.Close();
                if (judjement_TowerDesignModel == false)//这个布尔型变量用于判断录入到本地数据库中的杆塔数据，里面是不是有这个塔型
                { MessageBox.Show($"完成间隙计算，部分塔型没有录入参数信息，具体见 工程数据 红色行，请补充塔型参数后再重新计算"); }
                else
                { MessageBox.Show("完成间隙计算，请查阅文件夹。"); }
                xlWorkBook.Save();
                string excelFilePath = Path.Combine(selectedPath, newFixedFileName);

                if (xlWorkBook != null)
                {
                    try { xlWorkBook.Close(false); } catch { }
                    ExcelHelper.ReleaseObject(xlWorkBook);
                }
                if (xlApp != null)
                {
                    try { xlApp.Quit(); } catch { }
                    ExcelHelper.ReleaseObject(xlApp);
                }

                // 2. 按“子→父”顺序释放所有工作表对象
                ExcelHelper.ReleaseObject(xlWorkSheet03);
                ExcelHelper.ReleaseObject(xlWorkSheet02);
                ExcelHelper.ReleaseObject(xlWorkSheetX);

                // 3. 置空变量 + 强制GC回收COM对象
                xlWorkSheet03 = null;
                xlWorkSheet02 = null;
                xlWorkSheetX = null;
                xlWorkBook = null;
                xlApp = null;

                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
                try// 直接打开Excel文件（系统会用默认的Excel程序打开）
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(excelFilePath) { UseShellExecute = true }); // 必须设置为true才能正确打开文件
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"打开Excel文件失败：{ex.Message}\n请手动前往文件夹查看：{selectedPath}");// 打开文件失败时的友好提示                        
                    System.Diagnostics.Process.Start("explorer.exe", selectedPath);// 兜底方案：如果打开文件失败，还是打开文件夹
                }
            }
            catch (Exception ex)
            {
                // 友好的异常提示
                MessageBox.Show($"处理失败：{ex.Message}\n{ex.StackTrace}", "程序异常", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                // 兜底：防止意外情况下未释放的COM对象
                if (xlApp != null) { try { xlApp.DisplayAlerts = true; } catch { } }

                if (xlWorkBook != null)
                {
                    try { xlWorkBook.Close(false); } catch { }
                    ExcelHelper.ReleaseObject(xlWorkBook);
                }
                if (xlApp != null)
                {
                    try { xlApp.Quit(); } catch { }
                    ExcelHelper.ReleaseObject(xlApp);
                }
                ExcelHelper.ReleaseObject(xlWorkSheet03);
                ExcelHelper.ReleaseObject(xlWorkSheet02);
                ExcelHelper.ReleaseObject(xlWorkSheetX);

                xlWorkSheet03 = null;
                xlWorkSheet02 = null;
                xlWorkSheetX = null;
                xlWorkBook = null;
                xlApp = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();

            }

        }
        public static double ToDoubleSafe(object value)
        {
            // 处理null或空字符串
            if (value == null || string.IsNullOrWhiteSpace(value.ToString()))
            {
                return 0.0;
            }

            // 尝试转换，失败则返回0
            if (double.TryParse(value.ToString(), out double result))
            {
                return result;
            }
            return 0.0;
        }

        // 子方法1：仅负责从数据库查询文件二进制数据（无嵌套，专注数据库操作）
        private byte[] GetFileDataFromDb(string filesName, string fileNameSource, out string createTime)
        {
            // 必须先为 out 参数赋一个初始值
            createTime = null;
            string query = $"SELECT * FROM `{filesName}` WHERE file_name = '{fileNameSource}'";

            string connStr = Global.SQLConnectionString + ";Connect Timeout=120;Command Timeout=120;";
            using (MySqlConnection connection = new MySqlConnection(connStr))
            {
                using (MySqlCommand command = new MySqlCommand(query, connection))
                {
                    connection.Open();
                    using (MySqlDataReader dr = command.ExecuteReader())
                    {
                        if (dr.Read())
                        {
                            // 将“创建时间”的值赋给 out 参数
                            createTime = dr["upload_date"]?.ToString();

                            // 返回主要的 byte[] 数据
                            return (byte[])dr["binary_data"];
                        }
                    }
                }
            }
            return null; // 未找到文件时返回 null
        }

        private void 操作流程ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "操作流程";
            string lblProcess =
                $"1.需向界面中【工程数据】表导入“工程数据”，格式为“.xls”“.xlsx”或“.xlsm”，其中需有名为“工程数据”的工作表，且表头行必须与界面中【工程数据】表头行完全一致。" +
                $"\r\n" +
                $"\r\n2.“工程数据”文件可在菜单上【第1步 生成工程数据表】用含有“本工程杆塔明细表”的excel生成，生成后请注意部分列需手动补充数据。" +
                $"\r\n" +
                $"\r\n3.如无“本工程杆塔明细表”，可在【第2步 导入工程数据】下拉菜单导出(或右键导出)界面中的“工程数据”，手动填写后再导入。" +
                $"\r\n" +
                $"\r\n4.“工程数据”导入成功后程序会自动检查数据格式，表头行变绿则该列无格式错误(但不代表内容没有错误)；表头行变红则该列有错误；表头行不变色则说明未检查该列。" +
                $"\r\n" +
                $"\r\n5.【第3步 导入杆塔数据】，注意“上下导线距”是上相和下相的垂直距离，不是上相和中相的垂直距离！" +
                $"\r\n" +
                $"\r\n6.荷载计算时，如有中重冰区，需考虑纵向不平衡张力时，请在专业计算软件中完成计算后，【第4步 导入纵向不平衡张力】按照【纵向不平衡张力】表的格式导入。" +
                $"\r\n" +
                $"\r\n7.耐张塔跳线串风偏计算时，需填写界面上的【跳线间隔棒】和【跳线张力】。荷载计算时请忽略。" +
                $"\r\n" +
                $"\r\n8.界面中【工程数据】、【杆塔数据】、【纵向不平衡张力数据】允许右键保存数据，以备再次打开软件时使用。" +
                $"\r\n" +
                $"\r\n9.界面中【电压等级】无法修改，需回到软件主界面中修改后再打开本界面。" +
                $"\r\n" +
                $"\r\n10.请注意右下角选择不同的计算规范。";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }

        private void 关于工程数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "关于工程数据的填写";
            string lblProcess =
                $"1.注意，荷载计算、风偏计算、生成定位检查表，共用同一套【工程数据】，【工程数据】保存后将联动改变。" +
                $"\r\n" +
                $"\r\n2.建议用含有“本工程杆塔明细表”的excel表生成【工程数据】，使用【第1步 生成工程数据表】，生成后需手动填写地形、三级舞动区、三跨区等列。" +
                $"\r\n" +
                $"\r\n3.也可在【第2步 导入工程数据】下拉菜单导出(或右键导出)界面中的“工程数据”内容，手动填写后再导入。" +
                $"\r\n" +
                $"\r\n4.导入格式必须为“.xls”“.xlsx”或“.xlsm”，其中必须有名为“工程数据”的工作表，且表头行内容必须与本界面中【工程数据】表头行完全一致。" +
                $"\r\n" +
                $"\r\n5.“地形”列只能填写“平丘”、“山地”两种地形,该数据仅在轻冰区断线张力计算时使用。" +
                $"\r\n" +
                $"\r\n6.本塔所在行的导地线挂点高差：当前侧塔高于本塔取正值，当前侧塔低于本塔取负值。" +
                $"\r\n" +
                $"\r\n7.荷载计算支持直线塔但地线为耐张串的特殊情况，只需在“地线绝缘子串2”列填写内容即可，因此请注意地线为悬垂串的直线塔不要在“地线绝缘子串2”列填写内容！！";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示

        }


        private void 关于杆塔数据ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 固定文件名
            string targetFileName = "导线挂点示意图1.pdf";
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
                pdfForm.Text = "导线挂点示意图1";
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

        private void 关于纵向不平衡张力ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "关于纵向不平衡张力数据的填写";
            string lblProcess =
                $"1.由于纵向不平衡张力计算的复杂性，本软件暂未兼容该功能，请在【架空输电线路电气计算软件】上完成计算，并按照界面上【纵向不平衡张力】的格式整理数据。" +
                $"\r\n" +
                $"\r\n2.可在【第4步 导入纵向不平衡张力】下拉菜单导出(也可右键导出)界面中的“纵向不平衡张力”内容，手动填写后再导入。" +
                $"\r\n" +
                $"\r\n3.导入格式必须为“.xls”“.xlsx”或“.xlsm”，其中必须有名为“纵向不平衡张力”的工作表，且表头行内容必须与本界面中【纵向不平衡张力】表头行完全一致。" +
                $"\r\n" +
                $"\r\n4.仅导入需考虑纵向不平衡张力的杆塔，其他杆塔不需包含在表中。";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }


        private void 关于生成成果的应用ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "关于定位检查表的应用";
            string lblProcess =
                $"1.本软件生成的excel格式的定位检查表，包含“导地线”、“金具串”、“气象区”、“工程数据”等工作簿。" +
                $"\r\n" +
                $"\r\n2.定位检查表已严格按照【架空输电线路电气计算软件】所需格式生成，仅需对表格中“金具串”单片绝缘子覆冰厚度进行修改，即直接导入进行各类计算。";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }
        /// <summary>
        /// 架线弧垂计算
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void Sag_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckProjData();
            if (isDataValid)return;//如果有错误，则要退出
            Sag.Enabled = false;
            ProgressBarForm progressForm = new ProgressBarForm();
            progressForm.Show();
            progressForm.Text = "正在生成，请稍候...";

            //如果有红色的行，就退出。
            foreach (DataGridViewColumn column in DG_ProjData.Columns)
            {
                if (column.HeaderCell.Style.BackColor == Color.Red)
                {
                    MessageBox.Show("红色表头列有错误：" + column.HeaderText + "请修改并检查工程数据表后再重新进行荷载计算。");
                    return;
                }
            }
            if (DG_ProjData.Rows.Count < 2)//1判断数据表里到底有几行数据，如果ProjData有三行或三行以上数据才能开始计算，否则就要退出
            {
                MessageBox.Show($"至少导入连续的2个塔才能进行计算，请重新导入数据。");
                return;
            }
            if (DG_TowerData.Rows.Count == 0)
            {
                MessageBox.Show($"杆塔数据为空，请导入杆塔数据后再进行计算。");
                return;
            }
            DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerData, "towerload_towerdata", Global.LocalConnectionString);//接下来要在本地数据库中查询杆塔数据，所以这里需将杆塔数据导入到本地数据库中
            BackgroundWorker worker = new BackgroundWorker();
            worker.WorkerReportsProgress = true;
            worker.WorkerSupportsCancellation = false;
            // 后台任务
            worker.DoWork += (s, args) =>
            {
                Excel.Application xlApp = null;
                Excel.Workbook xlWorkBook = null;
                Excel.Worksheet xlWorkSheet = null;
                Excel.Sheets xlWorkSheets = null;
                try
                {
                    Dictionary<string, Conductor> wireCache = new Dictionary<string, Conductor>();// 1. 创建导地线缓存字典
                    List<(string name, object[] data)> wireList = DataGridViewHelper.GetConductorParamList(DG_ProjData, 19, wireCache, "导线");
                    List<(string name, object[] data)> bWireList = DataGridViewHelper.GetConductorParamList(DG_ProjData, 34, wireCache, "地线");
                    // 4 导地线架线表
                    double BRlen = Global.CalPara.BRlen;//地线过牵引长度
                    double DRlen = Global.CalPara.DRlen;//导线过牵引长度
                    double Rtemp = Global.CalPara.Rtemp;//过牵引温度
                    string Grh = Global.CalPara.Grh;

                    double starttem = Global.CalPara.Jxt01;
                    double endtem = Global.CalPara.Jxt02;
                    double stemptem = Global.CalPara.Jxdt0;
                    double[] tempArray = CreateTemperatureArray(starttem, endtem, stemptem);
                    int tempLen = tempArray.Length;

                    int rowCount = DG_ProjData.Rows.Count-1;
                    int colCount = 9 + tempLen + 1;
                    object[,] BWireDataArr = new object[rowCount, colCount];
                    object[,] WireDataArr = new object[rowCount, colCount];
                    int BdataRowIndex = 0;
                    int WdataRowIndex = 0;

                    Insulator Bstrdata = new Insulator();
                    Insulator Bstrdata02 = new Insulator();
                    Insulator strdata = new Insulator();
                    Insulator strdata02 = new Insulator();

                    WeatherCondition weatherS01 = new WeatherCondition();
                    ResultOfCalTension Tcalculate_1 = new ResultOfCalTension();
                    ResultOfCalTension TgldCalculate_1 = new ResultOfCalTension();

                    // 反射属性只获取一次
                    var properties = typeof(TowerLoadProj).GetProperties(System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Instance)
                                                    .OrderBy(p => p.MetadataToken).ToList();
                    Dictionary<string, Insulator> BWireInsulatorString = DataGridViewHelper.GetBWingInsulatorCache(DG_ProjData);// 1. 创建地线绝缘子串缓存字典
                    Dictionary<string, Insulator> WireInsulatorString = DataGridViewHelper.GetWingInsulatorCache(DG_ProjData);// 1. 创建导线绝缘子串缓存字典
                    
                    for (int i = 0; i < DG_ProjData.Rows.Count - 1; i++)
                    {
                        int currentIndex = i;
                        int progress = rowCount > 0 ? (currentIndex * 100) / rowCount : 100;

                        // 通知UI更新进度条
                        worker.ReportProgress(progress, $"正在计算：第{currentIndex + 1}档/共{rowCount} 档");

                        object[,] TWArray = new object[2, ProjDataHead.Count];
                        for (int j = 0; j < ProjDataHead.Count; j++)
                        {
                            TWArray[0, j] = DG_ProjData.Rows[i].Cells[j].Value?.ToString();
                            TWArray[1, j] = DG_ProjData.Rows[i + 1].Cells[j].Value?.ToString();
                        }

                        TowerLoadProj TW = new TowerLoadProj();
                        TowerLoadProj TW02 = new TowerLoadProj();
                        var towers = new[] { TW, TW02 };

                        for (int row = 0; row < 2; row++)
                        {
                            var tower = towers[row];
                            for (int col = 0; col < properties.Count && col < ProjDataHead.Count; col++)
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
                        double Fwzz = TW.Galloping_weight;//防舞增重系数
                        //地线计算                        
                        if (TW.BWireName != "" && TW.BWireName != "Empty")
                        {
                            if (!wireCache.TryGetValue(TW.BWireName, out Conductor wirename))
                                continue;
                            int GroundType = TW.TowerType;
                            if (TW.BWireStr02_Type != "Empty") GroundType = 2;
                            int GroundType02 = TW02.TowerType;
                            if (TW02.BWireStr02_Type != "Empty") GroundType02 = 2;

                            weatherS01 = WeatherCondition.GetWeatherCondition(TW.WeatherName, wirename.coolvalue, Grh, TW.BWireHjz);
                            object[] shiGongandJunGong = new object[tempLen];
                            string spanType = "";
                            double Tmax = 0;
                            if (GroundType == 1 || GroundType02 == 1)
                            {
                                
                                if (GroundType == 1 || GroundType02 == 1)//非孤立档，四种控制工况找到最大使用张力
                                {
                                    for (int j = 0; j < 4; j++)
                                    {
                                        CalCondition calCondition = weatherS01.calweather[j];
                                        ResultOfCalTension Tc = CalFunction.Tcalculate(wirename, weatherS01, TW.BWirefsafety, TW.BWireEverydayTension, TW.RulingSpan, calCondition);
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

                                    Tcalculate_1 = CalFunction.Tcalculate(wirename, weatherS01, TW.BWirefsafety, TW.BWireEverydayTension, TW.RulingSpan, calCondition);
                                    double arc = Math.Round(TW.Span * TW.Span * wirename.weight * Global.CalPara.TxG / (8 * Tcalculate_1.T0 * TW.Span / Math.Sqrt(TW.Span * TW.Span + TW.BWireHeightDifference * TW.BWireHeightDifference)), 2);
                                    shiGongandJunGong[j] = arc;
                                }
                            }
                            else
                            {
                                spanType = "耐-耐";
                                string keyA = $"{TW.BWireStr02_Type}_{TW.BWireStr02_insMaterial}_{TW.BWireStr02_insType}_{TW.BWireStr02_insNum}";
                                Bstrdata = BWireInsulatorString[keyA];
                                string keyB = $"{TW02.BWireStr01_Type}_{TW02.BWireStr01_insMaterial}_{TW02.BWireStr01_insType}_{TW02.BWireStr01_insNum}";
                                Bstrdata02 = BWireInsulatorString[keyB];

                                shiGongandJunGong = CalculateIsolatedSpan(
                                       TW.Span,
                                       TW.BWireHeightDifference,
                                       wirename,
                                       Bstrdata,
                                       Bstrdata02,
                                       weatherS01,
                                       BRlen,
                                       Rtemp,
                                       tempArray,
                                       tempLen,
                                       TW.BWireBundle,
                                       TW.BWireEverydayTension,
                                       TW.BWirefsafety,
                                       TW.BWireHjz,
                                       out Tmax   // 新增这一个 
                                   );
                            }

                            BWireDataArr[BdataRowIndex, 0] = $"{TW.TowerDesignNumber}-{TW02.TowerDesignNumber}";
                            BWireDataArr[BdataRowIndex, 1] = TW.Span;
                            BWireDataArr[BdataRowIndex, 2] = spanType;
                            BWireDataArr[BdataRowIndex, 3] = TW.WeatherName;
                            BWireDataArr[BdataRowIndex, 4] = TW.BWireName;
                            BWireDataArr[BdataRowIndex, 5] = TW.BWirefsafety;
                            BWireDataArr[BdataRowIndex, 6] = TW.BWireEverydayTension;
                            BWireDataArr[BdataRowIndex, 7] = Math.Round(Tmax);
                            BWireDataArr[BdataRowIndex, 8] = GroundType == 1 || GroundType02 == 1 ? "施竣工" : "施工/竣工";

                            for (int j = 0; j < tempLen; j++)
                            {
                                BWireDataArr[BdataRowIndex, 9 + j] = shiGongandJunGong[j];
                            }

                            BWireDataArr[BdataRowIndex, 9 + tempLen] = wirename.coolvalue;
                            BdataRowIndex++;
                        }

                        //导线计算
                        
                        if (TW.WireName != "" && TW.WireName != "Empty")
                        {
                            if (!wireCache.TryGetValue(TW.WireName, out Conductor wirename))
                                continue;

                            weatherS01 = WeatherCondition.GetWeatherCondition(TW.WeatherName, wirename.coolvalue, Grh, TW.WireHjz);
                            object[] shiGongandJunGong = new object[tempLen];
                            string spanType = "";
                            double Tmax = 0;
                            if (TW.TowerType == 1 || TW02.TowerType == 1)//非孤立档，四种控制工况找到最大使用张力
                            {
                                for (int j = 0; j < 4; j++)
                                {
                                    CalCondition calCondition = weatherS01.calweather[j];
                                    ResultOfCalTension Tc = CalFunction.Tcalculate(wirename, weatherS01, TW.Wirefsafety, TW.WireEverydayTension, TW.RulingSpan, calCondition);
                                    if (Tc.T0 > Tmax)
                                    {
                                        Tmax = Tc.T0;
                                    }
                                }
                            }

                            if (TW.TowerType == 1 && TW02.TowerType == 1)
                            {

                                spanType = "直-直";
                                for (int j = 0; j < tempLen; j++)
                                {
                                    double coolTemp = tempArray[j] - wirename.coolvalue;
                                    CalCondition calCondition = new CalCondition("温度(" + tempArray[j] + ")", coolTemp, 0, 0);
                                        
                                    Tcalculate_1 = CalFunction.Tcalculate(wirename, weatherS01, TW.Wirefsafety, TW.WireEverydayTension, TW.RulingSpan, calCondition);
                                    double arc = Math.Round(TW.Span * TW.Span * wirename.weight * Global.CalPara.TxG / (8 * Tcalculate_1.T0 * TW.Span / Math.Sqrt(TW.Span * TW.Span + TW.WireHeightDifference * TW.WireHeightDifference)), 2);
                                    shiGongandJunGong[j] = arc;
                                }
                            }
                            else if(( TW.TowerType == 1 && TW02.TowerType == 2)|| (TW.TowerType == 2 && TW02.TowerType == 1))//对于耐张-直线-耐张
                            {
                                if (TW.TowerType == 1 && TW02.TowerType == 2)
                                    spanType = "直-耐";
                                else
                                    spanType = "耐-直";
                                for (int j = 0; j < tempLen; j++)
                                {
                                    double coolTemp = tempArray[j] - wirename.coolvalue;
                                    CalCondition calCondition = new CalCondition("温度(" + tempArray[j] + ")", coolTemp, 0, 0);
                                    string keyA = $"{TW.WireStr02_Type}_{TW.WireStr02_insMaterial}_{TW.WireStr02_insType}_{TW.WireStr02_insNum}_{TW.WireStr02_VAngle}";
                                    strdata = WireInsulatorString[keyA];
                                    string keyB = $"{TW02.WireStr01_Type}_{TW02.WireStr01_insMaterial}_{TW02.WireStr01_insType}_{TW02.WireStr01_insNum}_{TW02.WireStr01_Vangle}";
                                    strdata02 = WireInsulatorString[keyB];

                                    Tcalculate_1 = CalFunction.Tcalculate(wirename, weatherS01, TW.Wirefsafety, TW.WireEverydayTension, TW.RulingSpan, calCondition);

                                    double strdataLoad01 = CalFunction.CalStrUnitLoad(strdata, calCondition, TW.PracticalH).StrG0 / Global.CalPara.TxG;//后侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg
                                    double strdataLoad02 = CalFunction.CalStrUnitLoad(strdata02, calCondition, TW02.PracticalH).StrG0 / Global.CalPara.TxG;//前侧绝缘子串考虑覆冰和风影响后的荷载，单位从原来的N改为kg                              
                                    double wireLoad = CalFunction.CalWireUnitLoad(wirename, TW.WireHjz, calCondition).g0 / Global.CalPara.TxG;//导线综合荷载，单位从原来的N改为kg

                                    double arc = LV(TW.TowerType, TW02.TowerType, TW.WireBundle, TW.Span, TW.WireHeightDifference, wireLoad, strdata.len, strdataLoad01, strdata02.len, strdataLoad02, Tcalculate_1.T0)[2];
                                    shiGongandJunGong[j] = Math.Round(arc, 2);
                                }
                            }
                            else
                            {
                                spanType = "耐-耐";
                                string keyA = $"{TW.WireStr02_Type}_{TW.WireStr02_insMaterial}_{TW.WireStr02_insType}_{TW.WireStr02_insNum}_{TW.WireStr02_VAngle}";
                                strdata = WireInsulatorString[keyA];
                                string keyB = $"{TW02.WireStr01_Type}_{TW02.WireStr01_insMaterial}_{TW02.WireStr01_insType}_{TW02.WireStr01_insNum}_{TW02.WireStr01_Vangle}";
                                strdata02 = WireInsulatorString[keyB];

                                shiGongandJunGong = CalculateIsolatedSpan
                                (
                                    TW.Span,
                                    TW.WireHeightDifference,     // 导线高差
                                    wirename,             // 导线型号
                                    strdata,   // 导线金具
                                    strdata02, // 导线金具
                                    weatherS01,// 导线气象
                                    DRlen,
                                    Rtemp,
                                    tempArray,
                                    tempLen,
                                    TW.WireBundle,
                                    TW.WireEverydayTension,
                                    TW.Wirefsafety,
                                    TW.WireHjz,
                                    out Tmax,
                                    Fwzz//防舞增重系数
                                );
                            }
   

                            WireDataArr[WdataRowIndex, 0] = $"{TW.TowerDesignNumber}-{TW02.TowerDesignNumber}";
                            WireDataArr[WdataRowIndex, 1] = TW.Span;
                            WireDataArr[WdataRowIndex, 2] = spanType;
                            WireDataArr[WdataRowIndex, 3] = TW.WeatherName;
                            WireDataArr[WdataRowIndex, 4] = $"{TW.WireBundle}×{TW.WireName}";
                            WireDataArr[WdataRowIndex, 5] = TW.Wirefsafety;
                            WireDataArr[WdataRowIndex, 6] = TW.WireEverydayTension;
                            WireDataArr[WdataRowIndex, 7] = Math.Round(Tmax * TW.WireBundle);
                            WireDataArr[WdataRowIndex, 8] = TW.TowerType == 1 || TW02.TowerType == 1 ? "施竣工" : "施工/竣工";

                            for (int j = 0; j < tempLen; j++)
                            {
                                WireDataArr[WdataRowIndex, 9 + j] = shiGongandJunGong[j];
                            }

                            WireDataArr[WdataRowIndex, 9 + tempLen] = wirename.coolvalue;
                            WdataRowIndex++;
                        }
                    }

                    xlApp = new Excel.Application();
                    xlApp.Visible = false;
                    xlApp.DisplayAlerts = false;
                    xlApp.ScreenUpdating = false;

                    xlWorkBook = xlApp.Workbooks.Add(Type.Missing);
                    xlWorkSheets = xlWorkBook.Sheets;
                    // 1. 清理多余工作表
                    while (xlWorkSheets.Count > 1)
                    {
                        Excel.Worksheet lastSheet = null;
                        try
                        {
                            lastSheet = (Excel.Worksheet)xlWorkSheets[xlWorkSheets.Count];
                            lastSheet.Delete();
                        }
                        finally
                        {
                            ExcelHelper.ReleaseObject(lastSheet);
                        }
                    }
                    // 2. 工程数据
                    xlWorkSheet = (Excel.Worksheet)xlWorkSheets[1];
                    xlWorkSheet.Name = "工程数据";
                    object[,] Projd = DataGridViewHelper.PutOutArr(DG_ProjData, DG_ProjData.Columns.Count);
                    ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, Projd.GetLength(0), Projd.GetLength(1), Projd);

                    // 3. 导地线参数表
                    ExcelHelper.AddWorksheet(xlWorkSheets, 2, "导地线参数表");
                    xlWorkSheet = (Excel.Worksheet)xlWorkSheets["导地线参数表"];
                    int rowIndex = 2;
                    foreach (var item in wireList)// 写入导线
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, rowIndex, 1, item.name);
                        ExcelHelper.SetRangeValue(xlWorkSheet, rowIndex, 2, 1, 10, item.data);
                        rowIndex++;
                    }
                    foreach (var item in bWireList)// 写入地线
                    {
                        ExcelHelper.SetCellValue(xlWorkSheet, rowIndex, 1, item.name);
                        ExcelHelper.SetRangeValue(xlWorkSheet, rowIndex, 2, 1, 10, item.data);
                        rowIndex++;
                    }
                    string[,] Arrmxb03 = new string[1, 11] {
                    { "导线型号", "截面积(mm2)", "直径(mm)", "拉断力(N)", "单位重量(kg/m)", "弹性模量(ＭＰa)",
                      "温度膨胀系数(１/℃)", "降温值(℃)", "新线系数", "防舞增重系数", "电线类别" }
                    };
                    ExcelHelper.SetRangeValue(xlWorkSheet, 1, 1, 1, 11, Arrmxb03);

                    // 4 地线架线表
                    string version = NewVersion.Checked ? "DLT 5582-2020《架空输电线路电气设计规范》" : "GB 50545-2010《110kV~750kV架空输电线路设计规范》等";
                    ExcelHelper.AddWorksheet(xlWorkSheets, 3, "地线架线表");
                    xlWorkSheet = (Excel.Worksheet)xlWorkSheets["地线架线表"];
                    ExcelHelper.SetRangeValue(xlWorkSheet, 3, 1, rowCount, colCount, BWireDataArr);
                    SagExcelType(xlWorkSheet, rowCount + 1, BRlen, version, tempArray);//参数设置

                    // 5 导线架线表
                    ExcelHelper.AddWorksheet(xlWorkSheets, 4, "导线架线表");
                    xlWorkSheet = (Excel.Worksheet)xlWorkSheets["导线架线表"];
                    ExcelHelper.SetRangeValue(xlWorkSheet, 3, 1, rowCount, colCount, WireDataArr);
                    SagExcelType(xlWorkSheet, rowCount + 1, DRlen, version, tempArray);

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
                    // 还没写完表格，就把 xlWorkSheets 释放了 → 导致后面报错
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

            // 任务完成事件（UI线程）
            worker.RunWorkerCompleted += (s, completedArgs) =>
            {
                progressForm.Close();
                Sag.Enabled = true;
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

                    Program.UpdateLoginCount("生成导地线架线表");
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
        private object GetDefaultValue(Type type)
        {
            if (type == typeof(string))
                return string.Empty;

            if (type.IsValueType)
                return Activator.CreateInstance(type);

            return null;
        }
        private static void SagExcelType(Excel.Worksheet xlWorkSheet, int lastrowMXB, double BRlen, string NewVersion,double[] tempArray)
        {
            string[] arrCANS1 = new string[10] { "档", "档距L(m)", "档类型", "气象条件","导地线型号", "设计安全系数","平均运行张力%", "允许最大张力/相（N）", "情况", "不同气温(单位：℃)下的观测弧垂f(单位：m)" };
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
                    { $"       5.所用规范{NewVersion}，粗糙系数{Global.CalPara.Grh}，连续档暂无法考虑防舞增重的影响"},
            };
            ExcelHelper.SetRangeValue(xlWorkSheet, lastrowMXB + 2, 1, 5, 1, arrCANS2);
        }


        ///// <summary>
        ///// 通用孤立档计算方法（地线/导线通用）
        ///// 返回：每个温度点的 [施工弧垂/竣工弧垂]
        ///// </summary>
        /// <summary>
        /// 通用孤立档计算方法（地线/导线通用）
        /// </summary>
        /// <param name="span">档距</param>
        /// <param name="hDiff">高差</param>
        /// <param name="wirename">导线名称</param>
        /// <param name="strdata">后侧金具串</param>
        /// <param name="strdata02">前侧金具串</param>
        /// <param name="weatherS01">气象条件</param>
        /// <param name="BRlen">过牵引长度</param>
        /// <param name="Rtemp">过牵引温度</param>
        /// <param name="tempArray">温度表</param>
        /// <param name="tempLen">温度表中包含温度个数</param>
        /// <param name="bundle">分裂数</param>
        /// <param name="everydayTension">平均运行张力百分比</param>
        /// <param name="safetyFactor">安全系数</param>
        /// <param name="hjz">平均计算高度</param>
        ///  <param name="Fwzz">防舞增重系数6%就填写6，默认值0表示不考虑防舞装置的影响</param>
        /// <returns></returns>
        public static object[] CalculateIsolatedSpan(
            double span,
            double hDiff,
            Conductor wirename,
            Insulator strdata,       // 直接传入绝缘子对象
            Insulator strdata02,    // 直接传入绝缘子对象
            WeatherCondition weatherS01,
            double BRlen,
            double Rtemp,
            double[] tempArray,
            int tempLen,
            int bundle,
            double everydayTension,
            double safetyFactor,
            double hjz,
            out double maxTension,//返回一个值
            double Fwzz = 0)

        {
            object[] shiGongandJunGong = new object[tempLen];
            int weatherRowCount = weatherS01.calnum;

            // 1. 基础计算
            double cosB = span / Math.Sqrt(span * span + hDiff * hDiff);
            double jyzLength1 = strdata.len / cosB;
            double jyzLength2 = strdata02.len / cosB;

            // 2. 定义数组
            double[] strdataLoad = new double[weatherRowCount];
            double[] strdataLoad02 = new double[weatherRowCount];
            double[] wireLoad = new double[weatherRowCount];
            double[] Kz = new double[weatherRowCount];
            double[] ResT = new double[weatherRowCount];
            double[] Resfm = new double[weatherRowCount];

            // 3. 计算各工况荷载
            for (int j = 0; j < weatherRowCount; j++)
            {
                CalCondition calCondition = weatherS01.calweather[j];
                strdataLoad[j] = CalFunction.CalStrUnitLoad(strdata, calCondition, hjz).StrG0 / bundle / jyzLength1;
                strdataLoad02[j] = CalFunction.CalStrUnitLoad(strdata02, calCondition, hjz).StrG0 / bundle / jyzLength2;
                wireLoad[j] = CalFunction.CalWireUnitLoad(wirename, hjz, calCondition,Fwzz*0.01).g0;
            }

            // 4. 计算 Kz0 与各工况 Kz
            double Kz0 = CalFunction.kzhi(span, cosB, wirename.area, wirename.elas, wireLoad[0]/(1 + Fwzz*0.01) / cosB, jyzLength1, jyzLength2, strdataLoad[0], strdataLoad02[0]);
            for (int j = 0; j < weatherRowCount; j++)
            {
                Kz[j] = CalFunction.kzhi(span, cosB, wirename.area, wirename.elas, wireLoad[j] / cosB, jyzLength1, jyzLength2, strdataLoad[j], strdataLoad02[j]);
            }

            // 5. 5种控制工况
            double[] Kf = new double[5];
            double[] Tf = new double[5];
            double[] tempf = new double[5];
            double[] Fx = new double[5];
            string[] KZGKstr = { "最低气温", "平均气温", "最大风", "覆冰", "过牵引" };

            for (int j = 0; j < 4; j++)
            {
                Kf[j] = Kz[j];
                tempf[j] = weatherS01.calweather[j].Temperature;
            }

            // 过牵引
            Kf[4] = Kz0;
            tempf[4] = Rtemp;

            // 6. 各工况张力
            for (int j = 0; j < 5; j++)
            {
                if (j == 1)
                    Tf[j] = wirename.RTS * wirename.linef * everydayTension;
                else
                    Tf[j] = wirename.RTS * wirename.linef / safetyFactor;
            }

            // 7. 寻找控制工况
            double Fxmax = 0;
            int kzgk = 0;

            for (int j = 0; j < 5; j++)
            {
                if (j == 4)
                {
                    Fx[j] = Kf[j] / Tf[j] / Tf[j] - (Tf[j] + wirename.alpha * 0.000001 * wirename.elas * cosB * wirename.area * tempf[j]
                                - wirename.area * BRlen * wirename.elas * cosB * cosB / (span - jyzLength1 - jyzLength2));
                }
                else
                {
                    Fx[j] = Kf[j] / Tf[j] / Tf[j] - (Tf[j] + wirename.alpha * 0.000001 * wirename.elas * cosB * wirename.area * tempf[j]);
                }

                if (j == 0 || Fx[j] > Fxmax)
                {
                    Fxmax = Fx[j];
                    kzgk = j;
                }
            }

            double kzgkT = Tf[kzgk];
            double kzgkK = Kf[kzgk];
            double kzgktemp = tempf[kzgk];
            string kzgkname = KZGKstr[kzgk];

            // 8. 反算各气象张力、弧垂
            for (int j = 0; j < weatherRowCount; j++)
            {
                double tx = weatherS01.calweather[j].Temperature;
                ResT[j] = CalFunction.zhangli(span, cosB, wirename.area, wirename.elas, wirename.alpha, BRlen,
                            jyzLength1, jyzLength2, kzgkT, kzgkK, kzgktemp, Kz[j], tx, kzgkname);

                double X0 = CalFunction.xzhi(span, wireLoad[j] / cosB, jyzLength1, jyzLength2, strdataLoad[j], strdataLoad02[j]);
                double M0 = CalFunction.mzhi(span, wireLoad[j] / cosB, jyzLength1, jyzLength2, strdataLoad[j], strdataLoad02[j], X0);
                Resfm[j] = M0 / ResT[j];
            }

            // ====================== 【你要的新增逻辑：开始】 ======================
            maxTension = 0;
            // 前四种工况
            for (int j = 0; j < 4; j++)
            {
                if (ResT[j] > maxTension)
                    maxTension = ResT[j];
            }
            // 再对比过牵引张力
            if (Tf[4] > maxTension)
            {
                maxTension = Tf[4];
            }
            // ======================= 【你要的新增逻辑：结束】 =======================



            // 9. 施工 / 竣工 参数
            double dxload0 = wireLoad[1] / (1 + Fwzz * 0.01);
            double Kshi = CalFunction.kjiaxian(span, cosB, wirename.area, wirename.elas, dxload0 / cosB, jyzLength1, strdataLoad[1]);
            double Kjun = Kz0;
            double Xshi = CalFunction.xjiaxian(span, dxload0 / cosB, jyzLength1, strdataLoad[1]);
            double Xjun = CalFunction.xzhi(span, dxload0 / cosB, jyzLength1, jyzLength2, strdataLoad[1], strdataLoad02[1]);
            double Mshi = CalFunction.mjiaxian(span, dxload0 / cosB, jyzLength1, strdataLoad[1], Xshi);
            double Mjun = CalFunction.mzhi(span, dxload0 / cosB, jyzLength1, jyzLength2, strdataLoad[1], strdataLoad02[1], Xjun);

            // 10. 输出多温度点弧垂
            for (int j = 0; j < tempLen; j++)
            {
                double coolTemp = tempArray[j] - wirename.coolvalue;

                double Tshi = CalFunction.zhljiaxian(span, cosB, wirename.area, wirename.elas, wirename.alpha,
                            ResT[1], Kz[1], weatherS01.calweather[1].Temperature, Kshi, coolTemp);

                double Tjun = CalFunction.zhljiaxian(span, cosB, wirename.area, wirename.elas, wirename.alpha,
                            ResT[1], Kz[1], weatherS01.calweather[1].Temperature, Kjun, coolTemp);

                double arcShi = Mshi / Tshi;
                double arcJun = Mjun / Tjun;

                shiGongandJunGong[j] = $"{Math.Round(arcShi, 2)}/{Math.Round(arcJun, 2)}";
            }

            return shiGongandJunGong;
        }

    }
}

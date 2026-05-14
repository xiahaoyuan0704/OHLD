using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using OHLD.Model;
using MySql.Data.MySqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using System.Data.OleDb;//连接本地access数据库需要使用这个命名空间
using OHLD.Common;
using OHLD.Model.Structure;
using System.Reflection;
using System.Threading.Tasks;
using System.IO;

namespace OHLD.UI
{
    public partial class DBscan : Form
    {
        public static string ModelName = "";
        TextBox textBox1 = new TextBox();
        public static string Query_wire = "SELECT name,area,diameter,RTS,weight,elas,alpha, coolvalue, linef, dancingCoff," +
                                            "alsteel_ratio, parasource, filler, fillDate,checker,checkData,reviewer,reviewData,approver,approveData FROM wire ORDER BY name ASC";
        
        public static string Query_insulator_string = @"SELECT Model,voltage,wire,Type,PictureName,Structuralstrength,Instype,Unitnum,Mounting_pointnum,Wirespacing,
                                                    Unitspacing​,Stategrid_model,Stategrid_name,Weight_nogradingring​​,Weight_gradingring​​,Weight,Strlength_or_vstrleglength_no_adjustable,Wireorbwire,Splitnum,Wire_arrangement,
                                                    Clamp​_eachwire,Hardware_to_tower01,Hardware_to_toweroutsidearm,Windarea,Ins_tophardware,Ins_lowerhardware,TensionStrDB,TensionStrP,TensionStrPT,IstrDB,
                                                    IstrPT01,IstrPT02,VstrInsideLeg_DB, VstrOutsideLeg_DB,VstrInsideLeg_PT01,VstrInsideLeg_PT02,VstrInsideLeg_PT03,VstrOutsideLeg_PT01,VstrOutsideLeg_PT02,VstrOutsideLeg_PT03,
                                                    VstrLinkPlateHoleSpacing,VstrLinkPlateHoleToWireLength,TxSupportTube,TxSupportTubeWeight,TxSupportTubeLength,TxSupportTubeWindarea, remark,DownloadCount,parasource, filler,
                                                    fillDate,checker,checkData,reviewer,reviewData,approver,approveData FROM insulator_string ORDER BY Model ASC";
        public static string Query_insulator = "SELECT Type,Material,Model,Name,ACorDC,voltage,DestroyLoad,Weight,Diameter,StructuralHeight," +
                                                "CreepDistance,CouplingSize,EqualizingRingDiameter_L,EqualizingRingDiameter_H,WindReceivedArea,remark,ParaSource,filler,fillData,checker," +
                                                "checkData,reviewer,reviewData,approver,approveData FROM insulator ORDER BY Material ASC";

        public static string Query_hardware_protective = "SELECT Type, Model, ApplicableWire, WireBundle, WireSpacing, Weight, remark, parasource, filler, fillDate," +
                                                        "checker,checkData,reviewer,reviewData,approver,approveData FROM hardware_protective ORDER BY Type ASC";
        public static string Query_hardware_totower = "SELECT Type,Model,StructuralStrength,Weight,HangPlateNum,Width_L,High_H,OpeningWidth_C,ScrewDiameter_M,remark," +
                                                        "parasource,filler,fillDate,checker,checkData,reviewer,reviewData,approver,approveData FROM hardware_totower ORDER BY Model ASC";
        public static string Query_hardware_adjlength = "SELECT Type,Model,StructuralStrength,Weight,AdjustmentsNum," +
                                                        "adj1,adj2,adj3,adj4,adj5,adj6,adj7,adj8,adj9,adj10,adj11,adj12,adj13," +
                                                        "remark,parasource,filler, fillDate,checker,checkData,reviewer,reviewData,approver,approveData FROM hardware_adjlength ORDER BY Model ASC";       
        
        public static string Query_ground_device = "SELECT Type,Model,Voltage,SoilResistivity,Resistance,PictureName,Terrain,Dimension_H,Dimension_L,Dimension_S," +
                                                    "RoundSteelGroundingLength,RoundSteelGroundingWeight,AngleSteelGroundingLength,AngleSteelGroundingWeight," +
                                                    "GraphiteGroundingLength,GraphiteGroundingWeight,GraphiteClothWeight,GraphiteClothLength,DownleadConnectorNum," +
                                                    "HorizConnectorNum,HorizConnectorWeight,LeadLineLength,LeadLineWeight,LeadDeviceNum," +
                                                    "FlatSteelWeight,GraphiteDownleadConnectorWeight,FastenerWeight,TotalWeight,GroundingModule‌Num,Earthwork," +
                                                    "remark,parasource,filler,fillDate,checker,checkData,reviewer,reviewData,approver,approveData " +
                                                    "FROM ground_device ORDER BY Voltage ASC";
        public static string Query_spacer_wire = "SELECT InstallationPlan,SplitNum,averageSubspan,Wire,IceThickness,PictuerName," +
                                                "N1,N2,N3,N4,N5,N6,N7,N8,N9,N10,N11,N12,N13,N14,N15,N16,N17,N18,N19,N20,N21,N22,N23,N24,N25,N26,N27," +
                                                "remark,filler,fillData,checker,checkData,reviewer,reviewData,approver,approveData FROM spacer_wire ORDER BY InstallationPlan ASC";
        public static string Query_weather = "SELECT WeatherName,WindSpeed,IceThickness,LowTemp,AverageTemp,WindTemp,IceTemp,HighTemp,IceArea,EverProj,remark,filler,fillData,checker,checkData,reviewer,reviewData,approver,approveData FROM weather ORDER BY WeatherName ASC";


        public DBscan()
        {
            InitializeComponent();
            InitializeDataGridView();
            EnableDoubleBuffering(this.filterableDataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快
            AddRowNumbers(this.filterableDataGridView1);//datagridview添加行号

            if (OverHLDesign.Tablename != "ground_device" && OverHLDesign.Tablename != "insulator_string")//接地装置参数查询界面
            {
                // 创建右键菜单
                ContextMenuStrip contextMenu = new ContextMenuStrip();
                // 添加菜单项

                ToolStripMenuItem exportItem = new ToolStripMenuItem("补充数据");

                // 将菜单项添加到菜单中
                contextMenu.Items.AddRange(new ToolStripItem[] { exportItem });
                filterableDataGridView1.ContextMenuStrip = contextMenu;// 为DataGridView分配右键菜单

                exportItem.Click += (sender, e) =>
                {
                    DataGridViewHelper.PutOutExcelModel("补充数据", filterableDataGridView1);// 这里添加导出逻辑
                };
            }

        }
        private FilterableDataGridView filterableDataGridView1;
        private ContextMenuStrip _dgvContextMenu;
        // 存储当前选中行的数据（绑定的是DataTable，故类型为DataRowView）
        private DataRowView _selectedRowData;
        

        // 初始化并添加自定义DataGridView到窗体
        private void InitializeDataGridView()
        {
            filterableDataGridView1 = new FilterableDataGridView
            {
                Dock = DockStyle.Fill,    // 填充整个窗体
                Location = new Point(15,85),
                Size = new Size(1170, 460),
                TabIndex = 0,
                Name = "filterableDataGridView1",
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                //SelectionMode = DataGridViewSelectionMode.FullRowSelect//只要选择就是整行选择
            };
            // 
            //1.初始化右键菜单（新增代码）
            InitContextMenu();
            // 2. 绑定MouseDown事件：判断右键点击并捕获选中行数据（新增代码）
            filterableDataGridView1.MouseDown += FilterableDataGridView1_MouseDown;
            this.Controls.Add(filterableDataGridView1);
        }
        private void InitContextMenu()
        {
            if (_dgvContextMenu == null)
            {
                _dgvContextMenu = new ContextMenuStrip();
                if (OverHLDesign.Tablename == "ground_device" || OverHLDesign.Tablename == "insulator_string")//接地装置参数查询界面
                {
                    // ① 添加“看图”菜单项`
                    ToolStripMenuItem viewImgItem = new ToolStripMenuItem("看图");
                    viewImgItem.Click += ViewImgItem_Click; // 绑定点击事件
                    _dgvContextMenu.Items.Add(viewImgItem);

                    //// ② 添加“下载”菜单项
                    ToolStripMenuItem downloadItem = new ToolStripMenuItem("下载");
                    downloadItem.Click += DownloadItem_Click; // 绑定点击事件
                    _dgvContextMenu.Items.Add(downloadItem);
                    // ② 添加“补充数据”菜单项
                    ToolStripMenuItem exportItem = new ToolStripMenuItem("补充数据");                    
                    _dgvContextMenu.Items.AddRange(new ToolStripItem[] { exportItem });
                    filterableDataGridView1.ContextMenuStrip = _dgvContextMenu;// 为DataGridView分配右键菜单

                    exportItem.Click += (sender, e) =>
                    {
                        DataGridViewHelper.PutOutExcelModel("补充数据", filterableDataGridView1);// 这里添加导出逻辑
                    };
                }
                // ③ 将菜单绑定到DataGridView
                filterableDataGridView1.ContextMenuStrip = _dgvContextMenu;
            }
        }
        private void FilterableDataGridView1_MouseDown(object sender, MouseEventArgs e)
        {
            // 重置选中行数据（避免残留旧数据）
            _selectedRowData = null;

            // 仅处理右键点击，且至少选中1行
            if (e.Button == MouseButtons.Right && filterableDataGridView1.SelectedRows.Count > 0)
            {
                // 将选中行的绑定数据转为DataRowView（因数据源是DataTable）
                _selectedRowData = filterableDataGridView1.SelectedRows[0].DataBoundItem as DataRowView;
            }
        }
        /// <summary>
        /// 下载cad图
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void DownloadItem_Click(object sender, EventArgs e)
        {
            // 1. 空值校验：未选中数据直接返回
            if (_selectedRowData == null)
            {
                MessageBox.Show("请选中整行数据", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // 2. 获取文件名并拼接后缀
            string pictureName = _selectedRowData["PictureName"]?.ToString().Trim();
            if (string.IsNullOrWhiteSpace(pictureName))
            {
                MessageBox.Show("选中的数据中文件名称为空", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            Common.MySqlHelper.DownLoad(pictureName, "dwg",Global.SQLConnectionString);//下载pictureName.dwg格式的图，连接Global.SQLConnectionString。
        
        }

        /// <summary>
        /// 看图
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void ViewImgItem_Click(object sender, EventArgs e)
        {
            if (_selectedRowData == null)
            { 
                MessageBox.Show("请选中整行数据", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                string pictureName = _selectedRowData["PictureName"]?.ToString();
                ModelName = _selectedRowData["Model"]?.ToString();
                if (!string.IsNullOrEmpty(pictureName))
                {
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
                            PDFView pdfView01 = new PDFView(pdfBinaryData, ModelName, OverHLDesign.Tablename);
                            pdfView01.Show(); // 使用ShowDialog()确保模态显示，避免资源释放问题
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
                else
                {
                    MessageBox.Show("未获取到有效型号数据", "提示",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }

        private void DBscan_Load(object sender, EventArgs e)
        {
            WeatherName.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            Grh.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            Wire.DropDownStyle = ComboBoxStyle.DropDownList;//让这个ComboBox控件只读
            Hjz.ReadOnly = true;//让这个控件不能手动修改，只能通过上下键调整
            splitContainer1.Visible = false;//这个只用在绝缘子串情况下，其他情况隐藏
            string query01 = "";
            if (OverHLDesign.Tablename == "weather")
            {
                string query = "SELECT DISTINCT WeatherName FROM weather";
                Common.MySqlHelper.FillComboBoxFromMySql(query, WeatherName, "WeatherName", Global.SQLConnectionString);// 连接云端数据库insulator表，为ComboBox：WeatherName下拉选项赋WeatherName值
                Grh.Items.Add("A");
                Grh.Items.Add("B");
                Grh.Items.Add("C");
                Grh.Items.Add("D");

                Hjz.Maximum = 300;//设置对地高度最大最小值
                Hjz.Minimum = 10;

                query = "SELECT DISTINCT name FROM wire";
                Common.MySqlHelper.FillComboBoxFromMySql(query, Wire, "name", Global.SQLConnectionString);// 连接云端数据库Wire表，为ComboBox：Wire下拉选项赋name值

                // 1连接本地数据库form_weather表填，写入工程基本参数
                query = "SELECT * FROM form_weather WHERE ID = 2";
                Weather weather = Global.dbProject.GetDataTable(query, null).ToSingleModel<Weather>();
                WeatherName.Text = weather.WeatherName;
                Grh.Text = weather.Grh;
                Hjz.Text = weather.Hjz.ToString();
                Wire.Text = weather.Wire;

                this.Text="气象区";
                query01 = Query_weather;
            }
            else 
            {
                label1.Visible = false;
                label2.Visible = false;
                label3.Visible = false;
                label4.Visible = false;
                WeatherName.Visible = false;
                Grh.Visible = false;
                Hjz.Visible = false;
                Wire.Visible = false;
                Button_weather.Visible = false;

                Label label = new Label();
                label.Text = "按照型号模糊查询";
                label.AutoSize = true; // 根据文本自动调整大小
                label.Location = new Point(15, 28); // 设置位置
                label.Name = "label1";

                // 创建TextBox控件                
                textBox1.Location = new Point(label.Right + 10, label.Top - 3); // 位于Label右侧
                textBox1.Width = 240; // 设置宽度
                textBox1.Name = "textBox1";

                // 创建Button控件
                Button button = new Button();
                button.Text = "查询"; // 按钮文本
                button.Location = new Point(textBox1.Right + 10, textBox1.Top - 1); // 位于TextBox右侧
                button.Name = "button1";
                // 可以在这里添加按钮点击事件
                button.Click += Button_Click;

                // 将控件添加到groupBox1中
                groupBox1.Controls.Add(label);
                groupBox1.Controls.Add(textBox1);
                groupBox1.Controls.Add(button);
                string Tablename = "insulator_string";
                if (OverHLDesign.Tablename == Tablename)//金具串参数查询界面
                {
                    this.Text = "金具串";
                    query01 = Query_insulator_string;
                    splitContainer1.Visible = true;
                    filterableDataGridView1.Parent = splitContainer1.Panel2;//假如是绝缘子串，则需要添加TreeView                    
                    filterableDataGridView1.Dock = DockStyle.Fill;// 可选：设置Dock属性使其充满整个Panel2
                    filterableDataGridView1.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                    // 1. 首先加载TreeView的结构数据（原有的代码）
                    LoadTreeViewData(Tablename);
                    // 2. 加载完整的数据集到filterableDataGridView
                    DataGridViewHelper.CloudToFDGV(query01, OverHLDesign.Tablename, filterableDataGridView1);
                    // 3. 自动选择第一个三级节点并应用筛选
                    SelectFirstTreeNode();
                }

                if (OverHLDesign.Tablename == "wire")//导线参数查询界面
                { 
                    this.Text = "导地线";
                    query01 = Query_wire;
                }                

                if (OverHLDesign.Tablename == "insulator")//导线参数查询界面
                {
                    this.Text = "绝缘子";
                    query01 = Query_insulator;
                }

                if (OverHLDesign.Tablename == "hardware_protective")//防护金具参数查询界面
                {
                    this.Text = "防护金具";
                    query01 = Query_hardware_protective;
                }

                if (OverHLDesign.Tablename == "hardware_totower")//连塔金具参数查询界面
                {
                    this.Text = "连塔金具";
                    query01 = Query_hardware_totower;
                }

                if (OverHLDesign.Tablename == "hardware_adjlength")//调长金具参数查询界面
                {
                    this.Text = "调长金具";
                    query01 = Query_hardware_adjlength;
                }

                if (OverHLDesign.Tablename == "ground_device")//接地装置参数查询界面
                {
                    this.Text = "接地装置";
                    query01 = Query_ground_device;
                }
                if (OverHLDesign.Tablename == "spacer_wire")//接地装置参数查询界面
                {
                    this.Text = "间隔棒安装方案";
                    query01 = Query_spacer_wire;
                }
                
            }
            if (OverHLDesign.Tablename != "insulator_string")//只要不是金具串，就都调用CloudToDGV方法
            { 
                DataGridViewHelper.CloudToFDGV(query01, OverHLDesign.Tablename, filterableDataGridView1);
                filterableDataGridView1.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            }
        }

        // TreeView选择事件处理方法 - 用于筛选DataGridView数据
        private void WeatherName_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                EnableDoubleBuffering(this.filterableDataGridView1);
                DataTable dt = new DataTable();
                // 1. 表名非空校验+MySQL反引号转义（规避标识符注入/关键字冲突）
                string rawTableName = OverHLDesign.Tablename?.Trim();
                if (string.IsNullOrWhiteSpace(rawTableName))
                {
                    filterableDataGridView1.DataSource = null;
                    MessageBox.Show("数据库表名不能为空，无法执行查询！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                string safeTableName = $"`{rawTableName}`"; // MySQL标识符专用转义符：反引号`

                // 2. 构建SQL：值用@占位符（参数化），表名用转义后的安全名称
                string strSql = $"select * from {safeTableName} where WeatherName = @WeatherName";

                using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    conn.Open();
                    using (MySqlCommand comm = new MySqlCommand(strSql, conn))
                    {
                        // 3. 参数化绑定查询值：彻底杜绝值注入，兼容空输入（C#7.3完全支持）
                        object weatherValue = string.IsNullOrWhiteSpace(WeatherName.Text) ? DBNull.Value : (object)WeatherName.Text;
                        comm.Parameters.AddWithValue("@WeatherName", weatherValue);

                        using (MySqlDataReader dr0 = comm.ExecuteReader())
                        {
                            dt.Load(dr0);
                        } // 阅读器资源自动释放
                    } // 命令资源自动释放
                } // 连接自动关闭+资源释放（无论是否异常）

                // 绑定数据到DataGridView并美化
                filterableDataGridView1.DataSource = dt;
                filterableDataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                filterableDataGridView1.ClearSelection();
            }
            catch (MySqlException ex)
            {
                // 数据库专属异常捕获（比如连接失败、SQL语法错）
                MessageBox.Show($"数据库查询出错：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                filterableDataGridView1.DataSource = null; // 清空表格，避免脏数据
            }
            catch (Exception ex)
            {
                // 通用异常捕获，防止程序崩溃
                MessageBox.Show($"操作出错：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                filterableDataGridView1.DataSource = null;
            }
        }
        /// <summary>
        /// 模糊查询
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void Button_Click(object sender, EventArgs e)
        {
            try
            {
                EnableDoubleBuffering(this.filterableDataGridView1);
                DataTable dt = new DataTable();
                string rawTableName = OverHLDesign.Tablename?.Trim();
                // 1. 表名非空校验，避免无效SQL
                if (string.IsNullOrWhiteSpace(rawTableName))
                {
                    filterableDataGridView1.DataSource = null;
                    MessageBox.Show("数据库表名不能为空，无法执行查询！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                // 表名MySQL反引号转义：防标识符注入+避免关键字冲突
                string safeTableName = $"`{rawTableName}`";
                string queryColumn = string.Empty;

                // 2. 根据表名确定查询列，列名也做反引号转义（统一规范，防关键字冲突）
                if (rawTableName == "wire")
                {
                    queryColumn = "`name`"; // 导线：名称列，反引号转义
                }
                else if (rawTableName == "spacer_wire")
                {
                    queryColumn = "`InstallationPlan`"; // 间隔棒：安装方案列，反引号转义
                }
                else
                {
                    queryColumn = "`Model`"; // 其余：型号列，反引号转义
                }

                // 3. 构建安全SQL：模糊查询用@占位符，%通配符写在SQL中，表名/列名用转义后的值
                string strSql = $"SELECT * FROM {safeTableName} WHERE {queryColumn} LIKE CONCAT('%', @SearchValue, '%')";

                // C#7.3 嵌套using管理资源（一个using管一个资源，自动释放，无需手动Close）
                using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    conn.Open();
                    using (MySqlCommand comm = new MySqlCommand(strSql, conn))
                    {
                        // 4. 参数化绑定查询值：彻底杜绝注入，C#7.3适配类型推导
                        object searchValue = string.IsNullOrWhiteSpace(textBox1.Text) ? DBNull.Value : (object)textBox1.Text;
                        comm.Parameters.AddWithValue("@SearchValue", searchValue);

                        using (MySqlDataReader dr0 = comm.ExecuteReader())
                        {
                            dt.Load(dr0);
                        } // 阅读器自动释放
                    } // 命令自动释放
                } // 连接自动关闭+释放

                // 绑定数据并美化表格
                filterableDataGridView1.DataSource = dt;
                filterableDataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                filterableDataGridView1.ClearSelection();
            }
            catch (MySqlException ex)
            {
                // 数据库专属异常捕获，定位更精准
                MessageBox.Show($"数据库查询出错：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                filterableDataGridView1.DataSource = null; // 清空脏数据
            }
            catch (Exception ex)
            {
                // 通用异常捕获，防止程序崩溃
                MessageBox.Show($"操作出错：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                filterableDataGridView1.DataSource = null;
            }
        }

        private void WeatherDG_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            // 自动添加行号程序
            if (e.ColumnIndex < 0 && e.RowIndex >= 0)
            {
                e.Paint(e.ClipBounds, DataGridViewPaintParts.All);
                Rectangle indexrect = e.CellBounds;
                indexrect.Inflate(-2, -2);
                TextRenderer.DrawText(e.Graphics, (e.RowIndex + 1).ToString(), e.CellStyle.Font, indexrect, e.CellStyle.ForeColor, TextFormatFlags.Right);
                e.Handled = true;
            }
        }
        private void Button_weather_Click(object sender, EventArgs e)
        {
            string query = "SELECT * FROM wire WHERE name = @wireName";
            var parameters = new List<MySqlParameter> { new MySqlParameter("@wireName", Wire.Text.Trim()) };
            Conductor wirename = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<Conductor>();
            WeatherCondition weatherS = WeatherCondition.GetWeatherCondition(WeatherName.Text, wirename.coolvalue, Grh.Text, Convert.ToDouble(Hjz.Text));//调用WeatherCondition，这个方法写在模块的weatherCondition里

            Excel.Application xlApp = new Excel.Application();
            if (xlApp == null)
            {
                MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                return;
            }
            Excel.Workbook xlWorkBook = xlApp.Workbooks.Add();
            Excel.Worksheet xlWorkSheet = xlWorkBook.Sheets["Sheet1"];
            xlWorkSheet.Name = "气象条件";


            string[] arrCANS = new string[] { "气象区名称", "地面粗糙度", "导线平均高度(m)", "冰区(轻L；中M；重H)", "导线型号" };

            xlApp.DisplayAlerts = false; // 关闭警告,避免合并单元格的时候跳出提醒框
            for (int i = 0; i <= 4; i++)
            { 
                xlWorkSheet.Cells[i + 1, "B"].Value = arrCANS[i];
                xlWorkSheet.Cells[i + 1, 3].Resize(1, 3).Merge(Type.Missing);
            }

            xlWorkSheet.Cells[1, 3].Value = WeatherName.Text;//气象区名称
            xlWorkSheet.Cells[2, 3].Value = Grh.Text; //地面粗糙度
            xlWorkSheet.Cells[3, 3].Value = Hjz.Text;//导线平均高度
            string str = WeatherName.Text;//气象区名称
            xlWorkSheet.Cells[4, 3].Value = str[str.Length - 1].ToString(); //冰区，也就是H\M\L
            xlWorkSheet.Cells[5, 3].Value = Wire.Text;//导线型号

            xlWorkSheet.Cells[6, 1].Resize(1, 5).Interior.ColorIndex = 3;//填充红色
            xlWorkSheet.Cells[4, 3].Font.ColorIndex = 3;//字体红色
            xlWorkSheet.Cells[7, 3].Resize(5, 1).Font.ColorIndex = 3;//字体红色
            xlWorkSheet.Cells[9, 4].Font.ColorIndex = 3;//字体红色
            xlWorkSheet.Cells[10, 5].Font.ColorIndex = 3;//字体红色

            xlWorkSheet.Cells[6, 1].Value = "序号";
            xlWorkSheet.Cells[6, 2].Value = "工况";
            xlWorkSheet.Cells[6, 3].Value = "气温(℃)";
            xlWorkSheet.Cells[6, 4].Value = "风速(m/s)";
            xlWorkSheet.Cells[6, 5].Value = "覆冰(mm)";

            for (int i = 0; i < 18; i++)
            { 
                xlWorkSheet.Cells[7, 1].Offset(i, 0).Value = i + 1;
                xlWorkSheet.Cells[7, 2].Offset(i, 0).Value = weatherS.calweather[i].name;//工况
                xlWorkSheet.Cells[7, 2].Offset(i, 1).Value = weatherS.calweather[i].Temperature;//气温(℃)
                xlWorkSheet.Cells[7, 2].Offset(i, 2).Value = weatherS.calweather[i].WindSpeed;//风速(m/s)
                xlWorkSheet.Cells[7, 2].Offset(i, 3).Value = weatherS.calweather[i].IceValue;//覆冰(mm)
            }
            xlWorkSheet.Cells[23, 6] = "注：稀有覆冰工况暂取覆冰工况参数，如有需要请自行修改";
            xlWorkSheet.Cells[24, 6] = "注：稀有大风工况暂取大风工况参数，如有需要请自行修改";
            xlWorkSheet.Cells[23, 6].Font.ColorIndex = 3;//字体红色
            xlWorkSheet.Cells[24, 6].Font.ColorIndex = 3;//字体红色
            xlWorkSheet.Cells[26, 1] = "设计人：";
            xlWorkSheet.Cells[26, 2] = Global.Username;
            xlWorkSheet.Cells[27, 1] = "导出时间：";
            xlWorkSheet.Cells[27, 2] = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");// 输出当前日期和时间

            xlWorkSheet.Range["A1:E27"].HorizontalAlignment = Excel.XlVAlign.xlVAlignCenter; //水平居中
            xlWorkSheet.Range["A1:E24"].Borders.LineStyle = Excel.XlLineStyle.xlContinuous;// 设置边框
            xlWorkSheet.Range["B:B"].ColumnWidth = 25;

            xlApp.Visible = true;
            xlWorkSheet = null;
            xlWorkBook = null;
            xlApp = null;
        }

        private void DBscan_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中     
        {
            // 关闭时将界面数据更新到本地Access数据库（ID=2的记录）
            string query = "UPDATE form_weather SET WeatherName = ?, Grh = ?, Hjz = ?, Wire = ? WHERE ID = 2";// 关键：用?作为参数占位符
            try
            {
                using (OleDbConnection conn2 = new OleDbConnection(Global.LocalConnectionString))
                {
                    OleDbCommand cmd = new OleDbCommand(query, conn2);
                    // 注意：AddWithValue的顺序必须和SQL里?的顺序完全一致！
                    cmd.Parameters.AddWithValue("?WeatherName", WeatherName.Text); // 名称可自定义，核心看顺序
                    cmd.Parameters.AddWithValue("?Grh", Grh.Text);
                    cmd.Parameters.AddWithValue("?Hjz", Hjz.Text);
                    cmd.Parameters.AddWithValue("?Wire", Wire.Text);

                    conn2.Open(); // 打开Access数据库连接
                    int result = cmd.ExecuteNonQuery(); // 执行更新，返回受影响行数
                                                        // 可选：验证是否更新成功
                    if (result == 0)
                    {
                        MessageBox.Show("未找到ID=2的记录，数据未更新！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                    // 无需手动Close()：using块会自动释放连接（即使报错）
                }
            }
            catch (Exception ex)
            {
                // 异常处理：避免数据库报错导致窗体关闭失败
                MessageBox.Show($"数据保存失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                e.Cancel = false; // 即使报错，仍允许关闭窗体（可根据需求改为true，禁止关闭）
            }
        }

        private void button2_Click(object sender, EventArgs e)//还原
        {
            string query = "";
            if (OverHLDesign.Tablename == "weather")//气象区参数查询界面
                query = Query_weather;
            if (OverHLDesign.Tablename == "wire")//导线参数查询界面
                query = Query_wire;
            if (OverHLDesign.Tablename == "insulator_string")//金具串参数查询界面
                query = Query_insulator_string;
            if (OverHLDesign.Tablename == "insulator")//绝缘子参数查询界面
                query = Query_insulator;
            if (OverHLDesign.Tablename == "hardware_protective")//防护金具参数查询界面
                query = Query_hardware_protective;
            if (OverHLDesign.Tablename == "hardware_totower")//连塔金具参数查询界面
                query = Query_hardware_totower;
            if (OverHLDesign.Tablename == "hardware_adjlength")//调长金具参数查询界面
                query = Query_hardware_adjlength;
            if (OverHLDesign.Tablename == "ground_device")//接地装置参数查询界面
                query = Query_ground_device;
            if (OverHLDesign.Tablename == "spacer_wire")//接地装置参数查询界面
                query = Query_spacer_wire;
            DataGridViewHelper.CloudToFDGV(query, OverHLDesign.Tablename, filterableDataGridView1);
        }
        /// <summary>
        /// 打开双缓冲区
        /// </summary>
        /// <param name="dataGridView"></param>
        public static void EnableDoubleBuffering(FilterableDataGridView dataGridView)
        {
            if (dataGridView == null)
                throw new ArgumentNullException(nameof(dataGridView), "DataGridView 控件未初始化");
            // 获取 DataGridView 类型
            Type type = typeof(FilterableDataGridView);

            // 获取 DoubleBuffered 属性
            PropertyInfo pi = type.GetProperty("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic);

            // 设置 DoubleBuffered 属性为 true
            pi.SetValue(dataGridView, true, null);
        }
        public static void AddRowNumbers(FilterableDataGridView dataGridView)
        {
            if (dataGridView == null)
                throw new ArgumentNullException(nameof(dataGridView), "DataGridView 不能为空");

            // 1. 设置行头宽度（足够显示3-4位行号，避免拥挤）
            dataGridView.RowHeadersWidth = 60;
            dataGridView.RowHeadersWidthSizeMode = DataGridViewRowHeadersWidthSizeMode.DisableResizing; // 禁止用户调整行头宽度

            // 2. 绑定 CellPainting 事件（绘制行号）
            dataGridView.CellPainting -= FilterableDataGridView_CellPainting; // 先解绑避免重复绑定
            dataGridView.CellPainting += FilterableDataGridView_CellPainting;

            // 3. 绑定 RowStateChanged 事件（筛选/数据变更后强制刷新行号）
            dataGridView.RowStateChanged -= FilterableDataGridView_RowStateChanged;
            dataGridView.RowStateChanged += FilterableDataGridView_RowStateChanged;
        }
        /// <summary>
        /// 行号绘制核心逻辑
        /// </summary>
        private static void FilterableDataGridView_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            var dataGridView = sender as FilterableDataGridView;
            if (dataGridView == null) return;

            // 仅处理行头列（ColumnIndex < 0）且非表头行（RowIndex >= 0）
            if (e.ColumnIndex < 0 && e.RowIndex >= 0)
            {
                // 绘制默认行头背景
                e.Paint(e.ClipBounds, DataGridViewPaintParts.Background | DataGridViewPaintParts.Border);

                // 计算行号绘制区域
                Rectangle drawRect = new Rectangle(
                    e.CellBounds.X + 2,
                    e.CellBounds.Y + 2,
                    e.CellBounds.Width - 4,
                    e.CellBounds.Height - 4
                );

                // 设置行号样式（兼容旧版C#，替换??运算符）
                Font font = e.CellStyle.Font;
                if (font == null)
                {
                    font = dataGridView.Font; // 如果单元格字体为空，使用表格默认字体
                }

                Color foreColor = e.CellStyle.ForeColor;
                // 注意：Color.Empty是颜色的默认值，而非null
                if (foreColor == Color.Empty)
                {
                    foreColor = dataGridView.ForeColor; // 如果单元格前景色未设置，使用表格默认前景色
                }

                // 绘制行号
                string rowNumber = (e.RowIndex + 1).ToString();
                TextRenderer.DrawText(
                    e.Graphics,
                    rowNumber,
                    font,
                    drawRect,
                    foreColor,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Right
                );
                e.Handled = true;
            }
        }

        /// <summary>
        /// 行状态变更时刷新行号（筛选/添加/删除行后触发）
        /// </summary>
        private static void FilterableDataGridView_RowStateChanged(object sender, DataGridViewRowStateChangedEventArgs e)
        {
            var dataGridView = sender as FilterableDataGridView;
            if (dataGridView != null)
            {
                // 刷新行头区域（左列行号区域）
                dataGridView.Invalidate(new Rectangle(0, 0, dataGridView.RowHeadersWidth, dataGridView.Height));
            }
        }

        private void LoadTreeViewData(string tableName)
        {
            // 从数据库加载voltage和Type数据并构建树结构
            DataTable dataTable = new DataTable();
            using (var conn = new MySqlConnection(Global.SQLConnectionString))
            {
                try
                {
                    // 1. 表名非空校验：避免拼接无效SQL
                    string rawTableName = tableName?.Trim();
                    if (string.IsNullOrWhiteSpace(rawTableName))
                    {
                        MessageBox.Show("数据库表名不能为空，无法加载树节点数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    // 2. 表名+列名 用MySQL反引号`转义：防标识符注入+避免关键字冲突
                    string safeTableName = $"`{rawTableName}`"; // 表名转义
                                                                // 列名统一转义，避免关键字冲突，规范写法
                                                                // 新增：第四层Structuralstrength - 查询添加Structuralstrength列
                    string treeQuery = $"SELECT DISTINCT `voltage`, `Type`, `wire`, `Structuralstrength` FROM {safeTableName} ORDER BY `voltage`";

                    conn.Open();
                    MySqlDataAdapter adapter = new MySqlDataAdapter(treeQuery, conn);
                    adapter.Fill(dataTable);

                    // 构建树节点
                    Dictionary<string, TreeNode> voltageNodes = new Dictionary<string, TreeNode>();
                    Dictionary<string, TreeNode> wireNodes = new Dictionary<string, TreeNode>();
                    // 新增：第四层Structuralstrength - 新增Type节点字典，管理三级节点，避免重复创建
                    Dictionary<string, TreeNode> typeNodes = new Dictionary<string, TreeNode>();

                    foreach (DataRow row in dataTable.Rows)
                    {
                        string voltage = row["voltage"].ToString();
                        string wire = row["wire"].ToString();
                        string type = row["Type"].ToString();
                        // 新增：第四层Structuralstrength - 获取Structuralstrength值
                        string structuralstrength = row["Structuralstrength"].ToString();
                        // 过滤空值：避免创建空的第四层节点（可选，根据业务需求决定是否保留）
                        if (string.IsNullOrWhiteSpace(structuralstrength)) continue;

                        // 确保电压等级父节点存在（一级：Voltage）
                        string voltageKey = voltage;
                        if (!voltageNodes.ContainsKey(voltageKey))
                        {
                            TreeNode voltageNode = new TreeNode(voltage);
                            voltageNode.Tag = $"V|{voltage}"; // 标记为电压节点
                            voltageNodes[voltageKey] = voltageNode;
                            treeView1.Nodes.Add(voltageNode);
                        }

                        // 确保 wire 子节点存在（二级：wire）
                        string wireKey = $"{voltage}|{wire}";
                        if (!wireNodes.ContainsKey(wireKey))
                        {
                            TreeNode wireNode = new TreeNode(wire);
                            wireNode.Tag = $"W|{voltage}|{wire}"; // 标记为 wire 节点
                            wireNodes[wireKey] = wireNode;
                            voltageNodes[voltageKey].Nodes.Add(wireNode);
                        }

                        // 新增：第四层Structuralstrength - 确保 Type 孙节点存在（三级：Type），避免重复创建
                        string typeKey = $"{voltage}|{wire}|{type}";
                        if (!typeNodes.ContainsKey(typeKey))
                        {
                            TreeNode typeNode = new TreeNode(type);
                            typeNode.Tag = $"W|{voltage}|{wire}|{type}"; // 标记为 Type 节点
                            typeNodes[typeKey] = typeNode;
                            wireNodes[wireKey].Nodes.Add(typeNode);
                        }

                        // 新增：第四层Structuralstrength - 添加Structuralstrength曾孙节点（四级）
                        TreeNode strengthNode = new TreeNode($"{structuralstrength}kN");
                        // 四层Tag格式：W|电压|导线|类型|结构强度，保持原有标记规则
                        strengthNode.Tag = $"W|{voltage}|{wire}|{type}|{structuralstrength}";
                        typeNodes[typeKey].Nodes.Add(strengthNode);
                    }

                    // 展开所有父节点
                    foreach (TreeNode node in treeView1.Nodes)
                    {
                        node.Expand();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"数据加载错误: {ex.Message}");
                }
            }
        }
        private void SelectFirstTreeNode()
        {
            // 确保TreeView有足够的节点层级
            if (treeView1.Nodes.Count == 0) return;

            TreeNode firstVoltageNode = treeView1.Nodes[0];
            if (firstVoltageNode.Nodes.Count == 0) return;

            TreeNode firstWireNode = firstVoltageNode.Nodes[0];
            if (firstWireNode.Nodes.Count == 0) return;

            TreeNode firstTypeNode = firstWireNode.Nodes[0];
            // 新增：第四层Structuralstrength - 校验三级节点是否有子节点（第四层）
            if (firstTypeNode.Nodes.Count == 0) return;

            // 新增：第四层Structuralstrength - 默认选中第四层第一个节点
            TreeNode firstStrengthNode = firstTypeNode.Nodes[0];

            // 手动触发节点选择事件，应用筛选
            treeView1.SelectedNode = firstStrengthNode;
            TreeViewEventArgs args = new TreeViewEventArgs(
                firstStrengthNode,
                TreeViewAction.ByMouse
            );
            treeView1_AfterSelect(treeView1, args);
        }


        // TreeView选择事件处理方法 - 用于筛选DataGridView数据
        private void treeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {
            if (filterableDataGridView1.DataSource is DataTable dataTable)
            {
                // 清除之前的筛选
                dataTable.DefaultView.RowFilter = "";

                if (string.IsNullOrEmpty(e.Node.Tag?.ToString()))
                    return;

                // 解析节点标记
                string[] tagParts = e.Node.Tag.ToString().Split('|');
                if (tagParts.Length < 2)
                    return;

                // 根据节点类型和层级应用不同的筛选条件
                switch (tagParts[0])
                {
                    // 电压节点(V) - 第一级
                    case "V":
                        if (tagParts.Length >= 2)
                        {
                            string voltage = tagParts[1];
                            dataTable.DefaultView.RowFilter =
                                $"voltage = '{voltage.Replace("'", "''")}'";
                        }
                        break;

                    // 导线/类型/结构强度节点(W) - 第二/三/四级
                    case "W":
                        // 第二级节点(voltage + wire)
                        if (tagParts.Length == 3)
                        {
                            string voltage = tagParts[1];
                            string wire = tagParts[2];
                            dataTable.DefaultView.RowFilter =
                                $"voltage = '{voltage.Replace("'", "''")}' AND wire = '{wire.Replace("'", "''")}'";
                        }
                        // 第三级节点(voltage + wire + Type)
                        else if (tagParts.Length == 4)
                        {
                            string voltage = tagParts[1];
                            string wire = tagParts[2];
                            string type = tagParts[3];
                            dataTable.DefaultView.RowFilter =
                                $"voltage = '{voltage.Replace("'", "''")}' AND wire = '{wire.Replace("'", "''")}' AND Type = '{type.Replace("'", "''")}'";
                        }
                        // 新增：第四层Structuralstrength - 四层节点(voltage + wire + Type + Structuralstrength)
                        else if (tagParts.Length == 5)
                        {
                            string voltage = tagParts[1];
                            string wire = tagParts[2];
                            string type = tagParts[3];
                            string structuralstrength = tagParts[4];
                            // 拼接四层筛选条件，单引号转义防注入
                            dataTable.DefaultView.RowFilter =
                                $"voltage = '{voltage.Replace("'", "''")}' AND wire = '{wire.Replace("'", "''")}' AND Type = '{type.Replace("'", "''")}' AND Structuralstrength = '{structuralstrength.Replace("'", "''")}'";
                        }
                        break;
                }
            }
        }
    }

    /// <summary>
    /// 可在表头行过滤需要内容，自定义的DataGridView控件
    /// </summary>
    public class FilterableDataGridView : DataGridView
    {
        private DataTable _originalData;  // 原始数据副本
        private readonly Dictionary<string, List<object>> _filterOptions = new Dictionary<string, List<object>>();  // 各列筛选选项
        private readonly Dictionary<string, object> _currentFilters = new Dictionary<string, object>();  // 当前应用的筛选条件
        private PopupFilter _filterPopup;  // 筛选弹出窗口
        private string _currentFilterColumn;  // 当前正在筛选的列名


        public FilterableDataGridView()
        {
            AutoGenerateColumns = false;  // 禁止自动生成列
            AllowUserToAddRows = false;   // 禁止用户添加行
            // 注册事件处理
            CellMouseClick += DataGridView_CellMouseClick;
            ColumnHeaderMouseClick += DataGridView_ColumnHeaderMouseClick;
        }

        // 处理单元格点击（主要是表头区域）
        private void DataGridView_CellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.RowIndex != -1 || e.ColumnIndex < 0) return;  // 只处理表头点击
            HandleHeaderClick(e.ColumnIndex);
        }

        // 处理列标题点击
        private void DataGridView_ColumnHeaderMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.RowIndex != -1 || e.ColumnIndex < 0) return;
            HandleHeaderClick(e.ColumnIndex);
        }

        // 处理表头点击事件
        private void HandleHeaderClick(int columnIndex)
        {
            if (_originalData == null || _originalData.Rows.Count == 0) return;

            var columnName = Columns[columnIndex].Name;
            if (!_filterOptions.ContainsKey(columnName)) return;  // 跳过无筛选选项的列

            // 关闭已打开的弹出窗口
            if (_filterPopup != null && _filterPopup.Visible) _filterPopup.Close();

            // 获取当前筛选值（如果有）
            object currentValue = null;
            if (_currentFilters.ContainsKey(columnName)) currentValue = _currentFilters[columnName];

            // 创建并显示筛选弹窗
            _currentFilterColumn = columnName;
            _filterPopup = new PopupFilter(this, columnName, _filterOptions[columnName], currentValue);

            // 计算弹出位置（列头下方）
            Rectangle headerRect = GetCellDisplayRectangle(columnIndex, -1, true);
            _filterPopup.Show(this, new Point(headerRect.Left, headerRect.Bottom));
        }

        // 设置数据源（核心初始化方法）
        public void SetDataSource(DataTable data)
        {
            if (data == null)
            {
                _originalData = new DataTable();
                DataSource = _originalData;  // 重置为空表
                return;
            }

            _originalData = data.Copy();  // 保存原始数据副本
            DataSource = _originalData.Copy();  // 初始显示全部数据
            InitializeColumns();      // 初始化列
            CollectFilterOptions();  // 收集筛选选项
        }

        // 初始化列（根据原始数据创建列）
        private void InitializeColumns()
        {
            Columns.Clear();

            if (_originalData == null || _originalData.Columns.Count == 0)
                return;

            foreach (DataColumn column in _originalData.Columns)
            {
                var col = new DataGridViewTextBoxColumn
                {
                    HeaderText = column.ColumnName,  // 列标题
                    Name = column.ColumnName,        // 列名（唯一标识）
                    DataPropertyName = column.ColumnName,  // 数据绑定属性
                    Width = 150,
                    SortMode = DataGridViewColumnSortMode.Automatic  // 启用排序
                };

                // 设置列头样式（指示可筛选）
                col.HeaderCell.Style.BackColor = Color.LightGray;
                col.HeaderCell.ToolTipText = "点击筛选";
                Columns.Add(col);
            }
        }

        // 收集各列不重复值作为筛选选项
        private void CollectFilterOptions()
        {
            _filterOptions.Clear();
            if (_originalData == null) return;

            foreach (DataColumn column in _originalData.Columns)
            {
                // 跳过二进制类型列（如图片）
                if (column.DataType == typeof(byte[]))
                {
                    _filterOptions[column.ColumnName] = new List<object>();
                    continue;
                }

                // 获取当前列的所有不重复值
                var distinctValues = _originalData.AsEnumerable()
                    .Select(r => r[column.ColumnName])            // 选择列值
                    .Where(v => v != DBNull.Value && v != null)   // 过滤空值
                    .Distinct()                                   // 去重
                    .OrderBy(v => v.ToString())                   // 排序
                    .ToList();

                _filterOptions[column.ColumnName] = distinctValues;
            }
        }

        // 应用筛选条件
        public void ApplyFilter(string columnName, object filterValue)
        {
            // "清除筛选" 处理
            if (filterValue == null || (filterValue is string s && s == "清除筛选"))
            {
                _currentFilters.Remove(columnName);
            }
            else  // 添加/更新筛选条件
            {
                _currentFilters[columnName] = filterValue;
            }

            ApplyFilters();  // 应用所有筛选
        }

        // 应用当前所有筛选条件
        private void ApplyFilters()
        {
            if (_originalData == null) return;
            var filteredData = _originalData.Clone();  // 克隆表结构
            try
            {
                if (_currentFilters.Count > 0)
                {
                    // 生成筛选表达式
                    string filterExpression = GetFilterExpression();
                    // 在原始数据上筛选
                    DataRow[] filteredRows = _originalData.Select(filterExpression);

                    // 导入筛选结果
                    foreach (DataRow row in filteredRows)
                    {
                        filteredData.ImportRow(row);
                    }
                }
                else  // 无筛选条件时显示全部数据
                {
                    foreach (DataRow row in _originalData.Rows)
                    {
                        filteredData.ImportRow(row);
                    }
                }

                DataSource = filteredData;  // 绑定筛选后数据
            }
            catch (Exception ex)
            {
                MessageBox.Show($"筛选出错: {ex.Message}");
            }
        }

        // 生成SQL风格的筛选表达式
        private string GetFilterExpression()
        {
            List<string> expressions = new List<string>();

            foreach (var filter in _currentFilters)
            {
                if (filter.Value == null) continue;

                string value = filter.Value.ToString();
                Type dataType = _originalData.Columns[filter.Key].DataType;

                // 处理SQL注入转义
                if (value.Contains("'")) value = value.Replace("'", "''");

                // 根据数据类型生成不同的表达式
                if (dataType == typeof(string) || dataType == typeof(DateTime))
                {
                    expressions.Add($"[{filter.Key}] = '{value}'");
                }
                else if (dataType == typeof(int) || dataType == typeof(decimal) ||
                         dataType == typeof(double) || dataType == typeof(float))
                {
                    expressions.Add($"[{filter.Key}] = {value}");
                }
                else if (dataType == typeof(bool))
                {
                    expressions.Add($"[{filter.Key}] = {value}");
                }
                else
                {
                    expressions.Add($"[{filter.Key}] = '{value}'");
                }
            }

            return string.Join(" AND ", expressions);  // 组合多个条件
        }
    }

    /// <summary>
    /// 筛选条件弹出窗口
    /// </summary>
    public class PopupFilter : ToolStripDropDown
    {
        private readonly FilterableDataGridView _grid;  // 关联的DataGridView
        private readonly string _columnName;            // 当前列名
        private readonly ListBox _listBox;              // 选项列表框
        private readonly object _currentFilter;         // 当前筛选值
        public PopupFilter(FilterableDataGridView grid, string columnName,List<object> items, object currentFilter)
        {
            _grid = grid;
            _columnName = columnName;
            _currentFilter = currentFilter;

            // 窗口样式设置
            AutoSize = false;
            Margin = Padding.Empty;
            Padding = new Padding(1);
            BackColor = SystemColors.Control;
            Renderer = new ToolStripProfessionalRenderer();

            // 初始化列表框
            _listBox = new ListBox
            {
                BorderStyle = BorderStyle.FixedSingle,
                DrawMode = DrawMode.OwnerDrawFixed,  // 自定义绘制
                ItemHeight = 22,
                Font = SystemFonts.DefaultFont,
                BackColor = SystemColors.Window,
                ForeColor = SystemColors.WindowText,
                IntegralHeight = false
            };

            // 添加筛选选项
            foreach (var item in items) _listBox.Items.Add(item);
            _listBox.Items.Add("清除筛选");  // 添加清除选项

            // 动态设置弹窗尺寸
            int itemCount = _listBox.Items.Count;
            int maxHeight = 300;
            int height = Math.Min(itemCount * _listBox.ItemHeight + 2, maxHeight);
            int width = grid.Columns[columnName].Width - 2;  // 适配列宽

            _listBox.Size = new Size(width, height);

            // 事件注册
            _listBox.DrawItem += ListBox_DrawItem;
            _listBox.MouseClick += ListBox_MouseClick;
            _listBox.KeyDown += ListBox_KeyDown;

            // 将列表框添加到弹窗
            var host = new ToolStripControlHost(_listBox)
            {
                Margin = Padding.Empty,
                Padding = Padding.Empty,
                AutoSize = false,
                Size = new Size(width, height)
            };

            Items.Add(host);
            Size = new Size(width, height);
        }

        // 自定义列表项绘制
        private void ListBox_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            e.DrawBackground();
            bool isSelected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            bool isClearOption = _listBox.Items[e.Index].ToString() == "清除筛选";

            // 设置不同状态的颜色
            Color backColor = isSelected ? SystemColors.Highlight : SystemColors.Window;
            Color foreColor = isSelected ? SystemColors.HighlightText :
                              isClearOption ? Color.Red : SystemColors.WindowText;

            // 绘制背景
            using (var brush = new SolidBrush(backColor))
            {
                e.Graphics.FillRectangle(brush, e.Bounds);
            }

            // 绘制文本
            string text = _listBox.Items[e.Index].ToString();
            using (var textBrush = new SolidBrush(foreColor))
            {
                e.Graphics.DrawString(text, _listBox.Font, textBrush,
                    new Rectangle(e.Bounds.X + 2, e.Bounds.Y, e.Bounds.Width - 4, e.Bounds.Height),
                    new StringFormat { LineAlignment = StringAlignment.Center });
            }

            // 在当前筛选项旁显示勾选标记
            if (!isClearOption &&  _currentFilter != null &&  _currentFilter.Equals(_listBox.Items[e.Index]))
            {
                ControlPaint.DrawMenuGlyph(e.Graphics,
                    new Rectangle(e.Bounds.Right - 22, e.Bounds.Top + (e.Bounds.Height - 16) / 2, 16, 16),
                    MenuGlyph.Checkmark);
            }

            e.DrawFocusRectangle();
        }

        // 处理列表项鼠标点击
        private void ListBox_MouseClick(object sender, MouseEventArgs e)
        {
            int index = _listBox.IndexFromPoint(e.Location);
            if (index < 0) return;
            var selectedValue = _listBox.Items[index];
            _grid.ApplyFilter(_columnName, selectedValue);  // 应用筛选
            Close();  // 关闭弹窗
        }

        // 处理键盘事件
        private void ListBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter && _listBox.SelectedIndex >= 0)
            {
                var selectedValue = _listBox.SelectedItem;
                _grid.ApplyFilter(_columnName, selectedValue);
                Close();
            }
            else if (e.KeyCode == Keys.Escape)  // ESC键关闭弹窗
            {Close();}
        }
    }

}

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using MySql.Data.MySqlClient;
using Excel = Microsoft.Office.Interop.Excel;
using DevExpress.XtraEditors;
using System.Data.OleDb;//连接本地access数据库需要使用这个命名空间
using OHLD.Model;
using OHLD.Model.Structure;
using OHLD.Common;

namespace OHLD.UI
{
    public partial class MechanicsGeneral : Form
    { 
        public MechanicsGeneral()
        {
            InitializeComponent();
            DataGridViewHelper.EnableDoubleBuffering(this.dataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.EnableDoubleBuffering(this.dataGridView2);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.AddRowNumbers(this.dataGridView1);//datagridview添加行号
            DataGridViewHelper.AddRowNumbers(this.dataGridView2);//datagridview添加行号

            //Hjz0.ValueChanged += new EventHandler(Hjz0_ValueChanged);
            //Hjzb.ValueChanged += new EventHandler(Hjzb_ValueChanged);
        }
        private bool isLoading = false;//用于界面初始化阶段避免触发其他combobox的值改变事件

        private void MechanicsGeneral_Load(object sender, EventArgs e)
        {
            isLoading = true;
            wirename.DropDownStyle = ComboBoxStyle.DropDownList;//让这个控件只读，避免操作人员乱写
            Bwirename.DropDownStyle = ComboBoxStyle.DropDownList;//让这个控件只读，避免操作人员乱写
            Weathername.DropDownStyle = ComboBoxStyle.DropDownList;//让这个控件只读，避免操作人员乱写
            defines.DropDownStyle = ComboBoxStyle.DropDownList;//让这个控件只读，避免操作人员乱写
            Grh0.DropDownStyle = ComboBoxStyle.DropDownList;//让这个控件只读，避免操作人员乱写

            // 连接云端数据库wire表，将其中型号赋值给wirename\Bwirename的Combobox
            string query = "SELECT DISTINCT name FROM wire";
            Common.MySqlHelper.FillComboBoxFromMySql(query, wirename, "name", Global.SQLConnectionString);
            Common.MySqlHelper.FillComboBoxFromMySql(query, Bwirename, "name", Global.SQLConnectionString);
            // 连接云端数据库weather表，将其中“气象区名称”赋值给Weathername的Combobox
            query = "SELECT DISTINCT WeatherName FROM weather";
            Common.MySqlHelper.FillComboBoxFromMySql(query, Weathername, "WeatherName", Global.SQLConnectionString);

            everydaytension.Minimum = 1;//设置安全裕度最大最小值
            everydaytension.Maximum = 100;

            Hjz0.Minimum = 5;//设置线对地平均高度最大最小值
            Hjz0.Maximum = 500;
            BHjz0.Minimum = 5;//设置地线对地平均高度最大最小值
            BHjz0.Maximum = 500;
            ds1.Minimum = 5;//设置最小代表档距最大最小值
            ds1.Maximum = 2000;
            ds2.Minimum = 5;//设置最大代表档距最大最小值
            ds2.Maximum = 2000;
            dsstep.Minimum = 1;//设置代表档距步长最大最小值
            dsstep.Maximum = 50;


            Hjzc.Minimum = 5;//设置下相对地平均高度最大最小值
            Hjzc.Maximum = 500;
            Hjzb.Minimum = Hjzc.Value;//设置中相对地平均高度最大最小值
            Hjzb.Maximum = 500;
            Hjza.Minimum = Hjzc.Value;//设置上相对地平均高度最大最小值
            Hjza.Maximum = 500;
            dataGridView1.ColumnCount = 4; // 设置dataGridView1列数
            dataGridView1.RowCount = 18; // 设置dataGridView1行数

            T01.Minimum = -50;//设置起始温度最大最小值
            T01.Maximum = 60;
            T02.Minimum = T01.Value;//设置终止温度最大最小值
            T02.Maximum = 60;
            Tstep.Minimum = 1;//设置温度步长最大最小值
            Tstep.Maximum = 10;

            Fbpercent.Minimum = 1;//设置覆冰验算最大张力百分数最大最小值
            Fbpercent.Maximum = 100;

            LineType.Items.Add("一般线路");
            LineType.Items.Add("大跨越");

            defines.Items.Add("1");
            defines.Items.Add("2");
            defines.Items.Add("3");
            defines.Items.Add("4");

            Grh0.Items.Add("A");
            Grh0.Items.Add("B");
            Grh0.Items.Add("C");
            Grh0.Items.Add("D");

            // 连接本地数据库form_wire表填，写入工程基本参数
            query = "SELECT * FROM form_wire WHERE ID = 2";
            MechanicsGF mechanicsGF = Global.dbProject.GetDataTable(query, null).ToSingleModel<MechanicsGF>();          
            wirename.Text = mechanicsGF.wirename.ToString();//导线型号
            Hjz0.Text = mechanicsGF.Hjz0.ToString();//线对地平均高度
            fsafety.Text = mechanicsGF.fsafety.ToString();//线设计安全系数
            everydaytension.Text = mechanicsGF.everydaytension.ToString();//线平均运行张力

            ds1.Text = mechanicsGF.ds1.ToString();//最小代表档距
            ds2.Text = mechanicsGF.ds2.ToString();//最大代表档距
            dsstep.Text = mechanicsGF.dsstep.ToString();//计算步长

            Bwirename.Text = mechanicsGF.Bwirename.ToString();//地线型号
            BHjz0.Text = mechanicsGF.BHjz0.ToString();//地线对地平均高度
            ls.Text = mechanicsGF.ls.ToString();//导地线水平距离
            lh.Text = mechanicsGF.lh.ToString();//导地线垂直距离
            defines.Text = mechanicsGF.defines.ToString();//导地线配合公式
            LineType.Text = mechanicsGF.LineType.ToString();//线路类型
            Hjzc.Text = mechanicsGF.Hjzc.ToString();//下相导线对地平均高度
            Hjzb.Text = mechanicsGF.Hjzb.ToString();//中相导线对地平均高度
            Hjza.Text = mechanicsGF.Hjza.ToString();//上相导线对地平均高度
            Grh0.Text = mechanicsGF.Grh0.ToString();//地面粗糙度
            Weathername.Text = mechanicsGF.Weathername.ToString();//气象区名称
            T01.Text = mechanicsGF.T01.ToString();//最低架线温度
            T02.Text = mechanicsGF.T02.ToString();//最高架线温度
            Tstep.Text = mechanicsGF.Tstep.ToString();//架线温度步长
            Fbpercent.Text = mechanicsGF.Fbpercent.ToString();//最大张力百分数
            Fbtemp.Text = mechanicsGF.Fbtemp.ToString();//覆冰验算温度
            Fbwind.Text = mechanicsGF.Fbwind.ToString();//覆冰验算风速

            int[] widthdata = { 90, 85, 85, 85 };// 设置dataGridView1的列宽
            for (int i = widthdata.Length - 1; i >= 0; i--)
            {dataGridView1.Columns[i].Width = widthdata[i];}

            foreach (DataGridViewColumn column in dataGridView1.Columns)// 设置列头单元格的样式
            {                
                DataGridViewCellStyle headerStyle = new DataGridViewCellStyle();
                headerStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; // 设置文字居中
                column.HeaderCell.Style = headerStyle;
            }
            dataGridView1.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;//居中对齐
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; // 设置行交替色
            // 为每一列设置名称
            dataGridView1.Columns[0].HeaderCell.Value = "工况";
            dataGridView1.Columns[1].HeaderCell.Value = "气温(℃)";
            dataGridView1.Columns[2].HeaderCell.Value = "风速(m/s)";
            dataGridView1.Columns[3].HeaderCell.Value = "覆冰(mm)";

            // 5 连接本地数据库，填写dataGridView2相关参数
            query = "SELECT * FROM loadweather";
            List<string> DG_ProjDataHeader = new List<string> { "工况", "气温(℃)", "风速(m/s)", "覆冰(mm)", "计算高度(m)" };
            int Col = 5;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, DG_ProjDataHeader, Col, dataGridView2);
            foreach (DataGridViewColumn column in dataGridView2.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }
            int[] widthdata1 = { 90, 85, 85, 85, 95 };// 设置dataGridView2的列宽
            for (int i = widthdata1.Length - 1; i >= 0; i--)
            {
                dataGridView2.Columns[i].Width = widthdata1[i];
            }

            query = "SELECT * FROM wire WHERE name = @name";//查询导地线参数
            var parameters = new List<MySqlParameter> { new MySqlParameter("@name", wirename.Text.Trim()) };
            Conductor conductor = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<Conductor>();
            // 输出查询结果
            dxjm.Text = conductor.area.ToString();//截面积mm2
            wire_diameter.Text = conductor.diameter.ToString();//直径mm
            RTS.Text = conductor.RTS.ToString();//拉断力N
            wire_weight.Text = conductor.weight.ToString();//单位质量kg/m
            elas.Text = conductor.elas.ToString();//弹性模量
            alpha.Text = conductor.alpha.ToString();//温度膨胀系数1/℃
            linef.Text = conductor.linef.ToString();//新线系数
            coolvalue.Text = conductor.coolvalue.ToString();//新线降温值

            query = "SELECT * FROM wire WHERE name = @Bwirename";//查询导地线参数
            parameters = new List<MySqlParameter> { new MySqlParameter("@Bwirename", Bwirename.Text.Trim()) };
            conductor = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<Conductor>();
            // 输出查询结果
            Bdxjm.Text = conductor.area.ToString();//截面积mm2
            Bwire_diameter.Text = conductor.diameter.ToString();//直径mm
            BRTS.Text = conductor.RTS.ToString();//拉断力N
            Bwire_weight.Text = conductor.weight.ToString();//单位质量kg/m
            Belas.Text = conductor.elas.ToString();//弹性模量
            Balpha.Text = conductor.alpha.ToString();//温度膨胀系数1/℃
            Blinef.Text = conductor.linef.ToString();//新线系数
            Bcoolvalue.Text = conductor.coolvalue.ToString();//新线降温值

            TowerLoad_checkBox.Checked = true;//默认复选框都是选择状态
            WindSide_checkBox.Checked = true;
            Definejx.Checked = true;
            Definefb.Checked = true;
            CooperateCal_checkBox.Checked = true;
            if (Global.CalPara.CodeVersion == "DLT 5582-2020") // 如果采用新国标DLT 5582-2020计算
                NewVersion.Checked = true;
            else
                OldVersion.Checked = true;
            NewDATA1();
            //NewDATA2();
            isLoading = false;// 初始化完成
        }

        private void wirename_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            // 连接云端数据库wire表，将其中型号赋值给wirename的Combobox
            string query = "SELECT * FROM wire WHERE name = @name";//查询导地线参数
            var parameters = new List<MySqlParameter> { new MySqlParameter("@name", wirename.Text.Trim()) };
            Conductor conductor = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<Conductor>();
            // 输出查询结果
            dxjm.Text = conductor.area.ToString();//截面积mm2
            wire_diameter.Text = conductor.diameter.ToString();//直径mm
            RTS.Text = conductor.RTS.ToString();//拉断力N
            wire_weight.Text = conductor.weight.ToString();//单位质量kg/m
            elas.Text = conductor.elas.ToString();//弹性模量
            alpha.Text = conductor.alpha.ToString();//温度膨胀系数1/℃
            linef.Text = conductor.linef.ToString();//新线系数
            coolvalue.Text = conductor.coolvalue.ToString();//新线降温值

            NewDATA1();
            NewDATA2();
        }

        private void Bwirename_SelectedIndexChanged(object sender, EventArgs e)
        {
            // 连接云端数据库wire表，将其中型号赋值给Bwirename的Combobox
            if (isLoading) return;//仅用来防止在初始化时触发事件
            string query = "SELECT * FROM wire WHERE name = @name";
            using (MySqlConnection connection01 = new MySqlConnection(Global.SQLConnectionString))
            {
                MySqlCommand comm01 = new MySqlCommand(query, connection01);
                try
                {
                    connection01.Open();
                    comm01.Parameters.AddWithValue("@name", Bwirename.Text);
                    using (MySqlDataReader dr1 = comm01.ExecuteReader())
                    {
                        while (dr1.Read())
                        {
                            // 输出查询结果
                            Bdxjm.Text = dr1["area"].ToString();//截面积mm2
                            Bwire_diameter.Text = dr1["diameter"].ToString();//直径mm
                            BRTS.Text = dr1["RTS"].ToString();//拉断力N
                            Bwire_weight.Text = dr1["weight"].ToString();//单位质量kg/m
                            Belas.Text = dr1["elas"].ToString();//弹性模量
                            Balpha.Text = dr1["alpha"].ToString();//温度膨胀系数1/℃
                            Blinef.Text = dr1["linef"].ToString();//新线系数
                            Bcoolvalue.Text = dr1["coolvalue"].ToString();//新线降温值℃
                        }
                    }
                }
                catch (MySqlException ex11)
                {
                    Console.WriteLine(ex11.Message);
                }
                finally
                {
                    comm01.Cancel(); // 在close前调用cancel,防止数据库连接超时报错！！！
                }
            }
        }
        private void ds1_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            ds2.Minimum = ds1.Value;//最小代表档距确定后，最大代表档距必须不小于它
        }
        private void ds2_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            ds1.Maximum = ds2.Value;//最小代表档距确定后，最大代表档距必须不小于它
        }
        private void Hjzc_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            Hjza.Minimum = Hjzc.Value;
            Hjzb.Minimum = Hjzc.Value;
        }
        private void T01_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            T02.Minimum = T01.Value;//设置终止温度最大最小值
            T02.Maximum = 60;
        }
        private void T02_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            T01.Minimum = -50;//设置终止温度最大最小值
            T01.Maximum = T02.Value;
        }

        private void button1_Click(object sender, EventArgs e)//这个按钮用于将数据保存到本地数据库里
        {
            string query = "UPDATE form_wire SET " +
                "wireName = @wirename," +
                "Hjz0 = @Hjz0," +
                "fsafety = @fsafety," +
                "everydaytension = @everydaytension," +
                "ds1 = @ds1," +
                "ds2 = @ds2," +
                "dsstep = @ds0," +
                "Bwirename = @Bwirename," +
                "BHjz0 = @BHjz0," +
                "ls = @ls," +
                "lh = @lh," +
                "defines = @defines," +
                "LineType = @LineType," +
                "Hjza = @Hjza," +
                "Hjzb = @Hjzb," +
                "Hjzc = @Hjzc," +
                "Weathername = @Weathername," +
                "Grh0 = @Grh," +
                "T01 = @T01," +//最低架线温度
                "T02 = @T02," +//最高架线温度
                "Tstep = @T03," +//架线温度步长
                "Fbpercent = @Fbpercent," +//最大张力百分数
                "Fbtemp = @Fbtemp," +//覆冰验算温度
                "Fbwind = @Fbwind" +//覆冰验算风速
                "  WHERE ID = 2";//载入工程数据到本地数据库。

            using (OleDbConnection conn2 = new OleDbConnection(Global.LocalConnectionString))
            {
                OleDbCommand cmd = new OleDbCommand(query, conn2);

                cmd.Parameters.AddWithValue("@wirename", wirename.Text);
                cmd.Parameters.AddWithValue("@Hjz0", Hjz0.Text);
                cmd.Parameters.AddWithValue("@fsafety", fsafety.Text);
                cmd.Parameters.AddWithValue("@everydaytension", everydaytension.Text);
                cmd.Parameters.AddWithValue("@ds1", ds1.Text);
                cmd.Parameters.AddWithValue("@ds2", ds2.Text);
                cmd.Parameters.AddWithValue("@ds0", dsstep.Text);
                cmd.Parameters.AddWithValue("@Bwirename", Bwirename.Text);
                cmd.Parameters.AddWithValue("@BHjz0", BHjz0.Text);
                cmd.Parameters.AddWithValue("@ls", ls.Text);
                cmd.Parameters.AddWithValue("@lh", lh.Text);
                cmd.Parameters.AddWithValue("@defines", defines.Text);
                cmd.Parameters.AddWithValue("@LineType", LineType.Text);
                cmd.Parameters.AddWithValue("@Hjza", Hjza.Text);
                cmd.Parameters.AddWithValue("@Hjzb", Hjzb.Text);
                cmd.Parameters.AddWithValue("@Hjzc", Hjzc.Text);
                cmd.Parameters.AddWithValue("@Weathername", Weathername.Text);
                cmd.Parameters.AddWithValue("@Grh", Grh0.Text);
                cmd.Parameters.AddWithValue("@T01", T01.Text);
                cmd.Parameters.AddWithValue("@T02", T02.Text);
                cmd.Parameters.AddWithValue("@T03", Tstep.Text);
                cmd.Parameters.AddWithValue("@Fbpercent", Fbpercent.Text);
                cmd.Parameters.AddWithValue("@Fbtemp", Fbtemp.Text);
                cmd.Parameters.AddWithValue("@Fbwind", Fbwind.Text);

                conn2.Open(); // 打开ACCESS数据库
                int result = cmd.ExecuteNonQuery();
                conn2.Close();             
                DataGridViewHelper.BulkInsertDataGridToAccess(this.dataGridView2, "loadweather", Global.LocalConnectionString);// 添加至loadweather新记录
                dataGridView2.Columns[0].HeaderCell.Value = "工况";
                dataGridView2.Columns[1].HeaderCell.Value = "气温(℃)";
                dataGridView2.Columns[2].HeaderCell.Value = "风速(m/s)";
                dataGridView2.Columns[3].HeaderCell.Value = "覆冰(mm)";
                dataGridView2.Columns[4].HeaderCell.Value = "计算高度(m)";

            }
        }
        private void Hjz0_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            NewDATA1();
        }
        private void Weathername_SelectedIndexChanged(object sender, EventArgs e)//气象区名称的变化，会让下面的数据变化
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            NewDATA1();
            NewDATA2();
        }

        private void Grh0_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            NewDATA1();
            NewDATA2();
        }

        private void Hjzb_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            NewDATA2();
        }
        private void Star_Click(object sender, EventArgs e)
        {
            Star.Enabled = false;
            // 显示等待光标
            this.Cursor = Cursors.WaitCursor;

            try
            {
                if (TowerLoad_checkBox.Checked == true)
                {
                    // 对编辑的计算工况进行存储
                    for (int i = dataGridView2.Rows.Count - 1; i >= 0; i--)
                    {
                        bool hasEmptyCell = false;
                        DataGridViewRow row = dataGridView2.Rows[i];

                        // 跳过新行（未提交的行）
                        if (row.IsNewRow) continue;

                        // 检查每个单元格
                        foreach (DataGridViewCell cell in row.Cells)
                        {
                            if (MathLibrary.IsNullOrEmpty(cell.Value))
                            {
                                hasEmptyCell = true;
                                break; // 发现空单元格即可停止检查该行
                            }
                        }

                        // 删除包含空单元格的行
                        if (hasEmptyCell)
                        {
                            dataGridView2.Rows.Remove(row);
                        }
                    }
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.dataGridView2, "loadweather", Global.LocalConnectionString);// 添加至loadweather新记录

                }
                Cal_mechanical_properties(); // 调用下一个函数机械计算
                Program.UpdateLoginCount("连续档力学计算");//连续档力学计算的次数统计
            }
            finally
            {
                // 恢复按钮状态和光标
                Star.Enabled = true;
                this.Cursor = Cursors.Default;
            }
        }
        /// <summary>
        /// 力学计算主程序
        /// </summary>
        private void Cal_mechanical_properties()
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
                string Result_shname = "力学特性计算书";//生成表格的名称
                xlWorkSheet.Name = Result_shname;

                // 2 连接本地数据库form_wire表，填写防振锤参数
                string query = "SELECT * FROM form_wire WHERE ID = 2"; // 连接本地数据库form_wire表
                MechanicsGF MGF = Global.dbProject.GetDataTable(query, null).ToSingleModel<MechanicsGF>();

                //1 填写导线规格与设计参数
                ExcelHelper.SetRangeFontSize(xlWorkSheet, 1, 1, 1, 26, 10);                
                ExcelHelper.SetCellValue(xlWorkSheet, 1, 1, wirename.Text + "线参数及设计计算书" + "         " + "计算软件版本号：V" + Application.ProductVersion + "        " + DateTime.Now.ToString());

                double Dxjm = SafeConvertToDouble(dxjm.Text);
                double Wire_diameter = SafeConvertToDouble(wire_diameter.Text);
                double Rts = SafeConvertToDouble(RTS.Text);
                double Wire_weight = SafeConvertToDouble(wire_weight.Text);
                double Elas = SafeConvertToDouble(elas.Text);
                double Alpha = SafeConvertToDouble(alpha.Text);
                double Linef = SafeConvertToDouble(linef.Text);
                double Fsafety = SafeConvertToDouble(fsafety.Text);
                double Everydaytension = SafeConvertToDouble(everydaytension.Value.ToString());

                double BDxjm = SafeConvertToDouble(Bdxjm.Text);
                double BWire_diameter = SafeConvertToDouble(Bwire_diameter.Text);
                double BRts = SafeConvertToDouble(BRTS.Text);
                double BWire_weight = SafeConvertToDouble(Bwire_weight.Text);
                double BElas = SafeConvertToDouble(Belas.Text);
                double BAlpha = SafeConvertToDouble(Balpha.Text);
                double BLinef = SafeConvertToDouble(Blinef.Text);

                object[,] arrCANS1 = new object[11, 6] {
                    {"", "名  称", "","符号", "数值", "单位"},
                    {"导线规格：", "计算截面", "","A", Dxjm, "mm^2"},
                    {"", "外径", "","d",  Wire_diameter, "mm"},
                    {"", "额定拉断力", "","Tp", Rts, "N"},
                    {"", "单位长度重量", "", "W", Wire_weight, "kg/m"},
                    {"", "弹性系数", "", "E", Elas, "Mpa"},
                    {"", "温度膨胀系数", "", "α", Alpha, "*10-6 １/℃"},
                    {"", "新线系数", "", "linef", Linef, ""},
                    {"设计参数：", "设计安全系数", "", "F", Fsafety, ""},
                    {"", "平均运行张力", "", "C", everydaytension.Value+"%Tp", "N"},
                    {"", "重力加速度", "", "g", Global.CalPara.TxG, "ｍ/ｓ^2"},
                };

                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, 11, 6, arrCANS1);
                ExcelHelper.SetRangeFontColor(xlWorkSheet, $"E{3}:E{12}", Color.Red);//将输入参数标红，便于检查
                for (int i = 1; i <= 11; i++)
                    {xlWorkSheet.Range["b1:c1"].Offset[i, 0].Merge(); }
                ExcelHelper.SetHorizontalAlignment(xlWorkSheet, "B2:C12", Excel.XlHAlign.xlHAlignCenter);
                //2 填写气象条件
                double Tmax = Rts * Linef / Fsafety;//档间安全系数下最大允许使用张力，判断控制条件
                double Tpj = Rts * Linef * Everydaytension * 0.01; //平均运行最大允许使用张力，判断控制条件
                int tnum = dataGridView1.Columns.Count;//气象条件列数
                int wnum = dataGridView1.Rows.Count;//气象条件行数
                object[,] weatherdata = new object[wnum, tnum];//包含气象工况名称的气象条件数据
                double[] Hjz_wire = new double[wnum];//风速参考基准高度
                double[] Hjz_Bwire = new double[wnum];//地线单独处理大风工况风速，风速参考基准高度
                int krow = 0;
                int wnum0 = 0;
                if (TowerLoad_checkBox.Checked == true)// 增加杆塔荷载计算工况
                {
                    wnum0 = dataGridView2.Rows.Count - 1;
                    krow = wnum + wnum0;
                    // 用Hjz存储各工况的风速参考基准高度
                    weatherdata = new object[wnum + wnum0, tnum];
                    Hjz_wire = new double[wnum + wnum0];
                    Hjz_Bwire = new double[wnum + wnum0];
                    for (int i = 0; i < wnum; i++)// 处理dataGridView1数据
                    {
                        for (int j = 0; j < tnum; j++)
                        {
                            if (j == 0)// 第一列为字符，2~4为汉字
                            { weatherdata[i, j] = dataGridView1.Rows[i].Cells[j].Value?.ToString(); }
                            else
                            {
                                double.TryParse(dataGridView1.Rows[i].Cells[j].Value?.ToString(), out double numVal);
                                weatherdata[i, j] = numVal;
                            }
                        }
                        if (i == 2) // 大风工况按导线对地平均高度计算
                        {
                            Hjz_wire[i] = MGF.Hjz0;
                            Hjz_Bwire[i] = MGF.BHjz0;
                        }
                        else // 其他工况均按10米基准风计算
                        {
                            Hjz_wire[i] = 10; 
                            Hjz_Bwire[i] = 10;
                        }
                    }
                    
                    for (int i = 0; i < wnum0; i++)// 处理dataGridView2数据
                    {
                        for (int j = 0; j < tnum; j++)
                        {
                            try
                            {
                                if (j == 0)// 第一列为字符，2~4列为汉字
                                { weatherdata[wnum + i, j] = dataGridView2.Rows[i].Cells[j].Value?.ToString(); }
                                else
                                {
                                    double.TryParse(dataGridView2.Rows[i].Cells[j].Value?.ToString(), out double numVal);
                                    weatherdata[wnum + i, j] = numVal;
                                }
                            }
                            catch { }
                        }
                        double.TryParse(dataGridView2.Rows[i].Cells[tnum].Value?.ToString(), out double numVal01);
                        Hjz_wire[wnum + i] = numVal01;
                        Hjz_Bwire[wnum + i] = numVal01;
                    }
                    wnum += wnum0;
                }
                else// 用Hjz存储各工况的风速参考基准高度
                {
                    krow = wnum;
                    weatherdata = new object[wnum, tnum];
                    Hjz_wire = new double[wnum];
                    Hjz_Bwire = new double[wnum];
                    for (int i = 0; i < wnum; i++) // 处理MSHFlexGrid1数据
                    {
                        for (int j = 0; j < tnum; j++)
                        {
                            if (j == 0)// 第一列为字符，2~4列为汉字
                            { weatherdata[i, j] = dataGridView1.Rows[i].Cells[j].Value?.ToString(); }
                            else
                            {
                                double.TryParse(dataGridView1.Rows[i].Cells[j].Value?.ToString(), out double numVal);
                                weatherdata[i, j] = numVal;
                            }
                        }

                        if (i == 2) // 大风工况按导线对地平均高度计算
                        {
                            Hjz_wire[i] = MGF.Hjz0;
                            Hjz_Bwire[i] = MGF.BHjz0;
                        }
                        else // 其他工况均按10米基准风计算
                        {
                            Hjz_wire[i] = 10;
                            Hjz_Bwire[i] = 10;
                        }
                    }
                }
                //定义地面粗糙度系数，fgrh1、fgrh2为地面粗糙度指数
                double fgrh1 = 0;
                double fgrh2 = 0;
                double Usc; // 线型系数u
                double I10 = 0; // 地面粗糙度系数，I10为10米高度名义湍流强度


                double[,] dx = new double[wnum, 3];  // 0、1、2三列，分别对应：自荷载、冰荷载、风荷载
                double[] hz = new double[wnum];      // 综合荷载，一维数组
                
                double[,] weatherdataD = new double[4, wnum];
                weatherdataD = ConvertWeatherData(weatherdata);//这一步必须要，因为后面要用到各种计算，假如直接用object型weatherdata的话，必须将其元素转为double才能计算，这样的话会拖慢速度。

                if (NewVersion.Checked) // 如果采用新国标DLT 5582-2020计算
                {
                    ExcelHelper.SetCellValue(xlWorkSheet, 1, 10, "本次计算采用标准：DL/T 5582-2020等");
                    ExcelHelper.SetRangeValue(xlWorkSheet, 14, 1, 1, 8, new string[] { "气象条件：", "工况", "温度(℃)", "风速(m/s)", "覆冰(mm)", "Bc", "aL", "Yc" });
                    ExcelHelper.SetRangeNumberFormat(xlWorkSheet, 15, 6, wnum, 2, "0.000");//Bc[i]和aL[i]小数位数;
                }
                else
                {
                    ExcelHelper.SetCellValue(xlWorkSheet, 1, 10, "本次计算采用标准：GB50545-2010等");
                    ExcelHelper.SetRangeValue(xlWorkSheet, 14, 1, 1, 7, new string[] { "气象条件：", "工况", "温度(℃)", "风速(m/s)", "覆冰(mm)", "风压系数α", "覆冰增大系数B" });
                }
                ExcelHelper.SetCellFontColor(xlWorkSheet, 1, 10, Color.Red);//将输入参数标红，便于检查
                ExcelHelper.SetRangeValue(xlWorkSheet, 15, 2, wnum, 4, weatherdata);//写入工况、温度、风速、覆冰厚度
                ExcelHelper.SetRangeValue(xlWorkSheet, 15 + wnum, 2,1, 6,new object[] { "注：气象区", Weathername.Text, "地面粗糙度", Grh0.Text, "最大风时，导线对地高度m", MGF.Hjz0 });
                ExcelHelper.SetCellFontColor(xlWorkSheet, 15 + wnum, 3, Color.Red);//将输入参数标红，便于检查
                ExcelHelper.SetCellFontColor(xlWorkSheet, 15 + wnum, 5, Color.Red);//将输入参数标红，便于检查
                ExcelHelper.SetCellFontColor(xlWorkSheet, 15 + wnum, 7, Color.Red);//将输入参数标红，便于检查
                WireLoadSimpleResult wireLoad = CalculateWireLoad(Wire_diameter, Wire_weight, Hjz_wire, weatherdataD);//⭐️⭐️⭐️导线荷载计算⭐️⭐️⭐️
                ExcelHelper.SetRangeValue(xlWorkSheet, 15, 6, wnum, wireLoad.ARR.GetLength(1), wireLoad.ARR);//将二维数组写到气象条件后面，这个数组根据新旧规范的不同，有可能是3列，也有可能是2列
                krow = 17 + wnum;
                //3 输出线荷载计算结果
                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, 1, 6, new string[] { "导线荷载：", "名称", "", "符号 ( ｂ, Ｖ )", "", "数 值(Ｎ/ｍ)" });
                krow ++;
                var (excelArray, rowCount) = GenerateExcelData(wnum, wireLoad.dx, weatherdataD, wireLoad.hz);//将荷载数据整理成excel需要的格式
                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, rowCount, 5, excelArray);
                ExcelHelper.SetRangeNumberFormat(xlWorkSheet, krow, 6, rowCount, 1, "0.0000");
                krow += rowCount;
                krow++;
                // 4 求临界档距

                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, 1, 5, new string[] { "临界档距：", "初始（m）", "", "终值（m）", "控制情况" });

                double[] F = new double[4];
                double Fmax1, Fmax2, lr = 0, nn, azhi, bzhi, OC1, OC2, OC3, OC4, oc;
                int mm = 0, mm1, mm2, mm3, k1, k2;
                int[] kzm = new int[4];
                string kzgkname;//控制工况名称
                double lr1 = 0, lr2 = 0, lr3 = 0;
                // 计算F数组的值
                double ElasAlpha = Elas * Alpha;
                double TmaxSq = Tmax * Tmax;
                double TpjSq = Tpj * Tpj;
                double Tmaxp = Tmax / Dxjm;
                double Tpjp = Tpj / Dxjm;

                List<string[]> excelOutputs = new List<string[]>();
                F = CalculateFArray(lr, wireLoad.hz, Elas, ElasAlpha, weatherdataD, TmaxSq, Tmaxp, TpjSq, Tpjp);
                mm1 = LargeArrayID(F, 1);
                Fmax1 = F[mm1];
                Fmax2 = F[LargeArrayID(F, 2)];
                nn = Fmax1 - Fmax2;
                mm2 = mm1;
                mm3 = mm1;
                kzm[0] = mm1;
                string[] condname = new string[wnum];
                for (int i = 0; i < wnum; i++)
                {
                    condname[i] = Convert.ToString(weatherdata[i, 0]);
                }
                kzgkname = condname[mm1];
                int k = 1;
                k1 = 0;
                k2 = 1;


                TimeSpan maxAllowedTime = TimeSpan.FromSeconds(20);//设定最大允许执行时间，20秒就要退出
                DateTime startTime = DateTime.Now; // 记录开始时间
                bool isTimeout = false; // 超时标志
                                        // 
                while (lr < MGF.ds2 && !isTimeout)//求临界档距，增加超时判断
                {
                    if (DateTime.Now - startTime > maxAllowedTime)
                    {
                        isTimeout = true;
                        break; // 跳出外层循环
                    }
                    if (lr1 == 0)
                    {
                        while (nn > 0.001 && !isTimeout)// 增加超时判断
                        {
                            // 再次检查超时（内层循环也需要）
                            if (DateTime.Now - startTime > maxAllowedTime)
                            {
                                isTimeout = true;
                                break; // 跳出当前内层循环
                            }

                            if (mm1 == mm2)
                            { lr += 1.0 / k; }
                            else
                            {
                                lr -= 1.0 / k;
                                k *= 10;
                                lr += 1.0 / k;
                            }
                            F = CalculateFArray(lr, wireLoad.hz, Elas, ElasAlpha, weatherdataD, TmaxSq, Tmaxp, TpjSq, Tpjp);

                            mm2 = LargeArrayID(F, 1);
                            Fmax1 = F[mm2];
                            Fmax2 = F[LargeArrayID(F, 2)];
                            nn = Fmax1 - Fmax2;

                            if (mm2 != mm1 && mm2 != mm3)
                            {
                                mm3 = mm2;
                                k1++;
                                k2 = k;
                            }
                            if (lr >= MGF.ds2)
                            { break; }

                        }
                        if (isTimeout) break;// 若超时，直接跳出循环

                        lr1 = lr;
                        excelOutputs.Add(new string[] { "Ｌr 趋于零", "→", lr1.ToString(), $"由{kzgkname}条件控制" });// 输出第一控制工况
                        if (k1 == 1)
                        {
                            lr = Math.Floor(lr) + 1;  // VB的\运算符相当于C#的Math.Floor
                            mm1 = mm3;
                            mm2 = mm3;
                            k = 1;
                            k1 = 0;
                        }
                        else
                        {
                            k = k2;
                            k1 = 0;
                        }

                        if (lr < MGF.ds2)
                        {
                            kzgkname = condname[mm3]; //取第二控制工况名
                            kzm[1] = mm3; //存储控制工况序号
                        }
                    }
                    else
                    {
                        if (lr2 == 0)
                        {
                            do
                            {
                                // 再次检查超时（内层循环也需要）
                                if (DateTime.Now - startTime > maxAllowedTime)
                                {
                                    isTimeout = true;
                                    break; // 跳出当前内层循环
                                }
                                if (mm1 == mm2)
                                { lr += 1.0 / k; }
                                else
                                {
                                    lr -= 1.0 / k;
                                    k *= 10;
                                    lr += 1.0 / k;
                                }
                                F = CalculateFArray(lr, wireLoad.hz, Elas, ElasAlpha, weatherdataD, TmaxSq, Tmaxp, TpjSq, Tpjp);
                                mm2 = LargeArrayID(F, 1);
                                Fmax1 = F[mm2];
                                Fmax2 = F[LargeArrayID(F, 2)];
                                nn = Fmax1 - Fmax2;

                                if (mm2 != mm1 && mm2 != mm3)
                                {
                                    mm3 = mm2;
                                    k1++;
                                    k2 = k;
                                }
                                if (lr >= MGF.ds2)
                                { break; }
                            } while (nn > 0.001 && !isTimeout);
                            if (isTimeout) break;// 若超时，直接跳出循环

                            lr2 = lr;
                            if (lr2 != 0)
                            {
                                excelOutputs.Add(new string[] { lr1.ToString(), "→", lr2.ToString(), $"由{kzgkname}条件控制" });//输出第二控制工况
                            }
                            if (k1 == 1)
                            {
                                lr = Math.Floor(lr) + 1;
                                mm1 = mm3;
                                mm2 = mm3;
                                k = 1;
                                k1 = 0;
                            }
                            else
                            {
                                k = k2;
                                k1 = 0;
                            }
                            if (lr < MGF.ds2)
                            {
                                kzgkname = condname[mm3]; //取第三控制工况名
                                kzm[2] = mm3; //存储控制工况序号
                            }
                            mm1 = mm2;
                        }
                        else
                        {
                            if (lr3 == 0)
                            {
                                do
                                {
                                    // 检查超时
                                    if (DateTime.Now - startTime > maxAllowedTime)
                                    {
                                        isTimeout = true;
                                        break;
                                    }

                                    if (mm1 == mm2)
                                    { lr += 1.0 / k; }
                                    else
                                    {
                                        lr -= 1.0 / k;
                                        k *= 10;
                                        lr += 1.0 / k;
                                    }
                                    F = CalculateFArray(lr, wireLoad.hz, Elas, ElasAlpha, weatherdataD, TmaxSq, Tmaxp, TpjSq, Tpjp);
                                    mm2 = LargeArrayID(F, 1);
                                    Fmax1 = F[mm2];
                                    Fmax2 = F[LargeArrayID(F, 2)];
                                    nn = Fmax1 - Fmax2;

                                    if (mm2 != mm1 && mm2 != mm3)
                                    {
                                        mm3 = mm2;
                                        k1++;
                                        k2 = k;
                                    }

                                    if (lr >= MGF.ds2)
                                    { break; }
                                } while (nn > 0.001 && !isTimeout);// 增加超时判断
                                if (isTimeout) break;
                                lr3 = lr;
                                if (lr3 != 0)
                                {
                                    excelOutputs.Add(new string[] { lr2.ToString(), "→", lr3.ToString(), $"由{kzgkname}条件控制" });//输出第三控制工况
                                }
                                if (lr < MGF.ds2)
                                {
                                    kzgkname = condname[mm3]; //取第四控制工况名
                                    kzm[3] = mm3; //存储控制工况序号
                                    excelOutputs.Add(new string[] { lr3.ToString(), "→", lr.ToString(), $"由{kzgkname}条件控制" }); //输出第四控制工况
                                }
                            }
                            else
                            { lr = MGF.ds2; }
                        }
                    }
                }
                if (isTimeout)
                {
                    // 例如：提示用户计算超时
                    MessageBox.Show("计算超时，可能陷入死循环！", "提示");
                }
                krow++;
                string[,] outputArray = To2DArray(excelOutputs);
                xlWorkSheet.Range["B" + krow].Resize[excelOutputs.Count, 4].Value = outputArray;
                krow += excelOutputs.Count;

                int dnum = (int)(MGF.ds2 - MGF.ds1 / MGF.dsstep) + 5;
                lr = MGF.ds1;//档距初始值
                double[,] arrlr = new double[dnum, 2]; // 存储计算用档距
                int lrnum = 0;
                double lrm = 0;
                // 档距计算循环
                while (lr <= MGF.ds2)
                {
                    lrnum++;
                    arrlr[lrnum - 1, 0] = lr;

                    if (lr < lr1 && (lr + MGF.dsstep > lr1)) //用lrm记录lr1前一档距值
                    {
                        lrm = lr;
                        lr = lr1;
                        goto line1;
                    }

                    if (lr < lr2 && (lr + MGF.dsstep > lr2))
                    {
                        if (lrm + MGF.dsstep < lr2) //需要判断lrm + ds0与lr2大小，避免遗漏
                        {
                            lr = lrm + MGF.dsstep;
                            lrm += MGF.dsstep; //此时lrm更新为lr2前一档距值
                        }
                        else
                        {
                            lr = lr2;
                        }
                        goto line1;
                    }

                    if (lr < lr3 && (lr + MGF.dsstep > lr3))
                    {
                        if (lrm + MGF.dsstep < lr3)
                        {
                            lr = lrm + MGF.dsstep;
                            lrm += MGF.dsstep;
                        }
                        else
                        {
                            lr = lr3;
                        }
                        goto line1;
                    }

                    if (lr < MGF.ds2)
                    {
                        if (lr == lr1 || lr == lr2 || lr == lr3)
                        {
                            lr = lrm + MGF.dsstep;
                        }
                        else
                        {
                            lr += MGF.dsstep;
                            lrm = lr;
                        }
                    }
                    else
                    {
                        break;
                    }

                    line1:
                    k1++;
                }
                // 计算架线弧垂的对应温度数量
                int Njx = (int)((T02.Value - T01.Value) / Tstep.Value) + 1;
                if ((T02.Value - T01.Value) % Tstep.Value != 0)
                {Njx++;}
                double[,] arroc = new double[lrnum, wnum]; // 张力
                double[,] arrfx = new double[lrnum, wnum]; // 最大弧垂
                double[,] arrf100 = new double[lrnum, Njx]; // 百米弧垂
                double[,] arrfb = new double[lrnum, 2]; // 其他数据
                // 计算各档距下的张力和弧垂
                for (int i = 0; i < lrnum; i++)
                {
                    lr = arrlr[i, 0];
                    // 确定控制工况
                    if (lr >= 0 && lr <= lr1) mm = kzm[0];
                    else if (lr > lr1 && lr <= lr2) mm = kzm[1];
                    else if (lr > lr2 && lr <= lr3) mm = kzm[2];
                    else mm = kzm[3];

                    if (mm == 1)
                    {
                        oc = Tpj / Dxjm;
                        OC3 = Tpj / Dxjm;
                    }
                    else
                    {
                        oc = Tmax / Dxjm;
                        OC3 = Tmax / Dxjm;
                    }
                    // 计算各工况下的张力和弧垂
                    for (int ki = 0; ki < wnum; ki++)
                    {
                        OC1 = Tmax / Dxjm;
                        OC2 = Tmax / Dxjm;

                        if (ki != mm)
                        {
                            do
                            {
                                OC1 = OC2;
                                azhi = lr * lr * (wireLoad.hz[mm] * wireLoad.hz[mm]) * Elas / 24 / (oc* oc) / (Dxjm * Dxjm) - oc + Elas * Alpha * 0.000001 * (weatherdataD[ki, 1] - weatherdataD[mm, 1]);
                                bzhi = lr * lr * (wireLoad.hz[ki] * wireLoad.hz[ki]) * Elas / 24 / (Dxjm * Dxjm);
                                OC2 = OC1 - ((OC1 * OC1 * OC1) + azhi * (OC1 * OC1) - bzhi) / (3 * (OC1 * OC1) + 2 * azhi * OC1);
                                OC4 = OC2;
                            } while (Math.Abs(OC1 - OC4) > 0.01);

                            arroc[i, ki] = Math.Round(OC4 * Dxjm, 0);
                            arrfx[i, ki] = Math.Round(OC4 * Dxjm / wireLoad.hz[ki] * ((Math.Exp(wireLoad.hz[ki] * lr / 2 / OC4 / Dxjm) + Math.Exp(-wireLoad.hz[ki] * lr / 2 / OC4 / Dxjm)) / 2 - 1), 2);
                        }
                        else
                        {
                            arroc[i, ki] = Math.Round(OC3 * Dxjm, 0);
                            arrfx[i, ki] = Math.Round(OC3 * Dxjm / wireLoad.hz[ki] * ((Math.Exp(wireLoad.hz[ki] * lr / 2 / OC3 / Dxjm) + Math.Exp(-wireLoad.hz[ki] * lr / 2 / OC3 / Dxjm)) / 2 - 1), 2);
                        }
                    }
                    // 计算架线百米弧垂
                    if (Definejx.Checked == true)
                    {
                        int j = 0;
                        double tx = MGF.T01;
                        while (tx <= MGF.T02)
                        {
                            OC1 = Tmax / Dxjm;
                            OC2 = Tmax / Dxjm;
                            do
                            {
                                OC1 = OC2;
                                azhi = lr * lr * (wireLoad.hz[mm] * wireLoad.hz[mm]) * Elas / 24 / (oc * oc) / (Dxjm * Dxjm) - oc + Elas * Alpha * 0.000001 * (tx - Convert.ToDouble(coolvalue.Text) - weatherdataD[mm, 1]);
                                bzhi = lr * lr * (wireLoad.hz[0] * wireLoad.hz[0]) * Elas / 24 / (Dxjm * Dxjm);
                                OC2 = OC1 - ((OC1 * OC1 * OC1) + azhi * (OC1 * OC1) - bzhi) / (3 * (OC1 * OC1) + 2 * azhi * OC1);
                            } while (Math.Abs(OC1 - OC2) > 0.0001);

                            arrf100[i, j] = Math.Round(OC2 * Dxjm / wireLoad.hz[0] * ((Math.Exp(wireLoad.hz[0] * lr / 2 / OC2 / Dxjm) + Math.Exp(-wireLoad.hz[0] * lr / 2 / OC2 / Dxjm)) / 2 - 1) * 10000 / (lr * lr), 4);
                            j++;
                            if (tx < MGF.T02 && tx + MGF.Tstep > MGF.T02)
                                {tx = MGF.T02;}
                            else
                                {tx += MGF.Tstep;}
                        }
                    }
                }
                // 输出张力计算结果
                krow++;
                ExcelHelper.SetCellValue(xlWorkSheet, krow, 1, $"{wirename.Text}各气象工况下张力计算结果(N)");
                krow++;
                ExcelHelper.SetCellValue(xlWorkSheet, krow, 1, "代表档距(m)");
                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, 1, wnum, condname);
                krow++;
                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, lrnum, 1, arrlr);
                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, lrnum, wnum, arroc);
                krow += 1 + lrnum;
                // 输出最大弧垂计算结果
                ExcelHelper.SetCellValue(xlWorkSheet, krow, 1, $"{wirename.Text}各气象工况下最大弧垂计算结果(m)");
                krow++;
                ExcelHelper.SetCellValue(xlWorkSheet, krow, 1, "代表档距(m)");
                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, 1, wnum, condname);
                krow++;
                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, lrnum, 1, arrlr);
                ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, lrnum, wnum, arrfx);
                krow += 1 + lrnum;
                // 架线百米弧垂计算
                if (Definejx.Checked == true)
                {
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, 3, 1, new string[3, 3] 
                    { 
                        { $"{wirename.Text}架线百米弧垂计算结果f100(m)", "", "" }, 
                        { "考虑初伸长影响所降气温值(℃)", "", "-" + coolvalue.Text }, 
                        { "代表档距(m)", "", "" } 
                    });
                    int j = 0;
                    double tx = MGF.T01;
                    while (tx <= MGF.T02)
                    {
                        xlWorkSheet.Cells[krow + 2, 2 + j] = $"{tx} ℃";
                        j++;

                        if (tx < MGF.T02 && tx + MGF.Tstep > MGF.T02)
                        {tx = MGF.T02; }
                        else
                        {tx += MGF.Tstep; }
                    }                    
                    krow += 3;
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, lrnum, 1, arrlr);
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, lrnum, Njx, arrf100);
                    krow += 1+ lrnum;
                }
                // 验算覆冰厚度
                if (Definefb.Checked == true)
                {
                    xlWorkSheet.Cells[krow, 1].Resize(2, 2).Value = new string[2, 2] { { "覆冰过载验算", "" }, { "代表档距(m)", "过载冰厚(mm)" } };
                    for (int i = 0; i < lrnum; i++)
                    {
                        double lrf = arrlr[i, 0];
                        if (lrf >= 0 && lrf <= lr1) mm = kzm[0];
                        else if (lrf > lr1 && lrf <= lr2) mm = kzm[1];
                        else if (lrf > lr2 && lrf <= lr3) mm = kzm[2];
                        else if (lrf > lr3 && lrf <= MGF.ds2) mm = kzm[3];
                        if (mm == 1)
                        { oc = Tpj / Dxjm; }
                        else
                        { oc = Tmax / Dxjm; }
                        double OCkz = Rts * Linef / Dxjm * MGF.Fbpercent / 100;
                        double fzhdmax = 300;
                        double fzhdmin = 5;
                        double fzhd = 20;
                        azhi = (lrf * lrf) * (wireLoad.hz[mm] * wireLoad.hz[mm]) * Elas / 24 / (oc * oc) / (Dxjm * Dxjm) - oc + Elas * Alpha * 0.000001 * (MGF.Fbtemp - weatherdataD[mm, 1]);
                        bzhi = (OCkz * OCkz) * (OCkz + azhi);
                        double fzhz = 24 * bzhi / (lrf * lrf) / Elas * (Dxjm * Dxjm);
                        double fzhz1 = 0;
                        double Wirebodyf = 0;

                        if (NewVersion.Checked) // 新国标DLT 5582-2020
                        { Wirebodyf = 1.1 * 0.9; }//导线体型系数
                        else // 旧国标GB50545-2010
                        { Wirebodyf = 1.2; }//导线体型系数
                        do
                        {
                            double zhz = wireLoad.hz[0] + Global.CalPara.TxG * Global.CalPara.TxIcedensity * Global.Pi * fzhd * (fzhd + Wire_diameter) / 1000;
                            double fhz = 0.625 * (MGF.Fbwind * MGF.Fbwind) * (2 * fzhd + Wire_diameter) / 1000 * Wirebodyf; // 新国标：导线体型系数1.1*阵风系数0.9 或者 旧国标：1.2
                            fzhz1 = (zhz * zhz) + (fhz * fhz);

                            if (fzhz1 > fzhz)
                            {
                                fzhdmax = fzhd;
                                fzhd = (fzhdmin + fzhd) / 2;
                            }
                            else
                            {
                                fzhdmin = fzhd;
                                fzhd = (fzhdmax + fzhd) / 2;
                            }
                        } while (Math.Abs(fzhz - fzhz1) > 0.01);

                        arrfb[i, 0] = Math.Round(fzhd * 100) / 100;
                    }

                    krow += 2;
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, lrnum, 1, arrlr);
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, lrnum, 1, arrfb);
                    krow += 1 + lrnum;
                }

                //风偏角计算荷载输出
                if (WindSide_checkBox.Checked == true)
                {
                    int[] weatherID = new int[] { 2, 2, 2, 7, 8 }; // 大风上中下、外过有风、内过电压
                    int IDnum = weatherID.Length;
                    double[] fHjz = new double[] { MGF.Hjza, MGF.Hjzb, MGF.Hjzc, 10, 10 };
                    double[,] fdx = new double[IDnum, 3]; // 导线风偏荷载自荷载
                    double[] hzf = new double[IDnum];     // 自荷载
                    double[] fa = new double[IDnum];      // 大风不均匀系数

                    object[,] warr = new object[5, 5]
                    { { wirename.Text + " 风偏设计用荷载、张力", "", "", "", "" },
                    { "气象条件：", "工况", "温度(℃)", "风速(m/s)", "覆冰(mm)" },
                    { "","上相大风", weatherdata[2, 1], weatherdata[2, 2], weatherdata[2, 3] },
                    { "", "中相大风", weatherdata[2, 1], weatherdata[2, 2], weatherdata[2, 3] },
                    { "", "下相大风", weatherdata[2, 1], weatherdata[2, 2], weatherdata[2, 3] } };
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, 5, 5, warr);
                    //这里不能用krow += 5;这句，因为接下来还要在表的右侧列增加内容，还要用到krow
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow+5, 2, 1, 4, IndexArray01(weatherdata, 8, 0));
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow+6, 2, 1, 4, IndexArray01(weatherdata, 9, 0));
                    if (NewVersion.Checked) // 新国标DLT 5582-2020
                    {
                        double[] fBc = new double[5]; // 阵风系数
                        double[] faL = new double[5]; // 档距折减系数
                        double[] fYc = new double[5]; // 风荷载折减系数
                        // 地面粗糙度系数选择
                        switch (Grh0.Text)
                        {
                            case "A":
                                I10 = 0.12;
                                break;
                            case "B":
                                I10 = 0.14;
                                break;
                            case "C":
                                I10 = 0.23;
                                break;
                            case "D":
                                I10 = 0.39;
                                break;
                        }

                        for (int j = 0; j < IDnum; j++)
                        {
                            int i = weatherID[j];
                            if (LineType.Text == "一般线路")//参见DLT 5582-2020规范 表9.3.1-2 P41。
                            {
                                if (weatherdataD[i, 2] < 20)
                                    fYc[j] = 0.9;
                                else
                                    fYc[j] = 0.83 - 1 / (5.97 + Math.Exp(33.2 - 1.2 * weatherdataD[i, 2]));
                            }
                            else//大跨越，参见DLT 5582-2020规范 表9.3.1-2 P41。
                            {
                                if (weatherdataD[i, 2] < 20)
                                    fYc[j] = 0.9;
                                else
                                    fYc[j] = 0.88 - 1 / (5.42 + Math.Exp(30.5 - weatherdataD[i, 2]));
                            }

                            fBc[j] = fYc[j] * (1 + 2 * 3.6 * I10 * Math.Pow(fHjz[j] / 10, -wireLoad.fgrh2)); // 阵风系数
                            faL[j] = 1 / (1 + 2 * 3.6 * I10 * Math.Pow(fHjz[j] / 10, -wireLoad.fgrh2)); // 风偏角计算
                            fdx[j, 0] = Wire_weight * Global.CalPara.TxG; // 导线自荷载
                            fdx[j, 1] = Global.CalPara.TxG * Global.CalPara.TxIcedensity * Global.Pi * weatherdataD[i, 3] * (weatherdataD[i, 3] + Wire_diameter) / 1000; // 导线冰荷载
                            fdx[j, 2] = wireLoad.fgrh1 * Math.Pow(fHjz[j] / 10, 2 * wireLoad.fgrh2) * (weatherdataD[i, 2] * weatherdataD[i, 2]) * Wire_diameter * wireLoad.Usc * fBc[j] * faL[j] / 1600; // 导线最大风时荷载
                            hzf[j] = Math.Sqrt((fdx[j, 0] + fdx[j, 1]) * (fdx[j, 0] + fdx[j, 1]) + fdx[j, 2] * fdx[j, 2]); // 存储导线荷载
                        }
                        // 写入标题行
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow+1, 6, 1, 4, new string[] { "对地高度(m)", "Bc", "aL", "Yc" });
                        // 写入数据
                        object[,] winda = new object[5, 4];
                        for (int j = 0; j < 5; j++)
                        {
                            winda[j, 0] = fHjz[j];
                            winda[j, 1] = fBc[j];
                            winda[j, 2] = faL[j];
                            winda[j, 3] = fYc[j];
                        }                        
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow + 2, 6, 5, 4, winda);                        
                        ExcelHelper.SetRangeNumberFormat(xlWorkSheet, krow + 2, 7, 5, 3, "0.000");//设置小数位数
                    }
                    else// 旧国标GB 50545-2010
                    {
                        for (int j = 0; j < IDnum; j++)
                        {
                            int i = weatherID[j];
                            // 定义风压不均匀系数
                            if (weatherdataD[i, 2] >= 27)
                                fa[j] = 0.61;
                            else if (weatherdataD[i, 2] >= 20)
                                fa[j] = 0.75;
                            else
                                fa[j] = 1;

                            fdx[j, 0] = Wire_weight * Global.CalPara.TxG; // 导线自荷载
                            fdx[j, 1] = Global.CalPara.TxG * Global.CalPara.TxIcedensity * Global.Pi * weatherdataD[i, 3] * (weatherdataD[i, 3] + Wire_diameter) / 1000; // 导线冰荷载
                            fdx[j, 2] = wireLoad.fgrh1 * Math.Pow(fHjz[j] / 10, 2 * wireLoad.fgrh2) * (weatherdataD[i, 2] * weatherdataD[i, 2]) * Wire_diameter * wireLoad.Usc * fa[j] / 1600; // 导线无冰风荷载
                            hzf[j] = Math.Sqrt((fdx[j, 0] + fdx[j, 1])* (fdx[j, 0] + fdx[j, 1]) + (fdx[j, 2] * fdx[j, 2])); // 存储导线荷载
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow + 1, 6, 1, 2, new string[] { "对地高度(m)", "风压系数a" });
                        double[,] winda = new double[5, 2];
                        for (int j = 0; j < 5; j++)
                        {
                            winda[j, 0] = fHjz[j];
                            winda[j, 1] = fa[j];
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow + 2,6,5,2,winda);
                    }

                    double[,] farroc = new double[lrnum, IDnum]; // 定义风偏角计算张力存储数组
                    for (int i = 0; i < lrnum; i++)
                    {
                        lr = arrlr[i, 0];
                        if (lr >= 0 && lr <= lr1) mm = kzm[0];
                        else if (lr > lr1 && lr <= lr2) mm = kzm[1];
                        else if (lr > lr2 && lr <= lr3) mm = kzm[2];
                        else if (lr > lr3 && lr <= MGF.ds2) mm = kzm[3];
                        else
                            mm = 0; // 默认值

                        if (mm == 1)
                        {
                            oc = Tpj / Dxjm;//平均运行最大使用张力
                            OC3 = Tpj / Dxjm;
                        }
                        else
                        {
                            oc = Tmax / Dxjm;//最大使用张力
                            OC3 = Tmax / Dxjm;//最大使用张力
                        }

                        for (int j = 0; j < IDnum; j++)
                        {
                            k = weatherID[j];
                            OC1 = Tmax / Dxjm;
                            OC2 = Tmax / Dxjm;

                            if (k != mm)
                            {
                                do
                                {
                                    OC1 = OC2;
                                    azhi = lr * lr * wireLoad.hz[mm] * wireLoad.hz[mm] * Elas / 24 / (oc * oc * Dxjm * Dxjm) - oc + Elas * Alpha * 0.000001 * (weatherdataD[k, 1] - weatherdataD[mm, 1]);
                                    bzhi = lr * lr * hzf[j] * hzf[j] * Elas / 24 / (Dxjm * Dxjm);
                                    OC2 = OC1 - (OC1 * OC1 * OC1 + azhi * OC1 * OC1 - bzhi) / (3 * OC1 * OC1 + 2 * azhi * OC1);
                                    OC4 = OC2;
                                } while (Math.Abs(OC1 - OC4) > 0.01);

                                farroc[i, j] = Math.Round(OC4 * Dxjm, 0);
                            }
                            else
                            {
                                farroc[i, j] = Math.Round(OC3 * Dxjm, 0);
                            }
                        }
                    }
                    krow += 7;
                    object[,] winddata = new object[12, 6] { 
                    { "导线荷载：", "名称", "", "符号 ( b , V )", "", "数 值(Ｎ/ｍ)" },
                    { "","自荷载", "", "Ｐ1( 0 , 0 )", "", fdx[0, 0]},
                    { "","无冰时的风荷载", "", $"Ｐ4( {weatherdata[7, 3]}, {weatherdata[7, 2]})", "", fdx[3, 2]},
                    { "","无冰时的风荷载", "", $"Ｐ4( {weatherdata[8, 3]}, {weatherdata[8, 2]})", "", fdx[4, 2]},
                    { "","无冰时的风荷载", "", $"Ｐ4( {weatherdata[2, 3]}, {weatherdata[2, 2] })", "", fdx[2, 2]},
                    { "","无冰时的风荷载", "", $"Ｐ4( {weatherdata[2, 3]}, {weatherdata[2, 2] })", "", fdx[1, 2]},
                    { "","无冰时的风荷载", "", $"Ｐ4( {weatherdata[2, 3]}, {weatherdata[2, 2] })", "", fdx[0, 2]},
                    { "","无冰时的综合荷载", "", $"Ｐ6( {weatherdata[7, 3]}, {weatherdata[7, 2]})", "", hzf[3]},
                    { "","无冰时的综合荷载", "", $"Ｐ6( {weatherdata[8, 3]}, {weatherdata[8, 2]})", "", hzf[4]},
                    { "","无冰时的综合荷载", "", $"Ｐ6( {weatherdata[2, 3]}, {weatherdata[2, 2]})", "", hzf[2]},
                    { "","无冰时的综合荷载", "", $"Ｐ6( { weatherdata[2, 3]}, {weatherdata[2, 2]})", "", hzf[1]},
                    { "","无冰时的综合荷载", "", $"Ｐ6( {weatherdata[2, 3]}, {weatherdata[2, 2]})", "", hzf[0]},
                    };                    

                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + 1, 1, 12, 6, winddata);
                    ExcelHelper.SetRangeNumberFormat(xlWorkSheet, krow + 1, 6, 12, 1, "0.000");//设置小数位数
                    krow += 13;
                    string[,] headarr = new string[2, 6]
                                {{ wirename.Text + "风偏角计算用各气象工况下张力计算结果(N)","","","","","" },
                                { "代表档距(m)","最大风(上相)", "最大风(中相)", "最大风(下相)", "外过有风", "操作过电压" } };
                    krow += 1;
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, 2, 6, headarr);
                    krow += 2;
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, lrnum, 1, arrlr);
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, lrnum, IDnum, farroc);
                    krow += lrnum + 2;
                }
                //导地线配合计算
                if (tabControl1.SelectedIndex == 1)//从0开始计数，所以这是指第2个选项卡被选中时
                {
                    if (TowerLoad_checkBox.Checked == true)// 地线配合计算时，不计算上中下风荷载
                    {wnum = wnum - wnum0;}
                    object[,] arrCANS2 = new object[9, 6]
                        {{Bwirename.Text + "线参数及设计计算书" + "         " + "计算软件版本号：V" + Application.ProductVersion + "        " + DateTime.Now.ToString(),"","","","",""},
                            {"", "名  称", "","符号", "数值", "单位"},
                        {"导线规格：", "计算截面", "","A", BDxjm, "mm^2"},
                        {"", "外径", "","d", BWire_diameter, "mm"},
                        {"", "额定拉断力", "","Tp", BRts, "N"},
                        {"", "单位长度重量", "", "W", BWire_weight, "kg/m"},
                        {"", "弹性系数", "", "E", BElas, "Mpa"},
                        {"", "温度膨胀系数", "", "α", BAlpha, "*10-6 １/℃"},
                        {"", "新线系数", "", "linef", BLinef, ""}};
                    ExcelHelper.SetRangeValue(xlWorkSheet,krow, 1, 9, 6, arrCANS2);
                    ExcelHelper.SetCellBackColor(xlWorkSheet, krow, 1, Color.Red);//地线开始行，标注红色方便拖动的时候查找
                    ExcelHelper.SetRangeFontColor(xlWorkSheet, $"E{krow+2}:E{krow+8}", Color.Red);//将输入参数标红，便于检查
                    krow += 10;
                    double[] Bc = new double[wnum]; // 导线阵风系数
                    double[] aL = new double[wnum]; // 档距折减系数

                    double[,] ARR;
                    double[,] Bdx = new double[wnum, 3];// 定义地线对地高度、地线各工况荷载Bdx,
                    double[] Bhz = new double[wnum];  //地线的综合荷载Bhz
                    double lq, lx;     // 定义塔头水平距离ls、垂直距离lh、导地线间临界档距lq、实际控制档距lx

                    if (NewVersion.Checked) // 如果采用新国标DLT 5582-2020计算
                    {
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, 1, 8, new string[] { "气象条件：", "工况", "温度(℃)", "风速(m/s)", "覆冰(mm)", "Bc", "aL", "Yc" });
                        ExcelHelper.SetRangeNumberFormat(xlWorkSheet, krow+1, 6, wnum, 2, "0.000");//Bc[i]和aL[i]小数位数;
                    }
                    else // 如果采用旧国标DLT 5451-2010计算
                    {
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, 1, 7, new string[] { "气象条件：", "工况", "温度(℃)", "风速(m/s)", "覆冰(mm)", "风压系数α", "覆冰增大系数B" });
                    }
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow+1, 2, wnum, 4, weatherdata);//写入工况、温度、风速、覆冰厚度
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + wnum+1, 2, 1, 4, new object[] { "注：地面粗糙度", Grh0.Text, "最大风时，地线对地高度m", BHjz0.Text });
                    ExcelHelper.SetCellFontColor(xlWorkSheet, krow + wnum + 1, 3, Color.Red);//将输入参数标红，便于检查
                    ExcelHelper.SetCellFontColor(xlWorkSheet, krow + wnum + 1, 5, Color.Red);//将输入参数标红，便于检查
                    //WireLoadSimpleResult BwireLoad = CalculateWireLoad(BWire_diameter, BWire_weight, Hjz, weatherdataD);//⭐️⭐️⭐️地线荷载计算⭐️⭐️⭐️

                    if (NewVersion.Checked) // 如果采用新国标DLT 5582-2020计算
                    {
                        // 有风工况下地线体型系数
                        Usc = BWire_diameter < 17 ? 1.1 : 1;
                        for (int i = 0; i < wnum; i++)
                        {
                            Bc[i] = wireLoad.Bc[i];
                            aL[i] = wireLoad.aL[i];
                        }
                        //有了wireLoad.Bc，要在此基础上改Bc[2];
                        Bc[2] = 0.9 * (1 + 2 * 2.5 * I10 * Math.Pow(Hjz_Bwire[2] / 10, -wireLoad.fgrh2)); // 阵风系数,张力计算时，峰值因子取2.5
                        aL[2] = 1 / (1 + 5 * I10 * Math.Pow(Hjz_Bwire[2] / 10, -wireLoad.fgrh2));
                        for (int i = 0; i < wnum; i++)
                        {
                            Bdx[i, 0] = BWire_weight * Global.CalPara.TxG; // 地线自荷载
                            Bdx[i, 1] = Global.CalPara.TxG * Global.CalPara.TxIcedensity * Global.Pi * weatherdataD[i, 3] * (weatherdataD[i, 3] + BWire_diameter) / 1000; // 地线冰荷载

                            if (weatherdataD[i, 3] == 0) // 无冰工况
                            {
                                Bdx[i, 2] = wireLoad.fgrh1 * Math.Pow(Hjz_Bwire[i] / 10, 2 * wireLoad.fgrh2) * (weatherdataD[i, 2] * weatherdataD[i, 2]) * (BWire_diameter + 2 * weatherdataD[i, 3]) * Usc * Bc[i] * aL[i] / 1600; // 地线无冰风荷载
                            }
                            else
                            {
                                Bdx[i, 2] = wireLoad.fgrh1 * Math.Pow(Hjz_Bwire[i] / 10, 2 * wireLoad.fgrh2) * (weatherdataD[i, 2] * weatherdataD[i, 2]) * (BWire_diameter + 2 * weatherdataD[i, 3]) * 1.1 * Bc[i] * aL[i] / 1600; // 地线有冰风荷载
                            }
                            Bhz[i] = Math.Sqrt((Bdx[i, 0] + Bdx[i, 1]) * (Bdx[i, 0] + Bdx[i, 1]) + (Bdx[i, 2] * Bdx[i, 2])); // 存储导线荷载
                        }
                        
                        ARR = new double[wnum, 3];//创建一个二维数组将Bc、aL这两个一维数组，包括覆冰的0.9放进去
                        for (int i = 0; i < wnum; i++)
                        {
                            ARR[i, 0] = Bc[i];
                            ARR[i, 1] = aL[i];
                            ARR[i, 2] = 0.9;
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow+1, 6, wnum, 3, ARR);
                    }
                    else // 按旧规范GB50545-2010等计算线荷载
                    {
                        // 有风无冰工况下地线体型系数
                        Usc = BWire_diameter < 17 ? 1.2 : 1.1;
                        for (int i = 0; i < wnum; i++)
                        {
                            Bdx[i, 0] = BWire_weight * Global.CalPara.TxG; // 地线自荷载
                            Bdx[i, 1] = Global.CalPara.TxG * Global.CalPara.TxIcedensity * Global.Pi * weatherdataD[i, 3] * (weatherdataD[i, 3] + BWire_diameter) / 1000; // 地线冰荷载

                            if (weatherdataD[i, 3] == 0) // 无冰工况
                            {
                                Bdx[i, 2] = wireLoad.fgrh1 * Math.Pow(Hjz_Bwire[i] / 10, 2 * wireLoad.fgrh2) * (weatherdataD[i, 2] * weatherdataD[i, 2]) * BWire_diameter * Usc * wireLoad.a[i] * wireLoad.bf[i] / 1600; // 地线无冰风荷载
                            }
                            else
                            {
                                Bdx[i, 2] = wireLoad.fgrh1 * Math.Pow(Hjz_Bwire[i] / 10, 2 * wireLoad.fgrh2) * (weatherdataD[i, 2] * weatherdataD[i, 2]) * (BWire_diameter + 2 * weatherdataD[i, 3]) * wireLoad.a[i] * wireLoad.bf[i] * 1.2 / 1600; // 地线有冰风荷载
                            }

                            Bhz[i] = Math.Sqrt((Bdx[i, 0] + Bdx[i, 1]) * (Bdx[i, 0] + Bdx[i, 1]) + (Bdx[i, 2] * Bdx[i, 2])); // 存储地线荷载
                        }

                        ARR = new double[wnum, 2];//创建一个二维数组将Bc、aL这两个一维数组，包括覆冰的0.9放进去
                        for (int i = 0; i < wnum; i++)
                        {
                            ARR[i, 0] = wireLoad.a[i];
                            ARR[i, 1] = wireLoad.bf[i];
                        }
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow+1, 6, wnum, 2, ARR);
                    }
                    krow = krow + wnum + 3;
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1, 1, 6, new string[] { "地线荷载：", "名称", "", "符号 ( ｂ,  Ｖ )", "", "数 值(Ｎ/ｍ)" });
                    krow= krow + 1;
                    var (BexcelArray, BrowCount) = GenerateExcelData(wnum, Bdx, weatherdataD, Bhz);//调用方法
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow, 2, BrowCount, 5,BexcelArray);// 一次性写入Excel
                    ExcelHelper.SetRangeNumberFormat(xlWorkSheet, krow, 6, BrowCount, 1, "0.0000");//数 值(Ｎ/ｍ)小数位数;
                    krow += BrowCount;

                    // 定义变量
                    double Fx, Fx1;
                    string FormulaStr;
                    double az, bz, lq1, lq2, B1;
                    // 判断线间距离公式
                    switch (defines.Text)
                    {
                        case "1":
                            az = 0.012;
                            bz = 1;
                            break;
                        case "2":
                            az = 0.015;
                            bz = Math.Sqrt(2) * 1020 / Math.Sqrt(3) / 500 + 2;
                            break;
                        case "3":
                            az = 0.012;
                            bz = 1.5;
                            break;
                        default:
                            az = 0.015;
                            bz = 816 / 500 + 2;
                            break;
                    }
                    // 线间距离初始值
                    lq2 = 3000;
                    // 迭代计算
                    do
                    {
                        lq1 = lq2;
                        Fx = Math.Pow(az * lq1 + bz, 2) - Math.Pow((az * az) * (lq1 * lq1) + 3 * az * bz * lq1 - 2 * (MGF.ls * MGF.ls) + 2 * (bz * bz), 2) / 4 / (MGF.lh * MGF.lh) - (MGF.ls * MGF.ls);
                        Fx1 = 2 * az * (az * lq1 + bz) - 2 * (2 * (az * az) * lq1 + 3 * az * bz) * ((az * az) * (lq1 * lq1) + 3 * az * bz * lq1 - 2 * (MGF.ls * MGF.ls) + 2 * (bz * bz)) / 4 / MGF.lh / MGF.lh;
                        lq2 = lq1 - Fx / Fx1;
                        lq = lq2;
                    } while (Math.Abs(lq - lq1) > 0.001);

                    lx = lq; // 控制档距取临界档距
                    // 求解新大手册公式5-34
                    switch (defines.Text)
                    {
                        case "1":
                            FormulaStr = "S>=0.012L+1";
                            B1 = 8 * (Math.Sqrt(Math.Pow(1 + 0.012 * lx, 2) - (MGF.ls * MGF.ls)) - MGF.lh) / lx / lx;
                            break;
                        case "2":
                            FormulaStr = "S>=0.015L+√2Uphe/500+2";
                            B1 = 8 * (Math.Sqrt(Math.Pow(2 + 0.015 * lx + 1020 / 500 * Math.Sqrt(2) / Math.Sqrt(3), 2) - (MGF.ls * MGF.ls)) - MGF.lh) / lx / lx;
                            break;
                        case "3":
                            FormulaStr = "S>=0.012L+1.5";
                            B1 = 8 * (Math.Sqrt(Math.Pow(1.5 + 0.012 * lx, 2) - (MGF.ls * MGF.ls)) - MGF.lh) / lx / lx;
                            break;
                        default:
                            FormulaStr = "S>=0.015L+Uphe/500+2";
                            B1 = 8 * (Math.Sqrt(Math.Pow(2 + 0.015 * lx + 816 / 500, 2) - (MGF.ls * MGF.ls)) - MGF.lh) / lx / lx;
                            break;
                    }
                    double[,] arroc7 = new double[lrnum, 1];
                    // 取导线无风、无冰的荷载
                    arroc7 = IndexArray(arroc, 0, 7);
                    for (int i = 0; i < lrnum; i++)
                    {
                        lr = arrlr[i, 0];
                        double Toc7 = arroc7[i, 0]; // 取无风无冰导线的应力值
                        oc = Bhz[6] / BDxjm / (wireLoad.hz[6] / Toc7 - B1);

                        for (int ki = 0; ki < wnum; ki++)
                        {
                            OC1 = BRts / BDxjm / 3;
                            OC2 = BRts / BDxjm / 3;
                            OC4 = 0;
                            if (ki != 6) // VB数组从1开始，C#从0开始，所以7对应6
                            {
                                do
                                {
                                    OC1 = OC2;
                                    azhi = (lr * lr) * (Bhz[6] * Bhz[6]) * BElas / 24 / oc / oc / BDxjm / BDxjm - oc + BElas * BAlpha * 0.000001 * (weatherdataD[ki, 1] - weatherdataD[6, 1]);
                                    bzhi = (lr * lr) * (Bhz[ki] * Bhz[ki]) * BElas / 24 / BDxjm / BDxjm;
                                    OC2 = OC1 - (Math.Pow(OC1, 3) + azhi * (OC1 *OC1) - bzhi) / (3 * (OC1 * OC1) + 2 * azhi * OC1);
                                    OC4 = OC2;
                                } while (Math.Abs(OC1 - OC4) > 0.01);

                                arroc[i, ki] = Math.Floor(OC4 * BDxjm);
                                arrfx[i, ki] = Math.Round(OC4 * BDxjm / Bhz[6] * ((Math.Exp(Bhz[6] * lr / 2 / OC4 / BDxjm) + Math.Exp(-Bhz[6] * lr / 2 / OC4 / BDxjm)) / 2 - 1), 2);
                            }
                            else
                            {
                                arroc[i, ki] = Math.Floor(oc * BDxjm);
                                arrfx[i, ki] = Math.Round(oc * BDxjm / Bhz[6] *((Math.Exp(Bhz[6] * lr / 2 / oc / BDxjm) + Math.Exp(-Bhz[6] * lr / 2 / oc / BDxjm)) / 2 - 1), 2);
                            }
                        }
                        if (defines.Text == "1") // 求架线百米弧垂
                        {
                            int j = 0;
                            double tx = MGF.T01;
                            while (tx <= MGF.T02)
                            {
                                OC1 = BRts / BDxjm / 3;
                                OC2 = BRts / BDxjm / 3;
                                do
                                {
                                    OC1 = OC2;
                                    azhi = (lr * lr) * (Bhz[6] * Bhz[6]) * BElas / 24 / oc / oc / BDxjm / BDxjm - oc + BElas * BAlpha * 0.000001 * (tx - Convert.ToDouble(Bcoolvalue.Text) - weatherdataD[6, 1]);
                                    bzhi = (lr * lr) * (Bhz[0] * Bhz[0]) * BElas / 24 / BDxjm / BDxjm;
                                    OC2 = OC1 - (Math.Pow(OC1, 3) + azhi * (OC1 * OC1) - bzhi) / (3 * (OC1 * OC1) + 2 * azhi * OC1);
                                    OC4 = OC2;
                                } while (Math.Abs(OC1 - OC4) > 0.01);

                                arrf100[i, j] = Math.Round(OC4 * BDxjm / Bhz[0] * ((Math.Exp(Bhz[0] * lr / 2 / OC4 / BDxjm) + Math.Exp(-Bhz[0] * lr / 2 / OC4 / BDxjm)) / 2 - 1) * 10000 / lr / lr, 4);

                                j++;
                                if (tx < MGF.T02 && tx + MGF.Tstep > MGF.T02)
                                {tx = MGF.T02;}
                                else
                                {tx += MGF.Tstep;}
                            }
                        }
                    }

                    arrCANS1 = new string[7, 5] {
                    {Bwirename.Text + "与" + wirename.Text + "配合张力、弧垂计算结果", "", "", "", ""},
                    {"控制档距：", "塔头处导地线间的水平距离Ｌs:", "", MGF.ls.ToString(), "m"},
                    {"", "塔头处导地线间的垂直距离 Ｌh:", "",MGF.lh.ToString(), "m"},
                    {"", "由线间距离配合公式" + FormulaStr + "解得 Ｌq:", "",Math.Round(lq, 4).ToString(),"m"},
                    {"", "张力计算过程中实际选用的档距值Ｌx", "", Math.Round(lq, 4).ToString(), "m"},
                    {Bwirename.Text +"各气象工况下张力计算结果(N)", "", "", "", ""},
                    {"代表档距(m)", "", "", "", ""},
                    };
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + 1, 1, 7, 5, arrCANS1);
                    krow += 6;
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + 1, 2,1, wnum,condname);
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + 2, 1,lrnum, 1,arrlr);
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + 2, 2,lrnum, wnum,arroc);//张力

                    krow = krow + 2 + lrnum;
                    ExcelHelper.SetCellValue(xlWorkSheet, krow + 1,1,$"{Bwirename.Text}各气象工况下最大弧垂计算结果(m)");
                    ExcelHelper.SetCellValue(xlWorkSheet, krow + 2, 1, $"代表档距(m)");

                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + 2, 2, 1, wnum, condname);
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + 3, 1, lrnum, 1, arrlr);
                    ExcelHelper.SetRangeValue(xlWorkSheet, krow + 3, 2, lrnum, wnum, arrfx);//弧垂

                    krow = krow + 4 + lrnum;

                    if (defines.Text == "1") // 求架线百米弧垂
                    {
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow, 1,3, 1,new string[3, 3] { { Bwirename.Text + "架线百米弧垂计算结果f100(m)", "", "" }, { "考虑初伸长影响所降气温值(℃)", "", "-" + Bcoolvalue.Text }, { "代表档距(m)", "", "" } });
                        int j = 0;
                        double tx = MGF.T01;

                        // 写入温度范围
                        while (tx <= MGF.T02)
                        {
                            xlWorkSheet.Cells[krow + 2, 2 + j] = tx + " ℃";
                            j++;
                            if (tx < MGF.T02 && tx + MGF.Tstep > MGF.T02)
                            {tx = MGF.T02; }
                            else
                            {tx += MGF.Tstep;}
                        }
                        // 写入代表档距数据
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow + 3, 1, lrnum, 1, arrlr);
                        // 写入百米弧垂计算结果
                        ExcelHelper.SetRangeValue(xlWorkSheet, krow + 3, 2, lrnum, Njx, arrf100);
                    }
                }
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
        private double SafeConvertToDouble(string input, double defaultValue = 0)
        {
            if (double.TryParse(input, out double result))
            {
                return result;
            }
            // 转换失败时返回默认值（可根据需求调整）
            return defaultValue;
        }
        /// <summary>
        /// 
        /// </summary>
        /// <param name="weatherData"></param>
        /// <returns></returns>
        public static double[,] ConvertWeatherData(object[,] weatherData)
        {
            if (weatherData == null)
                throw new ArgumentNullException(nameof(weatherData));

            int rowCount = weatherData.GetLength(0);
            int colCount = weatherData.GetLength(1);

            if (colCount != 4)
                throw new ArgumentException("输入数组必须是4列", nameof(weatherData));

            double[,] result = new double[rowCount, 4];

            for (int i = 0; i < rowCount; i++)
            {
                // 跳过第0列，只处理1、2、3列
                for (int j = 1; j < 4; j++)
                {
                    object value = weatherData[i, j];
                    if (value == null)
                        throw new InvalidCastException($"第{i}行第{j}列值为null");

                    result[i, j] = Convert.ToDouble(value);
                }
            }

            return result;
        }
        /// <summary>
        /// 根据dx、weatherdata、hz数组生成excel数据
        /// </summary>
        /// <param name="wnum"></param>
        /// <param name="dx"></param>
        /// <param name="weatherdata"></param>
        /// <param name="hz"></param>
        /// <returns></returns>

        public static (object[,] excelArray, int rowCount) GenerateExcelData(int wnum, double[,] dx, double[,] weatherdata, double[] hz)
        {
            double[,] arr = new double[wnum, 1];
            double pg;
            int npg, pnum = 0;

            List<object[]> excelData = new List<object[]>();
            excelData.Add(new object[] { "自荷载", "", "Ｐ1  ( 0 , 0 )", "", hz[0] });
            arr = IndexArray(dx, 0, 2);
            // 计算非零荷载数量
            for (int i = 0; i < wnum; i++)
            {
                if (arr[i, 0] > 0)
                { pnum++; }
            }
            // 先添加所有冰荷载数据
            for (int i = pnum; i >= 1; i--)
            {
                npg = LargeArrayID(arr, i);
                pg = arr[npg, 0];
                excelData.Add(new object[] { "冰荷载", "", $"Ｐ2 ({weatherdata[npg, 3]} , 0 )", "", pg });
            }

            // 再添加所有自荷载加冰荷载数据
            for (int i = pnum; i >= 1; i--)
            {
                npg = LargeArrayID(arr, i);
                pg = arr[npg, 0];
                excelData.Add(new object[] { "自荷载加冰荷载", "", $"Ｐ3 ({weatherdata[npg, 3]}, 0 )", "", pg + hz[0] });
            }

            // 重新初始化数组和变量
            arr = IndexArray(dx, 0, 3);
            pnum = 0; double pg0 = 0;

            // 再次计算非零荷载数量
            for (int i = 0; i < wnum; i++)
            {
                if (arr[i, 0] > 0)
                { pnum++; }
            }

            // 处理无冰时的风荷载
            for (int i = pnum; i >= 1; i--)
            {
                npg = LargeArrayID(arr, i);
                pg = arr[npg, 0];

                if (pg > pg0)
                {
                    double weatherVal3 = weatherdata[npg, 3];
                    if (weatherVal3 == 0)
                    { excelData.Add(new object[] { "无冰时的风荷载", "", $"Ｐ4 ({weatherdata[npg, 3]} , {weatherdata[npg, 2]} )", "", pg }); }
                }
                pg0 = pg;
            }
            // 处理覆冰时的风荷载
            for (int i = pnum; i >= 1; i--)
            {
                npg = LargeArrayID(arr, i);
                pg = arr[npg, 0];
                double weatherVal3 = weatherdata[npg, 3];
                if (weatherVal3 > 0)
                { excelData.Add(new object[] { "覆冰时的风荷载", "", $"Ｐ5 ( {weatherdata[npg, 3]} , {weatherdata[npg, 2]} )", "", pg }); }
            }
            // 处理无冰时的综合荷载
            for (int i = pnum; i >= 1; i--)
            {
                npg = LargeArrayID(arr, i);
                pg = arr[npg, 0];
                if (pg > pg0)
                {
                    double weatherVal3 = weatherdata[npg, 3];
                    if (weatherVal3 == 0)
                    { excelData.Add(new object[] { "无冰时的综合荷载", "", $"Ｐ6 ( {weatherdata[npg, 3]} , {weatherdata[npg, 2]} )", "", hz[npg] }); }
                }
                pg0 = pg;
            }
            // 处理覆冰时的综合荷载
            for (int i = pnum; i >= 1; i--)
            {
                npg = LargeArrayID(arr, i);
                pg = arr[npg, 0];
                double weatherVal3 = weatherdata[npg, 3];
                if (weatherVal3 > 0)
                { excelData.Add(new object[] { "覆冰时的综合荷载", "", $"Ｐ7 ({weatherdata[npg, 3]}, {weatherdata[npg, 2]})", "", hz[npg] }); }
            }

            object[,] excelArray = new object[excelData.Count, 5];//创建一个二维数组将List<object[]> excelData放进去，以便一次性导入excel
            for (int i = 0; i < excelData.Count; i++)
            {
                for (int j = 0; j < 5; j++)
                { excelArray[i, j] = excelData[i][j]; }
            }

            return (excelArray, excelData.Count);
        }

        public static double[,] IndexArray(double[,] arrA, int row_num, int column_num)
        {
            if (arrA == null)
            {
                throw new ArgumentNullException("输入数组不能为null");
            }

            int rank = arrA.Rank;
            if (rank != 2)
            {
                throw new ArgumentException("操作方法的对象不是二维数组，引用失败！");
            }

            int m = arrA.GetLength(0);  // 行数
            int n = arrA.GetLength(1);  // 列数
            int row = row_num + arrA.GetLowerBound(0) - 1;
            int col = column_num + arrA.GetLowerBound(1) - 1;

            if (row_num == 0 && column_num == 0)
            {
                return arrA;
            }
            else if (row_num == 0 && column_num > 0)  // 取一整列
            {
                double[,] aRes = new double[m, 1];
                for (int i = 0; i < m; i++)
                {
                    aRes[i, 0] = arrA[i + arrA.GetLowerBound(0), col];
                }
                return aRes;
            }
            else if (row_num > 0 && column_num == 0)  // 取一整行
            {
                double[,] aRes = new double[1, n];
                for (int i = 0; i < n; i++)
                {
                    aRes[0, i] = arrA[row, i + arrA.GetLowerBound(1)];
                }
                return aRes;
            }
            else if (row_num > 0 && column_num > 0)
            {
                double[,] singleElement = new double[1, 1];
                singleElement[0, 0] = arrA[row, col];
                return singleElement;
            }
            else
            {
                throw new ArgumentException("数组输出参数错误，引用失败！");
            }
        }

        /// <summary>
        /// 根据数组中的最大值，返回该最大值所在行的索引
        /// </summary>
        /// <param name="arrA"></param>
        /// <param name="row_num"></param>
        /// <param name="column_num"></param>
        /// <returns></returns>
        public static object IndexArray01(object arrA, int row_num, int column_num)
        {
            if (arrA is Array arr)
            {
                int rank = arr.Rank;
                if (rank != 2)
                {
                    throw new ArgumentException("操作方法的对象不是二维数组，引用失败！");
                }

                int m = arr.GetLength(0);  // 行数
                int n = arr.GetLength(1);  // 列数
                int row = (int)(row_num + arr.GetLowerBound(0) - 1);
                int col = (int)(column_num + arr.GetLowerBound(1) - 1);

                if (row_num == 0 && column_num == 0)
                {
                    return arr;
                }
                else if (row_num == 0 && column_num > 0)  // 取一整列
                {
                    object[,] aRes = new object[m, 1];
                    for (int i = 0; i < m; i++)
                    {
                        aRes[i, 0] = arr.GetValue(i + arr.GetLowerBound(0), col);
                    }
                    return aRes;
                }
                else if (row_num > 0 && column_num == 0)  // 取一整行
                {
                    object[] aRes = new object[n];
                    for (int i = 0; i < n; i++)
                    {
                        aRes[i] = arr.GetValue(row, i + arr.GetLowerBound(1));
                    }
                    return aRes;
                }
                else if (row_num > 0 && column_num > 0)
                {
                    return arr.GetValue(row, col);
                }
                else
                {
                    throw new ArgumentException("数组输出参数错误，引用失败！");
                }
            }
            else
            {
                throw new ArgumentException("操作方法的对象不是数组，引用失败！");
            }
        }
        /// <summary>
        /// 计算F数组（极简版，无冗余判断）
        /// </summary>
        /// <param name="lr"></param>
        /// <param name="hz"></param>
        /// <param name="Elas"></param>
        /// <param name="ElasAlpha"></param>
        /// <param name="weatherdata"></param>
        /// <param name="TmaxSq"></param>
        /// <param name="Tmaxp"></param>
        /// <param name="TpjSq"></param>
        /// <param name="Tpjp"></param>
        /// <returns></returns>
        private double[] CalculateFArray(double lr, double[] hz, double Elas, double ElasAlpha, double[,] weatherdata,double TmaxSq,double Tmaxp,double TpjSq, double Tpjp)
        {
            // 初始化F数组（固定长度4，对应索引0-3）
            double[] F = new double[4];

            // 批量计算每个索引的F值（逻辑内聚，外部无需关心）
            for (int i = 0; i < F.Length; i++)
            {
                double baseValue = lr * lr * hz[i] * hz[i] * Elas / 24;
                if (i == 1)
                {
                    F[i] = baseValue / TpjSq - Tpjp - ElasAlpha * 0.000001 * weatherdata[i, 1];
                }
                else
                {
                    F[i] = baseValue / TmaxSq - Tmaxp - ElasAlpha * 0.000001 * weatherdata[i, 1];
                }
            }

            return F;
        }

        /// <summary>
        /// 计算导线荷载（极简版，无冗余判断）
        /// </summary>
        /// <param name="Wire_diameter">导线外径(mm)</param>
        /// <param name="Wire_weight">导线单位长度重量(kg/m)</param>
        /// <param name="weatherdata">气象数据数组 [工况, 列]：列2=风速，列3=覆冰厚度</param>
        /// <returns>包含dx、ARR、hz的结果类</returns>
        public class WireLoadSimpleResult
        {
            public double fgrh1 { get; set; }
            public double fgrh2 { get; set; }
            public double[] Bc { get; set; }
            public double[] aL { get; set; }
            public double[] bf { get; set; }
            public double[] a { get; set; }

            public double Usc { get; set; }
            public double[,] dx { get; set; }
            public double[,] ARR { get; set; }
            public double[] hz { get; set; }
        }

        private WireLoadSimpleResult CalculateWireLoad(double Wire_diameter, double Wire_weight, double[] Hjz, double[,] weatherdata)
        {
            // 初始化返回结果
            WireLoadSimpleResult result = new WireLoadSimpleResult();

            // 获取工况数量
            int weatherconditionnum = weatherdata.GetLength(0);

            // 声明变量
            double I10 = 0, fgrh1 = 0, fgrh2 = 0, Usc = 0;
            double[] Bc = new double[weatherconditionnum];
            double[] aL = new double[weatherconditionnum];
            double[] bf = new double[weatherconditionnum];
            double[] a = new double[weatherconditionnum];

            // 初始化输出数组

            double[,] dx = new double[weatherconditionnum, 3];
            double[] hz = new double[weatherconditionnum];
            double[,] ARR = null;

            if (NewVersion.Checked) // 新国标DLT 5582-2020
            {
                // 地面粗糙度系数
                switch (Grh0.Text)
                {
                    case "A":
                        I10 = 0.12; fgrh1 = 1.284; fgrh2 = 0.12; break;
                    case "B":
                        I10 = 0.14; fgrh1 = 1; fgrh2 = 0.15; break;
                    case "C":
                        I10 = 0.23; fgrh1 = 0.544; fgrh2 = 0.22; break;
                    case "D":
                        I10 = 0.39; fgrh1 = 0.262; fgrh2 = 0.3; break;
                }
                Usc = Wire_diameter < 17 ? 1.1 : 1;

                // 计算荷载和系数
                for (int i = 0; i < weatherconditionnum; i++)
                {
                    Bc[i] = 0.9 * (1 + 2 * 2.5 * I10 * Math.Pow(Hjz[i] / 10, -fgrh2));
                    aL[i] = 1 / (1 + 5 * I10 * Math.Pow(Hjz[i] / 10, -fgrh2));

                    dx[i, 0] = Wire_weight * Global.CalPara.TxG;
                    dx[i, 1] = Global.CalPara.TxG * Global.CalPara.TxIcedensity * Global.Pi * weatherdata[i, 3] * (weatherdata[i, 3] + Wire_diameter) / 1000;

                    if (weatherdata[i, 3] == 0)
                    { 
                        dx[i, 2] = fgrh1 * Math.Pow(Hjz[i] / 10, 2 * fgrh2) * Math.Pow(weatherdata[i, 2], 2) * (Wire_diameter + 2 * weatherdata[i, 3]) * Usc * Bc[i] * aL[i] / 1600;
                    }
                    else
                    { 
                        dx[i, 2] = fgrh1 * Math.Pow(Hjz[i] / 10, 2 * fgrh2) * Math.Pow(weatherdata[i, 2], 2) * (Wire_diameter + 2 * weatherdata[i, 3]) * 1.1 * Bc[i] * aL[i] / 1600;
                    }
                    hz[i] = Math.Sqrt(Math.Pow(dx[i, 0] + dx[i, 1], 2) + Math.Pow(dx[i, 2], 2));
                }

                // 赋值ARR数组（3列）
                ARR = new double[weatherconditionnum, 3];
                for (int i = 0; i < weatherconditionnum; i++)
                {
                    ARR[i, 0] = Bc[i];
                    ARR[i, 1] = aL[i];
                    ARR[i, 2] = 0.9;
                }
            }
            else // 旧规范GB50545-2010
            {
                // 地面粗糙度系数
                switch (Grh0.Text)
                {
                    case "A":
                        fgrh1 = 1.379; fgrh2 = 0.12; break;
                    case "B":
                        fgrh1 = 1; fgrh2 = 0.16; break;
                    case "C":
                        fgrh1 = 0.616; fgrh2 = 0.22; break;
                    case "D":
                        fgrh1 = 0.318; fgrh2 = 0.3; break;
                }
                Usc = Wire_diameter < 17 ? 1.2 : 1.1;

                // 计算覆冰增大系数和风压不均匀系数
                for (int i = 0; i < weatherconditionnum; i++)
                {
                    // 覆冰增大系数B
                    double icethickness = weatherdata[i, 3];
                    if (icethickness == 0)// Then '无冰工况，覆冰增大系数B=1
                    { bf[i] = 1; }
                    else if (icethickness <= 5)
                    { bf[i] = Global.CalPara.Bf1; }
                    else if (icethickness <= 10)
                    { bf[i] = Global.CalPara.Bf2; }
                    else if (icethickness <= 15)
                    { bf[i] = Global.CalPara.Bf3; }
                    else if (icethickness <= 20)
                    { bf[i] = Global.CalPara.Bf4; }
                    else if (icethickness <= 25)
                    { bf[i] = Global.CalPara.Bf5; }
                    else if (icethickness <= 30)
                    { bf[i] = Global.CalPara.Bf6; }
                    else if (icethickness <= 40)
                    { bf[i] = Global.CalPara.Bf7; }
                    else if (icethickness <= 50)
                    { bf[i] = Global.CalPara.Bf8; }
                    else if (icethickness > 0)
                    { bf[i] = Global.CalPara.Bf9; }
                    else
                    { bf[i] = 1.0; }

                    // 风压不均匀系数
                    double windspeed = weatherdata[i, 2];
                    switch (windspeed)
                    {
                        case var _ when windspeed >= 31.5:
                            a[i] = 0.7;
                            break;
                        case var _ when windspeed >= 27:
                            a[i] = 0.75;
                            break;
                        case var _ when windspeed >= 20:
                            a[i] = 0.85;
                            break;
                        default:
                            a[i] = 1;
                            break;
                    }
                }
                // 计算荷载
                for (int i = 0; i < weatherconditionnum; i++)
                {
                    dx[i, 0] = Wire_weight * Global.CalPara.TxG;
                    dx[i, 1] = Global.CalPara.TxG * Global.CalPara.TxIcedensity * Global.Pi * weatherdata[i, 3] * (weatherdata[i, 3] + Wire_diameter) / 1000;

                    if (weatherdata[i, 3] == 0)
                        dx[i, 2] = fgrh1 * Math.Pow(Hjz[i] / 10, 2 * fgrh2) * Math.Pow(weatherdata[i, 2], 2) * Wire_diameter * Usc * a[i] * bf[i] / 1600;
                    else
                        dx[i, 2] = fgrh1 * Math.Pow(Hjz[i] / 10, 2 * fgrh2) * Math.Pow(weatherdata[i, 2], 2) * (Wire_diameter + 2 * weatherdata[i, 3]) * a[i] * bf[i] * 1.2 / 1600;

                    hz[i] = Math.Sqrt(Math.Pow(dx[i, 0] + dx[i, 1], 2) + Math.Pow(dx[i, 2], 2));
                }

                // 赋值ARR数组（2列）
                ARR = new double[weatherconditionnum, 2];
                for (int i = 0; i < weatherconditionnum; i++)
                {
                    ARR[i, 0] = a[i];
                    ARR[i, 1] = bf[i];
                }
            }

            // 赋值返回结果
            result.fgrh1 = fgrh1;
            result.fgrh2 = fgrh2;
            result.Bc = Bc;
            result.aL = aL;
            result.bf = bf;
            result.a = a;
            result.Usc = Usc;
            result.dx = dx;
            result.ARR = ARR;
            result.hz = hz;
            return result;
        }
 

        /// <summary>
        /// 根据数组中的最大值，返回该最大值所在行的索引
        /// </summary>
        /// <param name="arrA"></param>
        /// <param name="km"></param>
        /// <returns></returns>
        /// 
        public static int LargeArrayID(object arrA, int km)
        {
            // 确认输入是数组（虽然你已确认，但保留检查确保安全）
            if (!(arrA is Array arr))
                throw new ArgumentException("输入参数不是数组");

            int m = arr.GetLength(0);
            int[] ID = new int[m];

            // 初始化索引数组
            for (int i = 0; i < m; i++)
                ID[i] = i;

            // 预计算所有需要比较的值（针对double类型数组优化）
            double[] values = new double[m];
            int rank = arr.Rank;            
            if (rank == 2)// 处理二维double数组（取第0列）
            {
                var double2D = (double[,])arr;
                for (int i = 0; i < m; i++)
                    values[i] = double2D[i, 0];
            }
            
            else if (rank == 1)// 处理一维double数组
            {
                var double1D = (double[])arr;
                Array.Copy(double1D, values, m);
            }
            // 使用快速排序（O(n log n)）替代原有的O(n²)排序
            Array.Sort(ID, (a, b) => values[b].CompareTo(values[a])); // 降序排序

            // 验证索引有效性
            if (km < 1 || km > m)
                throw new ArgumentOutOfRangeException(nameof(km), "km值超出有效范围");
            return ID[km - 1];
        }

        /// <summary>
        /// 将List<object[]>转换为二维数组
        /// </summary>
        /// <param name="list"></param>
        /// <returns></returns>
        public static string[,] To2DArray(List<string[]> list)
        {
            // 处理空列表情况
            if (list == null || list.Count == 0)
            {
                return new string[0, 0];
            }
            // 获取行数和列数
            int rowCount = list.Count;
            int colCount = list[0]?.Length ?? 0;
            // 创建二维数组
            string[,] result = new string[rowCount, colCount];
            // 复制数据
            for (int i = 0; i < rowCount; i++)
            {
                string[] row = list[i];
                // 处理可能的空行
                if (row == null)
                {
                    continue;
                }
                // 复制当前行的元素，防止索引越界
                for (int j = 0; j < Math.Min(row.Length, colCount); j++)
                {
                    result[i, j] = row[j];
                }
            }
            return result;
        }

        private void NewDATA1()//dataGridView1的数据根据其他控件的变化而变化
        {
            dataGridView1.ColumnCount = 4; // 设置dataGridView1列数
            dataGridView1.RowCount = 18; // 设置dataGridView1行数
            string query = "SELECT * FROM wire WHERE name = @wirename";
            var parameters = new List<MySqlParameter> { new MySqlParameter("@wirename", wirename.Text.Trim()) };
            Conductor Wirename = Global.dbSystem.GetDataTable(query, parameters.ToArray()).ToSingleModel<Conductor>();
            WeatherCondition weatherS = WeatherCondition.GetWeatherCondition(Weathername.Text, Convert.ToDouble(Wirename.coolvalue), Grh0.Text, Convert.ToDouble(Hjz0.Value));//调用WeatherCondition，这个方法写在模块的weatherCondition里

            for (int i = 0; i < 18; i++)
            {
                for (int j = 0; j < 4; j++)
                {
                    dataGridView1.Rows[i].Cells[0].Value = weatherS.calweather[i].name;//工况名称
                    dataGridView1.Rows[i].Cells[1].Value = weatherS.calweather[i].Temperature;//气温(℃)
                    dataGridView1.Rows[i].Cells[2].Value = weatherS.calweather[i].WindSpeed;//风速(m/s)
                    dataGridView1.Rows[i].Cells[3].Value = weatherS.calweather[i].IceValue;//覆冰(mm)
                }
                if (i <= 10)
                { dataGridView1.Rows[i].ReadOnly = true; }
                else
                { dataGridView1.Rows[i].DefaultCellStyle.ForeColor = Color.Red; }
            }           

        }
        private void NewDATA2()//dataGridView2的数据根据其他控件的变化而变化
        {
            for (int i = 1; i <= 3; i++)
            {
                dataGridView2.Rows[0].Cells[i].Value = dataGridView1.Rows[3].Cells[i].Value;
                dataGridView2.Rows[1].Cells[i].Value = dataGridView1.Rows[2].Cells[i].Value;
            }
            dataGridView2.Rows[0].Cells[0].Value = "荷载覆冰";
            dataGridView2.Rows[1].Cells[0].Value = "荷载大风";
            dataGridView2.Rows[0].Cells[4].Value = Hjzb.Value.ToString();
            dataGridView2.Rows[1].Cells[4].Value = Hjzb.Value.ToString();            
        }
    }
}

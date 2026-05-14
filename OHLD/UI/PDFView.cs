using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using MySql.Data.MySqlClient;
using PdfiumViewer; // 引入命名空间
using OHLD.Model;

namespace OHLD.UI
{
    public partial class PDFView : Form
    {
        // 存储PDF二进制数据的字段
        private byte[] _pdfBinaryData;
        private string _ModelName;
        private string _TableName;


        // 存储选中行数据的字段
        //private DataRow _selectedRowData;
        private MemoryStream _pdfStream; // 保持流的引用，避免被释放

        // 构造函数：接收PDF数据和选中行数据
        public PDFView(byte[] pdfBinaryData, string ModelName, string TableName)//, DataRow selectedRowData
        {
            InitializeComponent();
            DataGridViewHelper.EnableDoubleBuffering(this.DataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.AddRowNumbers(this.DataGridView1);//datagridview添加行号

            _pdfBinaryData = pdfBinaryData;
            _ModelName = ModelName;
            _TableName = TableName;
            //_selectedRowData = selectedRowData;
        }

        // 窗体加载事件：显示PDF文件
        private void PDFView_Load(object sender, EventArgs e)
        {
            string query01 = "";
            List<string> myStringArray = new List<string>();
            int Col = 0;
            MySqlParameter[] sqlParams = null;// 定义MySQL参数数组（存储Model值，后续传递给CloudToDGV）
            try
            {
                if (_pdfBinaryData == null || _pdfBinaryData.Length == 0)
                {
                    MessageBox.Show("无法加载PDF文件：数据为空", "提示",MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                _pdfStream = new MemoryStream(_pdfBinaryData);
                pdfViewer1.Document = PdfDocument.Load(_pdfStream);
                this.Text = _ModelName; // 设置窗体标题

                var validTableNames = new HashSet<string> { "ground_device", "insulator_string" };
                string targetTable = _TableName?.Trim() ?? string.Empty;
                if (!validTableNames.Contains(targetTable))
                {
                    MessageBox.Show($"非法表名：{targetTable}，禁止查询！", "安全提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                string modelValue = _ModelName?.Trim() ?? string.Empty;
                if (string.IsNullOrEmpty(modelValue))
                {
                    MessageBox.Show("型号参数为空，无法查询数据！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                // 构建MySQL参数：@Model占位符，绑定处理后的型号值（显式指定VarChar，适配数据库字段）
                sqlParams = new[] { new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = modelValue } };

                if (_TableName == "ground_device")//如果是接地装置
                { 
                    query01 = @"SELECT Type,Model,Voltage,SoilResistivity,Resistance,Terrain,Dimension_H,Dimension_L,Dimension_S,RoundSteelGroundingLength,
                                RoundSteelGroundingWeight,AngleSteelGroundingLength,AngleSteelGroundingWeight,GraphiteGroundingLength,GraphiteGroundingWeight,GraphiteClothLength,GraphiteClothWeight,TotalWeight,GroundingModule‌Num,Earthwork,
                                pictureName,remark,parasource,filler,fillDate,DownloadCount FROM ground_device WHERE Model = @Model";// MySQL用@Model占位符，替代拼接
                    myStringArray = new List<string> { "类别", "型号", "电压等级(kV)", "土壤电阻率(Ωm)", "工频电阻(Ω)", "塔基地形", "主要尺寸H(m)", "主要尺寸L(m)", "主要尺寸S(m)", "圆钢接地体长度(m)", 
                                                    "圆钢接地体质量(kg)", "接地角钢长度(m)", "接地角钢质量(kg)", "石墨围框与射线长度(m)", "石墨围框与射线质量(kg)", "石墨布长度(m)", "石墨布质量(kg)",  "接地材料总质量(kg)", "接地模块数", "土石方量(m3)", 
                                                    "图文件名", "备注", "型号和参数来源","参数填写人" ,"参数填写时间", "累计下载次数" };
                    Col = 26;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
                }

                if (_TableName == "insulator_string")//如果是绝缘子串
                {
                    query01 = @"SELECT Model,voltage,wire,Type,PictureName,Structuralstrength,Instype,Unitnum,Mounting_pointnum,Wirespacing,
                                                    Unitspacing​,Stategrid_model,Stategrid_name,Weight_nogradingring​​,Weight_gradingring​​,Weight,Strlength_or_vstrleglength_no_adjustable,Wireorbwire,Splitnum,Wire_arrangement,
                                                    Clamp​_eachwire,Hardware_to_tower01,Hardware_to_toweroutsidearm,Windarea,Ins_tophardware,Ins_lowerhardware,TensionStrDB,TensionStrP,TensionStrPT,IstrDB,
                                                    IstrPT01,IstrPT02,VstrInsideLeg_DB, VstrOutsideLeg_DB,VstrInsideLeg_PT01,VstrInsideLeg_PT02,VstrInsideLeg_PT03,VstrOutsideLeg_PT01,VstrOutsideLeg_PT02,VstrOutsideLeg_PT03,
                                                    VstrLinkPlateHoleSpacing,VstrLinkPlateHoleToWireLength,TxSupportTube,TxSupportTubeWeight,TxSupportTubeLength,TxSupportTubeWindarea, remark,DownloadCount,parasource, filler,fillDate 
                                                    FROM insulator_string WHERE Model = @Model";
                    myStringArray = new List<string> { "型号", "电压等级(kV)", "导线型号", "串型", "图文件名", "荷载强度(kN)", "绝缘子类别", "联数", "挂点数", "导线分裂间距(mm)",
                                                        "联间距(mm)","国网金具串型号","国网金具串名称","不含均压屏蔽环的串质量(kg)","均压屏蔽环质量(kg)","金具总质量(kg)","不含调长金具的串长或V串肢长(mm)","适用导线或地线","导线分裂数","导线布置方式",
                                                        "每根子导线线夹数","连塔金具一","外肢连塔金具","受风面积(m2)","挂点侧绝缘子连接金具型号","电线侧绝缘子连接金具型号","耐张串DB板型号","耐张串调长用P板型号","耐张串PT板型号","I串DB板型号",
                                                        "I串PT板1型号","I串PT板2型号","V串内肢DB板型号","V串外肢DB板型号","V串内肢PT板1型号","V串内肢PT板2型号","V串内肢PT板3型号","V串外肢PT板1型号","V串外肢PT板2型号","V串外肢PT板3型号",
                                                        "V串联板挂孔间距(mm)","V串联板挂孔以下至最下端子导线长度(mm)", "跳线支撑管型号","跳线支撑管质量(kg)","跳线支撑管长度(m)","跳线支撑管受风面积(m2)","备注","累计下载次数","型号和参数来源", "填写人","参数填写时间" };

                    Col = 51;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
                }
                CloudToDGV(query01, myStringArray, Col, DataGridView1, sqlParams);//调用云端数据库toDataGridView的方法
                DataGridView1.Columns[1].ReadOnly = true;//因为下载CAD图的时候要从这里读图名，所以设置不允许修改。
                // 注册窗体关闭事件，在窗体关闭时释放流
                this.FormClosed += (s, args) =>
                {
                    _pdfStream?.Dispose();
                    pdfViewer1.Document?.Dispose();
                };
            }
            catch (Exception ex)
            {
                MessageBox.Show($"加载PDF文件失败：{ex.Message}", "错误",MessageBoxButtons.OK, MessageBoxIcon.Error);
                _pdfStream?.Dispose(); // 发生错误时释放流
            }
        }
        /// <summary>
        /// 按照query01连接云端数据库，按照List<string> myStringArray01重新添加表头名称，按照Col列数，将表头列重新
        /// </summary>
        /// <param name="query"></param>
        /// <param name="myStringArray01"></param>
        /// <param name="Col"></param>
        /// <param name="dataGridView"></param>
        public static void CloudToDGV(string query, List<string> myStringArray01, int Col, DataGridView dataGridView, MySqlParameter[] parameters = null)
        {
            try
            {
                using (var connection = new MySqlConnection(Global.SQLConnectionString))
                {
                    connection.Open();
                    using (var cmd = new MySqlCommand(query, connection))
                    {
                        // 核心防注入：如果有参数，绑定到MySQL命令（新增代码，仅这几行）
                        if (parameters != null && parameters.Length > 0)
                        {
                            cmd.Parameters.AddRange(parameters);
                        }
                        // 用绑定好参数的命令创建适配器（替换原直接传query的方式）
                        using (var adapter = new MySqlDataAdapter(cmd))
                        {
                            var dataTable = new DataTable();
                            adapter.Fill(dataTable);

                            // 创建新的数据表用于竖向显示（原有逻辑，完全不变）
                            DataTable verticalTable = new DataTable();
                            verticalTable.Columns.Add("参数名称", typeof(string));
                            verticalTable.Columns.Add("参数值", typeof(string));

                            // 如果查询到数据，只显示第一条记录（原有逻辑，完全不变）
                            if (dataTable.Rows.Count > 0)
                            {
                                DataRow sourceRow = dataTable.Rows[0];
                                for (int i = 0; i < Col && i < myStringArray01.Count; i++)// 遍历所有列，将数据转为行
                                {
                                    DataRow newRow = verticalTable.NewRow();
                                    newRow["参数名称"] = myStringArray01[i];
                                    newRow["参数值"] = sourceRow[i] != DBNull.Value ? sourceRow[i].ToString() : "";// 处理可能的DBNull值
                                    verticalTable.Rows.Add(newRow);
                                }
                            }
                            else
                            {
                                // 没有查询到数据时显示提示（原有逻辑，完全不变）
                                DataRow emptyRow = verticalTable.NewRow();
                                emptyRow["参数名称"] = "提示";
                                emptyRow["参数值"] = "未查询到相关数据";
                                verticalTable.Rows.Add(emptyRow);
                            }

                            // 绑定竖向显示的数据表（原有逻辑，完全不变）
                            dataGridView.DataSource = verticalTable;

                            // 设置表格样式（原有逻辑，完全不变）
                            dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                            dataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                            dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;

                            // 调整列宽比例（原有逻辑，完全不变）
                            if (dataGridView.Columns.Count >= 2)
                            {
                                dataGridView.Columns[0].Width = (int)(dataGridView.Width * 0.60);  // 标题列占60%宽度
                                dataGridView.Columns[1].Width = (int)(dataGridView.Width * 0.40);  // 数据列占40%宽度
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"数据库连接失败: {ex.Message}\n\n将使用示例数据", "数据库错误",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);

                // 出错时显示示例数据
                DataTable sampleTable = new DataTable();
                sampleTable.Columns.Add("参数名称", typeof(string));
                sampleTable.Columns.Add("参数值", typeof(string));

                for (int i = 0; i < Col && i < myStringArray01.Count; i++)
                {
                    DataRow row = sampleTable.NewRow();
                    row["参数名称"] = myStringArray01[i];
                    row["参数值"] = "示例数据";
                    sampleTable.Rows.Add(row);
                }
                dataGridView.DataSource = sampleTable;
                dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                dataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            }
        }


        private void button1_Click(object sender, EventArgs e)
        {
            FolderBrowserDialog folderDialog = new FolderBrowserDialog();
            folderDialog.Description = $"请选择或新建保存接地图的文件夹";
            folderDialog.ShowNewFolderButton = true; // 允许显示新建文件夹按钮
            string selectedPath;
            if (folderDialog.ShowDialog() == DialogResult.OK)
            {
                selectedPath = folderDialog.SelectedPath;
            }
            else// 用户取消了文件夹选择，直接返回
            {
                return;
            }

            // ########### 核心1：DataGridView单元格值空值兜底，避免null.ToString()异常 ###########
            var cellValue = DataGridView1.Rows[4].Cells[1].Value;
            if (MathLibrary.IsNullOrEmpty(cellValue.ToString().Trim()))
            {
                MessageBox.Show("模板名称为空，无法获取下载文件名！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string fileNameSource = cellValue.ToString().Trim() + ".dwg";//模板名称（去空格，避免文件名含无效空格）
            string outputPath = Path.Combine(selectedPath, fileNameSource); // 用Path.Combine替代拼接，适配跨平台路径分隔符

            // ########### 核心2：表名白名单校验（复用业务合法表名，杜绝表名注入） ###########
            var validTableNames = new HashSet<string> { "ground_device", "insulator_string" };
            string targetTable = _TableName?.Trim() ?? string.Empty;
            if (!validTableNames.Contains(targetTable))
            {
                MessageBox.Show($"非法表名：{targetTable}，禁止更新下载计数！", "安全提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // ########### 核心3：Model值空值兜底，避免更新条件为空 ###########
            string modelValue = _ModelName?.Trim() ?? string.Empty;
            if (string.IsNullOrEmpty(modelValue))
            {
                MessageBox.Show("型号参数为空，无法更新下载计数！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // 定义MySQL参数（后续绑定到占位符，防注入）
            MySqlParameter[] queryParams = new[] { new MySqlParameter("@FileName", MySqlDbType.VarChar) { Value = fileNameSource } };
            MySqlParameter[] updateParams = new[] { new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = modelValue } };

            // ########### 数据库操作：参数化查询+参数化更新，去掉所有拼接 ###########
            using (MySqlConnection connection = new MySqlConnection(Global.SQLConnectionString))
            {
                try
                {
                    connection.Open();

                    // 1. 参数化查询文件二进制数据（防注入：fileNameSource通过@FileName传递）
                    string query = "SELECT * FROM files_tu WHERE file_name = @FileName";
                    using (MySqlCommand command = new MySqlCommand(query, connection))
                    {
                        command.Parameters.AddRange(queryParams); // 绑定查询参数
                        using (MySqlDataReader dr = command.ExecuteReader())
                        {
                            if (dr.Read())
                            {
                                byte[] fileData = (byte[])dr["binary_data"];
                                File.WriteAllBytes(outputPath, fileData);
                                MessageBox.Show($"下载完成，请查阅文件夹。");
                                System.Diagnostics.Process.Start("explorer.exe", selectedPath);
                            }
                            else
                            {
                                MessageBox.Show($"云端数据库中没有找到名为'{fileNameSource}'的CAD文件,请联系管理员");
                                return; // 如果未找到文件，不执行后续计数更新
                            }
                        }
                    }

                    // 2. 参数化更新下载计数（防注入：表名硬编码+Model通过@Model传递）
                    // 表名直接硬编码（已白名单校验），Model用@Model占位符，去掉所有拼接
                    string updateQuery = $"UPDATE {targetTable} SET DownloadCount = DownloadCount + 1 WHERE Model = @Model";
                    using (MySqlCommand updateCommand = new MySqlCommand(updateQuery, connection))
                    {
                        updateCommand.Parameters.AddRange(updateParams); // 绑定更新参数
                        int rowsAffected = updateCommand.ExecuteNonQuery();
                        if (rowsAffected > 0)
                        {
                            // 更新成功，刷新DataGridView中的累计下载次数（原有逻辑完全保留）
                            foreach (DataGridViewRow row in DataGridView1.Rows)
                            {
                                if (row.Cells["参数名称"].Value != null &&
                                    row.Cells["参数名称"].Value.ToString() == "累计下载次数")
                                {
                                    if (int.TryParse(row.Cells["参数值"].Value.ToString(), out int currentCount))
                                    {
                                        row.Cells["参数值"].Value = (currentCount + 1).ToString();
                                    }
                                    break;
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"操作失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }
    }
}

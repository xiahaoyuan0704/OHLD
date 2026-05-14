using DevExpress.XtraEditors;
using MySql.Data.MySqlClient;
using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.IO;
using System.Reflection;
using OHLD;

namespace LineDatabaseManagementTool
{
    public partial class TencentCloudDataEntryForm : DevExpress.XtraEditors.XtraForm
    {
        private MySqlDataAdapter adapt;
        private DataSet ds;
        private DataView dv; //用于datagridview中金具串型号筛选
        private int SelectedCol = 0;
        private bool IsFindit = true;
        public TencentCloudDataEntryForm()
        {
            InitializeComponent();
        }

        private void TencentCloudDataEntryForm_Load(object sender, EventArgs e)
        {
            
            EnableDoubleBuffering(this.dataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快的
            // 连接数据库
            MySqlConnection conn = new MySqlConnection();
            MySqlCommand comm = new MySqlCommand();
            MySqlDataReader dr0;
            DataTable dt;

            label5.Text = Global.Username; //显示管理员名字，以便上传的时候把名字放到数据库里，好知道到底是谁上传的

            label2.Text = "files_tu";
            conn.ConnectionString = Global.SQLConnectionString;
            conn.Open();

            comm = new MySqlCommand("SELECT 文件类别,文件名,文件格式,文件大小,创建人,创建时间 FROM " + label2.Text + " WHERE 文件类别='常用金具串图纸' OR 文件类别='常用防振设施施工图' OR 文件类别='常用接地装置施工图'", conn);
            dr0 = comm.ExecuteReader();
            dt = new DataTable();
            dt.Load(dr0);
            dataGridView1.DataSource = dt;
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; //设置行交替色
            dv = new DataView(dt); //记录表格
            dr0.Close();
            conn.Close();
            dataGridView1.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; //设置表头文字居中对齐
            int[] widthdata = { 300, 800, 200, 150, 150, 300 };
            for (int i = widthdata.Length - 1; i >= 0; i--)
            {
                dataGridView1.Columns[i].Width = widthdata[i];
            }
            dataGridView1.ClearSelection(); //清除蓝色选中行
            dataGridView1.DefaultCellStyle.Font = new Font("Microsoft Sans Serif", 11); // 设置字体大小为12
        }

        //private void dataGridView1_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        //{
        //    // 自动添加行号程序
        //    if (e.ColumnIndex < 0 && e.RowIndex >= 0)
        //    {
        //        e.Paint(e.ClipBounds, DataGridViewPaintParts.All);
        //        Rectangle indexrect = e.CellBounds;
        //        indexrect.Inflate(-2, -2);
        //        TextRenderer.DrawText(e.Graphics, (e.RowIndex + 1).ToString(), e.CellStyle.Font, indexrect, e.CellStyle.ForeColor, TextFormatFlags.Right);
        //        e.Handled = true;
        //    }
        //}

        private void 串图接地图成品文本ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            EnableDoubleBuffering(this.dataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快的
            // 连接数据库
            MySqlConnection conn = new MySqlConnection();
            MySqlCommand comm = new MySqlCommand();
            MySqlDataReader dr0;
            DataTable dt;

            label2.Text = "files_tu";
            conn.ConnectionString = Global.SQLConnectionString;
            conn.Open();

            comm = new MySqlCommand("SELECT 文件类别,文件名,文件格式,文件大小,创建人,创建时间 FROM " + label2.Text + " WHERE 文件类别='常用金具串图纸' OR 文件类别='常用防振设施施工图' OR 文件类别='常用接地装置施工图' OR 文件类别='其他标准图'", conn);
            dr0 = comm.ExecuteReader();
            dt = new DataTable();
            dt.Load(dr0);
            dataGridView1.DataSource = dt;
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; //设置行交替色
            dv = new DataView(dt); //记录表格
            dr0.Close();
            conn.Close();
            dataGridView1.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; //设置表头文字居中对齐
            int[] widthdata = { 300, 800, 200, 150, 150, 300 };
            for (int i = widthdata.Length - 1; i >= 0; i--)
            {
                dataGridView1.Columns[i].Width = widthdata[i];
            }
            dataGridView1.ClearSelection(); //清除蓝色选中行
        }

        private void 金具串三维模型ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            EnableDoubleBuffering(this.dataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快的
            // 连接数据库
            MySqlConnection conn = new MySqlConnection();
            MySqlCommand comm = new MySqlCommand();
            MySqlDataReader dr0;
            DataTable dt;

            label2.Text = "files_mx";
            conn.ConnectionString = Global.SQLConnectionString;
            conn.Open();

            comm = new MySqlCommand("SELECT 文件类别,文件名,文件格式,文件大小,创建人,创建时间 FROM " + label2.Text + " WHERE 文件类别='常用金具串三维模型'", conn);
            dr0 = comm.ExecuteReader();
            dt = new DataTable();
            dt.Load(dr0);
            dataGridView1.DataSource = dt;
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; //设置行交替色
            dv = new DataView(dt); //记录表格
            dr0.Close();
            conn.Close();
            dataGridView1.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; //设置表头文字居中对齐
            int[] widthdata = { 300, 800, 200, 150, 150, 300 };
            for (int i = widthdata.Length - 1; i >= 0; i--)
            {
                dataGridView1.Columns[i].Width = widthdata[i];
            }
            dataGridView1.ClearSelection(); //清除蓝色选中行
        }

        private void 模板等其他内容ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            EnableDoubleBuffering(this.dataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快的
            // 连接数据库
            MySqlConnection conn = new MySqlConnection();
            MySqlCommand comm = new MySqlCommand();
            MySqlDataReader dr0;
            DataTable dt;
            label2.Text = "files_mb";

            conn.ConnectionString = Global.SQLConnectionString;
            conn.Open();

            comm = new MySqlCommand("SELECT 文件类别,文件名,文件格式,文件大小,创建人,创建时间 FROM " + label2.Text + " WHERE 文件类别='模板'", conn);
            dr0 = comm.ExecuteReader();
            dt = new DataTable();
            dt.Load(dr0);
            dataGridView1.DataSource = dt;
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;  // 设置行交替色
            DataView dv = new DataView(dt);  // 记录表格
            dr0.Close();
            conn.Close();
            dataGridView1.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;  // 设置表头文字居中对齐
            int[] widthdata = new int[] { 300, 800, 200, 150, 150, 300 };
            for (int i = widthdata.Length - 1; i >= 0; i--)
            {
                dataGridView1.Columns[i].Width = widthdata[i];
            }
            dataGridView1.ClearSelection();  // 清除蓝色选中行
        }

        //private void 工程数据ToolStripMenuItem_Click(object sender, EventArgs e)
        //{
        //    EnableDoubleBuffering(this.dataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快的
        //    // 连接数据库
        //    MySqlConnection conn = new MySqlConnection();
        //    MySqlCommand comm = new MySqlCommand();
        //    MySqlDataReader dr0;
        //    DataTable dt;
        //    label2.Text = "XL_projects";

        //    conn.ConnectionString = Program.SQLConnectionString;
        //    conn.Open();

        //    comm = new MySqlCommand("SELECT 工程号,工程名称,建管单位,电压等级kV,主要回路数,架空线路径长度km, 电缆路径长度km, 设总,电气主设人,结构主设人,工程进度 FROM " + label2.Text, conn);
        //    dr0 = comm.ExecuteReader();
        //    dt = new DataTable();
        //    dt.Load(dr0);
        //    dataGridView1.DataSource = dt;
        //    dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;  // 设置行交替色
        //    DataView dv = new DataView(dt);  // 记录表格
        //    dr0.Close();
        //    conn.Close();
        //    dataGridView1.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;  // 设置表头文字居中对齐
        //    int[] widthdata = new int[] { 100, 450, 200, 150, 150, 150, 150, 120, 120, 120, 120 };
        //    for (int i = widthdata.Length - 1; i >= 0; i--)
        //    {
        //        dataGridView1.Columns[i].Width = widthdata[i];
        //    }
        //    dataGridView1.ClearSelection();  // 清除蓝色选中行
        //}

        private void 金具串图ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 点击上传金具串图
            // 批量上传“常用金具串图纸”文件至数据库中，允许上传的文件格式为“dwg、docx、doc、PDF”格式。
            OpenFileDialog openFileDialog = new OpenFileDialog();
            string strSql;
            //string s;//********************************************//
            string id = Guid.NewGuid().ToString(); // 给ID号搞一个唯一的数值
            string fformat; // 用来盛放文件格式，及其后面的内容
            string fname; // 用来盛放文件名，这个文件名不包含路径名
            int filesize; // 用来盛放文件大小
            int fcount = 0;
            int i = 1;
            string DataBaseName = "files_tu"; // 想要存放数据的数据库名称
            string fstyle = "常用金具串图纸"; // 存放文件类别名称

            openFileDialog.Filter = "All files(*.*)|*.*|文本(*.doc)|*.doc|文本(*.docx)|*.docx|pdf格式图(*.PDF)|*.PDF|cad格式图(*.dwg)|*.dwg";

            openFileDialog.Title = "请选择文件";
            openFileDialog.Filter = "All files(*.*)|*.*|文本(*.doc)|*.doc|文本(*.docx)|*.docx|pdf格式图(*.PDF)|*.PDF|cad格式图(*.dwg)|*.dwg";
            openFileDialog.Multiselect = true; // 选择TRUE的时候，是允许同时选择多个文件
            openFileDialog.FilterIndex = 1; // 选几，就代表打开对话框，默认第几个文件形式。例如1，代表*.docx，3，代表*.PDF

            MessageBox.Show("请注意，数据库中旧的同文件名文件会被删除！");
            label1.ForeColor = Color.Black; // 只要上传，就重新让Label1的字体变为黑色，防止之前上传之后字体变成红色，后一次上传字体不变化。

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                fcount = openFileDialog.FileNames.Length; // 被选中文件夹的数量

                foreach (string s in openFileDialog.FileNames)
                {
                    fformat = Path.GetExtension(s); // 得到文件类型
                    fname = Path.GetFileName(s); // 得到文件名称
                    using (FileStream fs = new FileStream(s, FileMode.Open))
                    {
                        filesize = Convert.ToInt32(fs.Length); // 得到文件大小
                        byte[] data = new byte[filesize];
                        fs.Read(data, 0, filesize); // 得到文件的二进制数据

                        // 连接数据库
                        using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                        {
                            conn.Open(); // 打开Mysql数据库
                            MySqlCommand comm = new MySqlCommand();
                            comm.Connection = conn;
                            comm.CommandText = $"delete from {DataBaseName} where 文件名 = '{fname}' limit 1"; // 删除重复的文件，新的加入必须替掉旧的
                            comm.CommandTimeout = 90; // 指示执行命令期间在终止尝试和产生错误之前需等待的时间,默认值为30s
                            comm.ExecuteNonQuery();

                            strSql = $"insert into {DataBaseName} (ID,文件类别,文件名,文件格式,文件大小,二进制数据,创建人,创建时间) values (@id, @fstyle, @fname, @fformat, @filesize, @二进制数据, @Username, @创建时间)";
                            comm.CommandText = strSql;
                            comm.Parameters.AddWithValue("@id", id);
                            comm.Parameters.AddWithValue("@fstyle", fstyle);
                            comm.Parameters.AddWithValue("@fname", fname);
                            comm.Parameters.AddWithValue("@fformat", fformat);
                            comm.Parameters.AddWithValue("@filesize", filesize);
                            comm.Parameters.Add("@二进制数据", MySqlDbType.VarBinary, filesize).Value = data; // 保存二进制数的数据流
                            comm.Parameters.AddWithValue("@Username", Global.Username);
                            comm.Parameters.AddWithValue("@创建时间", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                            comm.ExecuteNonQuery();

                            label1.Text = $"{i}/{fcount}  {fname}上传成功！";
                            i++;
                        }
                    }
                }
            }

            label1.Text = "全部上传成功！";
            label1.ForeColor = Color.DarkRed;
            MessageBox.Show(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "全部上传成功!");
        }

        private void 接地装置图或相关文本ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 批量上传“常用接地装置施工图”文件至数据库中，允许上传的文件格式为“dwg、docx、doc、PDF”格式。
            OpenFileDialog openFileDialog = new OpenFileDialog();
            string strSql;
            string id = System.Guid.NewGuid().ToString(); // 给ID号搞一个唯一的数值
            string fformat; // 用来盛放文件格式，·及其后面的内容
            string fname; // 用来盛放文件名，这个文件名不包含路径名
            int filesize; // 用来盛放文件大小
            int fcount = 0; // 用来盛放被选中文件数量
            int i = 1;
            string DataBaseName = "files_tu"; // 想要存放数据的数据库名称
            string fstyle = "常用接地装置施工图"; // 存放文件类别名称

            openFileDialog.Filter = "文本(*.doc)|*.doc|文本(*.docx)|*.docx|pdf格式图(*.PDF)|*.PDF|cad格式图(*.dwg)|*.dwg|All files(*.*)|*.*";

            openFileDialog.Title = "请选择文件";
            openFileDialog.Multiselect = true; // 选择TRUE的时候，是允许同时选择多个文件
            openFileDialog.FilterIndex = 1; // 选几，就代表打开对话框，默认第几个文件形式。例如1，代表*.docx，3，代表*.PDF
            MessageBox.Show("请注意，数据库中旧的同文件名文件会被删除！");
            label1.ForeColor = Color.Black; // 只要上传，就重新让Label1的字体变为黑色，防止之前上传之后字体变成红色，后一次上传字体不变化。

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                fcount = openFileDialog.FileNames.Length; // 被选中文件夹的数量
                foreach (string s in openFileDialog.FileNames)
                {
                    fformat = Path.GetExtension(s); // 得到文件类型
                    fname = Path.GetFileName(s); // 得到文件名称
                    FileStream fs = new FileStream(s, FileMode.Open);
                    filesize = Convert.ToInt32(fs.Length); // 得到文件大小
                    byte[] data = new byte[filesize];
                    fs.Read(data, 0, filesize); // 得到文件的二进制数据
                    fs.Close();

                    // 连接数据库
                    using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                    {
                        conn.Open(); // 打开Mysql数据库
                        MySqlCommand comm;
                        comm = new MySqlCommand("delete from " + DataBaseName + " where 文件名 = '" + fname + "' limit 1", conn); // 删除重复的文件，新的加入必须替掉旧的
                        comm.CommandTimeout = 90; // 指示执行命令期间在终止尝试和产生错误之前需等待的时间,默认值为30s
                        comm.ExecuteNonQuery();
                        strSql = "insert into " + DataBaseName + " (ID,文件类别,文件名,文件格式,文件大小,二进制数据,创建人,创建时间) values " +
                                 "(@id,@fstyle,@fname,@fformat,@filesize,@data,@username,@now)";
                        comm = new MySqlCommand(strSql, conn);
                        comm.Parameters.AddWithValue("@id", id);
                        comm.Parameters.AddWithValue("@fstyle", fstyle);
                        comm.Parameters.AddWithValue("@fname", fname);
                        comm.Parameters.AddWithValue("@fformat", fformat);
                        comm.Parameters.AddWithValue("@filesize", filesize);
                        comm.Parameters.AddWithValue("@data", data); // 保存二进制数的数据流
                        comm.Parameters.AddWithValue("@username", Global.Username);
                        comm.Parameters.AddWithValue("@now", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                        comm.ExecuteNonQuery();
                        label1.Text = i + "/" + fcount + "  " + fname + "上传成功！";
                        i++;
                        comm.Cancel(); // 在close前调用cancel,防止数据库连接超时报错！！！
                        conn.Close();
                    }
                }
                // System.Windows.Forms.Application.DoEvents(); // 这句是啥意思？ 
            }
            label1.Text = "全部上传成功！";
            label1.ForeColor = Color.DarkRed;
            MessageBox.Show(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "全部上传成功!");
        }

        private void 防振设施图或相关文本ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 批量上传“常用防振设施施工图”文件至数据库中
            // 允许上传的文件格式为“dwg、docx、doc、PDF”格式。
            OpenFileDialog openFileDialog = new OpenFileDialog();
            string strSql;
            string s;
            string id = Guid.NewGuid().ToString(); // 生成唯一的ID
            string fformat; // 文件格式及其后面的内容
            string fname; // 文件名，不包含路径名
            int filesize; // 文件大小
            int fcount = 0; // 被选中文件数量
            int i = 1;
            string dataBaseName = "files_tu"; // 存放数据的数据库名称
            string fstyle = "常用防振设施施工图"; // 存放文件类别名称

            openFileDialog.Filter = "文本(*.doc)|*.doc|文本(*.docx)|*.docx|CAD格式图(*.PDF)|*.PDF|PDF格式图(*.dwg)|*.dwg|所有文件(*.*)|*.*";

            openFileDialog.Title = "请选择文件";
            openFileDialog.Multiselect = true; // 允许选择多个文件
            openFileDialog.FilterIndex = 3; // 默认选择的文件格式
            MessageBox.Show("请注意，数据库中旧的同文件名文件会被删除！");

            label1.ForeColor = Color.Black; // 上传时重置Label1字体颜色

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                fcount = openFileDialog.FileNames.Length; // 被选中文件数量
                foreach (var file in openFileDialog.FileNames)
                {
                    fformat = Path.GetExtension(file); // 得到文件类型
                    fname = Path.GetFileName(file); // 得到文件名称
                    byte[] data; // 声明data变量
                    using (FileStream fs = new FileStream(file, FileMode.Open))
                    {
                        filesize = Convert.ToInt32(fs.Length); // 得到文件大小
                        data = new byte[filesize];
                        fs.Read(data, 0, filesize); // 得到文件的二进制数据
                    }

                        // 连接数据库
                    using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                    {
                        conn.Open(); // 打开MySQL数据库

                        using (MySqlCommand comm = new MySqlCommand($"DELETE FROM {dataBaseName} WHERE 文件名 = @FileName LIMIT 1", conn))
                        {
                            comm.Parameters.AddWithValue("@FileName", fname); // 参数化查询以防止SQL注入
                            comm.CommandTimeout = 90; // 执行命令的超时时间
                            comm.ExecuteNonQuery(); // 删除重复文件
                        }

                        strSql = $"INSERT INTO {dataBaseName} (ID, 文件类别, 文件名, 文件格式, 文件大小, 二进制数据, 创建人, 创建时间) VALUES " +
                                 $"(@ID, @FileType, @FileName, @FileFormat, @FileSize, @BinaryData, @Creator, @CreationTime)";

                        using (MySqlCommand comm = new MySqlCommand(strSql, conn))
                        {
                            comm.Parameters.AddWithValue("@ID", id);
                            comm.Parameters.AddWithValue("@FileType", fstyle);
                            comm.Parameters.AddWithValue("@FileName", fname);
                            comm.Parameters.AddWithValue("@FileFormat", fformat);
                            comm.Parameters.AddWithValue("@FileSize", filesize);
                            comm.Parameters.AddWithValue("@BinaryData", data);
                            comm.Parameters.AddWithValue("@Creator", Global.Username);
                            comm.Parameters.AddWithValue("@CreationTime", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

                            comm.ExecuteNonQuery(); // 执行插入命令
                            label1.Text = $"{i}/{fcount}  {fname} 上传成功！";
                            i++;
                        }

                        conn.Close();
                    }
                }

                label1.Text = "全部上传成功！";
                label1.ForeColor = Color.DarkRed;
                MessageBox.Show($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} 全部上传成功!");
            }
        }

        private void 其他标准图ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 批量上传“其他标准图”文件至数据库中，允许上传的文件格式为“dwg、docx、doc、PDF”格式。
            OpenFileDialog openFileDialog = new OpenFileDialog();
            string strSql;
            string s;
            string id = Guid.NewGuid().ToString(); // 给ID号搞一个唯一的数值
            string fformat; // 用来盛放文件格式
            string fname; // 用来盛放文件名，这个文件名不包含路径名
            int filesize; // 用来盛放文件大小
            int fcount = 0; // 用来盛放被选中文件数量
            int i = 1;
            string dataBaseName = "files_tu"; // 想要存放数据的数据库名称
            string fstyle = "其他标准图"; // 存放文件类别名称
            openFileDialog.Filter = "文本(*.doc)|*.doc|文本(*.docx)|*.docx|CAD格式图(*.PDF)|*.PDF|PDF格式图(*.dwg)|*.dwg|All files(*.*)|*.*";

            openFileDialog.Title = "请选择文件";
            openFileDialog.Multiselect = true; // 选择TRUE的时候，是允许同时选择多个文件
            openFileDialog.FilterIndex = 1; // 选几，就代表打开对话框，默认第几个文件形式。例如1，代表*.docx，3，代表*.PDF
            MessageBox.Show("请注意，数据库中旧的同文件名文件会被删除！");
            label1.ForeColor = Color.Black; // 只要上传，就重新让Label1的字体变为黑色，防止之前上传之后字体变成红色，后一次上传字体不变化。

            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                fcount = openFileDialog.FileNames.Length; // 被选中文件夹的数量
                foreach (string fileName in openFileDialog.FileNames)
                {
                    fformat = Path.GetExtension(fileName); // 得到文件类型
                    fname = Path.GetFileName(fileName); // 得到文件名称
                    byte[] data; // 声明data变量
                    using (FileStream fs = new FileStream(fileName, FileMode.Open))
                    {
                        filesize = Convert.ToInt32(fs.Length); // 得到文件大小
                        data = new byte[filesize];
                        fs.Read(data, 0, filesize); // 得到文件的二进制数据
                    }

                    // 连接数据库
                    using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                    {
                        conn.Open(); // 打开Mysql数据库
                        MySqlCommand comm;

                        // 删除重复的文件
                        comm = new MySqlCommand("DELETE FROM " + dataBaseName + " WHERE 文件名 = @文件名 LIMIT 1", conn);
                        comm.Parameters.AddWithValue("@文件名", fname);
                        comm.CommandTimeout = 90; // 指示执行命令期间在终止尝试和产生错误之前需等待的时间, 默认值为30s
                        comm.ExecuteNonQuery();

                        strSql = "INSERT INTO " + dataBaseName + " (ID, 文件类别, 文件名, 文件格式, 文件大小, 二进制数据, 创建人, 创建时间) VALUES " +
                                 "(@ID, @文件类别, @文件名, @文件格式, @文件大小, @二进制数据, @创建人, @创建时间)";

                        comm = new MySqlCommand(strSql, conn);
                        comm.Parameters.AddWithValue("@ID", id);
                        comm.Parameters.AddWithValue("@文件类别", fstyle);
                        comm.Parameters.AddWithValue("@文件名", fname);
                        comm.Parameters.AddWithValue("@文件格式", fformat);
                        comm.Parameters.AddWithValue("@文件大小", filesize);
                        comm.Parameters.Add("@二进制数据", MySqlDbType.Binary, filesize).Value = data; // 保存二进制数的数据流
                        comm.Parameters.AddWithValue("@创建人", Global.Username);
                        comm.Parameters.AddWithValue("@创建时间", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

                        comm.ExecuteNonQuery();
                        label1.Text = i + "/" + fcount + "  " + fname + " 上传成功！";
                        i++;
                        comm.Cancel(); // 在close前调用cancel, 防止数据库连接超时报错！！！
                    }
                }
            }

            label1.Text = "全部上传成功！";
            label1.ForeColor = Color.DarkRed;
            MessageBox.Show(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " 全部上传成功!");
        }

        private void 金具串三维模型ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            // 批量上传“常用金具串三维模型”文件至数据库中，允许上传的文件格式为“.j3d”格式。
            OpenFileDialog openFileDialog = new OpenFileDialog();
            string strSql;
            string id = Guid.NewGuid().ToString(); // 给ID号搞一个唯一的数值
            string fformat; // 用来盛放文件格式，·及其后面的内容
            string fname; // 用来盛放文件名，这个文件名不包含路径名
            int filesize; // 用来盛放文件大小
            int fcount = 0; // 用来盛放被选中文件数量
            int i = 1;
            string databaseName = "files_mx"; // 想要存放数据的数据库名称
            string fstyle = "常用金具串三维模型"; // 存放文件类别名称
            openFileDialog.Filter = "模型文件(*.j3d)|*.j3d|所有文件(*.*)|*.*";

            openFileDialog.Title = "请选择文件";
            openFileDialog.Multiselect = true; // 选择True的时候，是允许同时选择多个文件
            openFileDialog.FilterIndex = 1; // 选几，就代表打开对话框，默认第几个文件形式。例如1，代表*.docx，3，代表*.PDF
            MessageBox.Show("请注意，数据库中旧的同文件名文件会被删除！");
            label1.ForeColor = Color.Black; // 只要上传，就重新让Label1的字体变为黑色，防止之前上传之后字体变成红色，后一次上传字体不变化。
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                fcount = openFileDialog.FileNames.Length; // 被选中文件夹的数量
                foreach ( string s in openFileDialog.FileNames)
                {
                    fformat = Path.GetExtension(s); // 得到文件类型
                    fname = Path.GetFileName(s); // 得到文件名称
                    using (FileStream fs = new FileStream(s, FileMode.Open))
                    {
                        filesize = Convert.ToInt32(fs.Length); // 得到文件大小
                        byte[] data = new byte[filesize];
                        fs.Read(data, 0, filesize); // 得到文件的二进制数据

                        // 连接数据库
                        using (MySqlConnection conn = new MySqlConnection())
                        {
                            conn.ConnectionString = Global.SQLConnectionString;
                            conn.Open(); // 打开MySQL数据库
                            MySqlCommand comm;

                            comm = new MySqlCommand($"DELETE FROM {databaseName} WHERE 文件名 = '{fname}' LIMIT 1", conn); // 删除重复的文件，新的加入必须替掉旧的
                            comm.CommandTimeout = 180; // 指示执行命令期间在终止尝试和产生错误之前需等待的时间,默认值为30s
                            comm.ExecuteNonQuery();
                            strSql = $"INSERT INTO {databaseName} (ID, 文件类别, 文件名, 文件格式, 文件大小, 二进制数据, 创建人, 创建时间) VALUES ('{id}', '{fstyle}', '{fname}', '{fformat}', '{filesize}', @二进制数据, '{Global.Username}', '{DateTime.Now:yyyy-MM-dd HH:mm:ss}')";
                            comm = new MySqlCommand(strSql, conn);
                            comm.Parameters.Add("@二进制数据", MySqlDbType.Binary, filesize).Value = data; // 保存二进制数的数据流
                            comm.ExecuteNonQuery();
                            label1.Text = $"{i}/{fcount} {fname}上传成功！";
                            i++;
                            comm.Cancel(); // 在close前调用cancel,防止数据库连接超时报错！！！
                        }
                    }
                }
            }
            label1.Text = "全部上传成功！";
            label1.ForeColor = Color.DarkRed;
            MessageBox.Show($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} 全部上传成功!");
        }

        private void 模板等其他内容ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            // 批量上传“模板”文件至数据库中，允许上传的文件格式为“dwg、docx、doc、PDF”格式。
            OpenFileDialog openFileDialog = new OpenFileDialog();
            string strSql;
            string id = Guid.NewGuid().ToString(); // 给ID号搞一个唯一的数值
            string fformat; // 用来盛放文件格式，及其后面的内容
            string fname; // 用来盛放文件名，这个文件名不包含路径名
            int filesize; // 用来盛放文件大小
            int fcount = 0; // 用来盛放被选中文件数量
            int i = 1;
            string dataBaseName = "files_mb"; // 想要存放数据的数据库名称
            string fstyle = "模板"; // 存放文件类别名称
            openFileDialog.Filter = "All files(*.*)|*.*";

            openFileDialog.Title = "请选择文件";
            openFileDialog.Multiselect = true; // 选择TRUE的时候，是允许同时选择多个文件
            openFileDialog.FilterIndex = 1; // 选几，就代表打开对话框，默认第几个文件形式。例如1，代表*.docx，3，代表*.PDF
            MessageBox.Show("请注意，数据库中旧的同文件名文件会被删除！");

            label1.ForeColor = Color.Black; // 只要上传，就重新让Label1的字体变为黑色
            if (openFileDialog.ShowDialog() == DialogResult.OK)
            {
                fcount = openFileDialog.FileNames.Length; // 被选中文件夹的数量
                foreach (string s in openFileDialog.FileNames)
                {
                    fformat = Path.GetExtension(s); // 得到文件类型
                    fname = Path.GetFileName(s); // 得到文件名称
                    using (FileStream fs = new FileStream(s, FileMode.Open))
                    {
                        filesize = Convert.ToInt32(fs.Length); // 得到文件大小
                        byte[] data = new byte[filesize]; // 创建字节数组来保存文件二进制数据
                        fs.Read(data, 0, filesize); // 得到文件的二进制数据

                        // 连接数据库
                        using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                        {
                            conn.Open(); // 打开Mysql数据库
                            using (MySqlCommand comm = new MySqlCommand())
                            {
                                comm.Connection = conn;
                                comm.CommandTimeout = 90; // 指示执行命令期间在终止尝试和产生错误之前需等待的时间

                                // 删除重复的文件，新的加入必须替掉旧的
                                comm.CommandText = "DELETE FROM " + dataBaseName + " WHERE 文件名 = @文件名 LIMIT 1";
                                comm.Parameters.AddWithValue("@文件名", fname);
                                comm.ExecuteNonQuery();

                                // 插入新文件
                                strSql = "INSERT INTO " + dataBaseName + " (ID, 文件类别, 文件名, 文件格式, 文件大小, 二进制数据, 创建人, 创建时间) VALUES " +
                                         "(@ID, @文件类别, @文件名, @文件格式, @文件大小, @二进制数据, @创建人, @创建时间)";

                                comm.CommandText = strSql;
                                comm.Parameters.Clear(); // 清除之前的参数
                                comm.Parameters.AddWithValue("@ID", id);
                                comm.Parameters.AddWithValue("@文件类别", fstyle);
                                comm.Parameters.AddWithValue("@文件名", fname);
                                comm.Parameters.AddWithValue("@文件格式", fformat);
                                comm.Parameters.AddWithValue("@文件大小", filesize);
                                comm.Parameters.Add("@二进制数据", MySqlDbType.Binary).Value = data; // 保存二进制数的数据流
                                comm.Parameters.AddWithValue("@创建人", Global.Username);
                                comm.Parameters.AddWithValue("@创建时间", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                                comm.ExecuteNonQuery();

                                label1.Text = $"{i}/{fcount}  {fname} 上传成功！";
                                i++;
                            }
                        }
                    }
                }
               label1.Text = "全部上传成功！";
               label1.ForeColor = Color.DarkRed;
                MessageBox.Show($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} 全部上传成功!");
            }
        }

        private void 删除ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 如果需要删除某个文件，则需要弹出是否删除对话框MsgBox

            if (dataGridView1.SelectedRows.Count > 0)
            {
                if (MessageBox.Show("是否删除您选中的文件?", "提示", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    // 如果在弹出对话框上点击是，则要删除对应在DataGridView1中被选中的内容，点“否”，则关闭对话框

                    foreach (DataGridViewRow r in dataGridView1.SelectedRows)
                    {
                        // 获取选择的每一行
                        // 连接数据库,删除选中行的内容
                        using (MySqlConnection Conn = new MySqlConnection())
                        {
                            Conn.ConnectionString = Global.SQLConnectionString;
                            Conn.Open();
                            MySqlCommand Comm = new MySqlCommand();

                            Comm = new MySqlCommand("delete from " + label2.Text + " where 文件名 = '" + r.Cells[1].Value.ToString() + "' ", Conn); // 如果已经存在，删除掉
                            Comm.ExecuteNonQuery();
                            Conn.Close();
                        }
                        dataGridView1.Rows.Remove(r); // 从数据库删除数据
                    }
                }
            }
        }

        private void 刷新ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            MySqlConnection Conn = new MySqlConnection();
            MySqlCommand Comm = new MySqlCommand();
            MySqlDataReader dr0;
            DataTable dt = new DataTable();
            Conn.ConnectionString = Global.SQLConnectionString;
            Conn.Open();

            Comm = new MySqlCommand("select 文件类别,文件名,文件格式,文件大小,创建人,创建时间 from " + label2.Text + "", Conn);
            dr0 = Comm.ExecuteReader();
            dt.Load(dr0);
            dataGridView1.DataSource = dt;
            dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; // 设置行交替色
            DataView dv = new DataView(dt); // 记录表格
            dr0.Close();
            Conn.Close();
            dataGridView1.ClearSelection(); // 清除蓝色选中行
        }

        private void 下载ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (dataGridView1.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先选择要下载的行", "提示");
                return;
            }

            FolderBrowserDialog folderBrowserDialog = new FolderBrowserDialog();
            folderBrowserDialog.SelectedPath = @"D:\";
            folderBrowserDialog.Description = "请选择保存文件的文件夹";

            if (folderBrowserDialog.ShowDialog() == DialogResult.OK)
            {
                string savePath = folderBrowserDialog.SelectedPath;
                int successCount = 0;

                foreach (DataGridViewRow r in dataGridView1.SelectedRows)
                {
                    // 检查行是否有效且单元格值不为空
                    if (r.IsNewRow || r.Cells[1].Value == null || string.IsNullOrEmpty(r.Cells[1].Value.ToString()))
                    {
                        continue; // 跳过无效行
                    }

                    string fileName = r.Cells[1].Value.ToString();
                    byte[] fileData = null;
                    string fullSavePath = Path.Combine(savePath, fileName);

                    try
                    {
                        // 使用using确保连接正确释放
                        using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                        {
                            conn.Open();

                            // 使用参数化查询防止SQL注入
                            string strSql = $"SELECT 文件名, 二进制数据 FROM {label2.Text} WHERE 文件名 = @FileName";
                            MySqlCommand comm = new MySqlCommand(strSql, conn);
                            comm.Parameters.AddWithValue("@FileName", fileName);

                            using (MySqlDataReader dr0 = comm.ExecuteReader())
                            {
                                if (dr0.Read())
                                {
                                    // 检查二进制数据是否存在
                                    if (dr0["二进制数据"] != DBNull.Value)
                                    {
                                        fileData = (byte[])dr0["二进制数据"];
                                    }
                                    else
                                    {
                                        MessageBox.Show($"文件'{fileName}'的二进制数据为空", "警告");
                                        continue;
                                    }
                                }
                                else
                                {
                                    MessageBox.Show($"数据库中找不到文件'{fileName}'", "警告");
                                    continue;
                                }
                            }
                        }

                        // 确保文件数据有效
                        if (fileData != null && fileData.Length > 0)
                        {
                            // 写入文件
                            using (FileStream fs = new FileStream(fullSavePath, FileMode.Create))
                            {
                                fs.Write(fileData, 0, fileData.Length);
                            }
                            successCount++;
                        }
                        else
                        {
                            MessageBox.Show($"文件'{fileName}'的数据无效", "警告");
                        }
                    }
                    catch (MySqlException ex)
                    {
                        MessageBox.Show($"数据库错误：{ex.Message}", "错误");
                        continue; // 继续处理下一个文件
                    }
                    catch (IOException ex)
                    {
                        MessageBox.Show($"文件写入错误：{ex.Message}\r\n路径：{fullSavePath}", "错误");
                        continue;
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"发生错误：{ex.Message}", "错误");
                        continue;
                    }
                }

                // 显示总体结果
                if (successCount > 0)
                {
                    MessageBox.Show($"成功下载 {successCount} 个文件到\r\n{savePath}", "完成");
                }
                else
                {
                    MessageBox.Show("没有成功下载任何文件", "提示");
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            EnableDoubleBuffering(this.dataGridView1);// 打开双缓冲区，使得datagridview刷新速度更快的
            // 连接数据库
            MySqlConnection Conn = new MySqlConnection();
            MySqlCommand Comm = new MySqlCommand();
            MySqlDataReader dr0;
            DataTable dt = new DataTable();
            string StrSql;

            Conn.ConnectionString = Global.SQLConnectionString;
            Conn.Open();
            StrSql = "select 文件类别,文件名,文件格式,文件大小,创建人,创建时间 from " + label2.Text + " where 文件名 Like '%" + textBox1.Text + "%'"; // 必须加两个%，才能出现like模糊查询的效果
            Comm = new MySqlCommand(StrSql, Conn);
            dr0 = Comm.ExecuteReader();
            dt.Load(dr0);
           dataGridView1.DataSource = dt;
           dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; // 设置行交替色
            DataView dv = new DataView(dt); // 记录表格
            dr0.Close();
            Conn.Close();
            dataGridView1.ClearSelection(); // 清除蓝色选中行
        }
        
        /// <summary>
        /// 打开双缓冲区
        /// </summary>
        /// <param name="dataGridView"></param>
        public static void EnableDoubleBuffering(DataGridView dataGridView)
        {
            // 获取 DataGridView 类型
            Type type = typeof(DataGridView);

            // 获取 DoubleBuffered 属性
            PropertyInfo pi = type.GetProperty("DoubleBuffered", BindingFlags.Instance | BindingFlags.NonPublic);

            // 设置 DoubleBuffered 属性为 true
            pi.SetValue(dataGridView, true, null);
        }

        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }




    }
}
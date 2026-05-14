using System;
using System.Collections;
using System.Data;
using MySql.Data;
using MySql.Data.MySqlClient;
using System.Windows.Forms;
using System.Collections.Generic;
using System.IO;

namespace OHLD.Common      //项目之间net版本不一致时，可能导致不明原因的引用错误
{
    public class MySqlHelper
    {
        /// <summary>
        /// 获取或设置数据库连接字符串
        /// </summary>
        public string ConnStr { get; set; }
        public MySqlHelper(string connStr)
        {
            this.ConnStr = connStr;
        }




        public static void DownLoad(string pictureName, string extension, string MySqlConnectionString)
        {
            string fileName = $"{pictureName}.{extension}";

            byte[] cadBinaryData = null;

            try
            {
                // 3. 数据库查询二进制数据（适配MySql.Data）
                using (MySqlConnection connection = new MySqlConnection(MySqlConnectionString))
                {
                    connection.Open();
                    string query = "SELECT binary_data FROM files_tu WHERE file_name = @PictureName LIMIT 1";

                    using (MySqlCommand cmd = new MySqlCommand(query, connection))
                    {
                        // ***** 修正：兼容MySql.Data的参数写法，避免AddWithValue的隐式转换问题 *****
                        cmd.Parameters.Add("@PictureName", MySqlDbType.VarChar, 255).Value = fileName;

                        using (MySqlDataReader reader = cmd.ExecuteReader())
                        {
                            if (reader.Read())
                            {
                                // ***** 修正：MySql.Data的IsDBNull仅支持int索引，先获取列索引 *****
                                int binaryDataOrdinal = reader.GetOrdinal("binary_data");
                                if (!reader.IsDBNull(binaryDataOrdinal))
                                {
                                    cadBinaryData = (byte[])reader[binaryDataOrdinal];
                                }
                            }
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"数据库读取失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            // 4. 未查询到文件数据
            if (cadBinaryData == null || cadBinaryData.Length == 0)
            {
                MessageBox.Show($"未找到对应的{extension}扩展名的文件", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // 5. 保存文件对话框
            using (SaveFileDialog saveFileDialog = new SaveFileDialog())
            {
                saveFileDialog.Filter = $"图纸文件(*.{extension})|*.{extension}";
                saveFileDialog.FileName = fileName;
                saveFileDialog.Title = "保存文件";

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        // 写入文件
                        File.WriteAllBytes(saveFileDialog.FileName, cadBinaryData);
                        MessageBox.Show("文件下载保存成功！", "成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (IOException ioEx)
                    {
                        MessageBox.Show($"文件保存失败：{ioEx.Message}\n可能是文件被占用或权限不足", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"保存失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        /// <summary>
        /// 测试网络连接
        /// </summary>
        /// <returns></returns>
        public bool CheckConnectionStatus()
        {
            bool ok = false;
            using (MySqlConnection dbConn = new MySqlConnection(this.ConnStr))
            {
                try
                {
                    dbConn.Open();
                    if (dbConn.State == ConnectionState.Open) ok = true;
                }
                catch 
                {
                    MessageBox.Show("网络连接失败，请检查网络连接！");
                }
            }
            return ok;
        }

        /// <summary>
        /// 执行脚本创建数据库
        /// </summary>
        /// <param name="script">建库脚本</param>
        /// <returns>返回成功或失败</returns>
        public bool CreatDB(string script)
        {
            bool ok = false;
            using (MySqlConnection dbConn = new MySqlConnection(this.ConnStr))
            {
                try
                {
                    dbConn.Open();
                    MySqlCommand sqlCmd = new MySqlCommand(script, dbConn);
                    sqlCmd.ExecuteNonQuery();
                    ok = true;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(ex.ToString() + "\r\n" + script);
                }
            }
            return ok;
        }

        /// <summary>
        /// 查询
        /// </summary>
        /// <param name="sqlStr">SQL语句</param>
        /// <param name="sqlParas">参数</param>
        /// <returns>数据表</returns>
        public DataTable GetDataTable(string sqlStr, MySqlParameter[] sqlParas)
        {
            DataTable dt = new DataTable();
            using (MySqlConnection dbConn = new MySqlConnection(this.ConnStr))
            {
                try
                {
                    dbConn.Open();
                    MySqlDataAdapter sqlDa = new MySqlDataAdapter(sqlStr, dbConn);
                    sqlDa.SelectCommand.CommandTimeout = 600;
                    if (sqlParas != null)
                    {
                        sqlDa.SelectCommand.Parameters.AddRange(sqlParas);
                    }
                    sqlDa.Fill(dt);
                }
                catch (Exception ex)
                {
                    dbConn.Close();
                    MessageBox.Show(ex.ToString() + "\r\n" + sqlStr);
                }
            }
            return dt;
        }



        /// <summary>
        /// 多表语句查询
        /// </summary>
        /// <param name="sqlStr">多条SQL语句，分号分隔</param>
        /// <param name="sqlParas">参数</param>
        /// <returns>数据集</returns>
        public DataSet GetDataSet(string sqlStr, MySqlParameter[] sqlParas)
        {
            DataSet ds = new DataSet();
            using (MySqlConnection dbConn = new MySqlConnection(this.ConnStr))
            {
                try
                {
                    dbConn.Open();
                    MySqlDataAdapter sqlDa = new MySqlDataAdapter(sqlStr, dbConn);
                    sqlDa.SelectCommand.CommandTimeout = 600;
                    if (sqlParas != null)
                    {
                        sqlDa.SelectCommand.Parameters.AddRange(sqlParas);
                    }
                    sqlDa.Fill(ds);
                }
                catch (Exception ex)
                {
                    dbConn.Close();
                    MessageBox.Show(ex.ToString() + "\r\n" + sqlStr);
                }
            }
            return ds;
        }

        /// <summary>
        /// 插入
        /// </summary>
        /// <param name="sqlStr">SQL语句</param>
        /// <param name="sqlParas">参数</param>
        /// <returns>受影响的行数</returns>
        public int InsertCmd(string sqlStr, MySqlParameter[] sqlParas)
        {
            int resultNum = 0;
            using (MySqlConnection dbConn = new MySqlConnection(this.ConnStr))
            {
                using (MySqlCommand cmd = new MySqlCommand(sqlStr, dbConn))
                {
                    try
                    {
                        dbConn.Open();
                        MySqlDataAdapter sqlCmd = new MySqlDataAdapter(sqlStr, dbConn);
                        sqlCmd.InsertCommand = cmd;
                        if (sqlParas != null)
                        {
                            foreach (MySqlParameter parm in sqlParas)
                            {
                                // 如果传递的参数没有对应的值,则设为null值 （自己写的）
                                if (parm.Direction == ParameterDirection.InputOutput || parm.Direction == ParameterDirection.Input && parm.Value == null)
                                {
                                    parm.Value = DBNull.Value;
                                }
                                sqlCmd.InsertCommand.Parameters.Add(parm);
                            }
                        }
                        resultNum = sqlCmd.InsertCommand.ExecuteNonQuery();
                    }
                    catch (Exception ex)
                    {
                        dbConn.Close();
                        MessageBox.Show(ex.ToString() + "\r\n" + sqlStr);
                    }
                }
            }
            return resultNum;
        }

        /// <summary>
        /// 更新
        /// </summary>
        /// <param name="sqlStr">SQL语句</param>
        /// <param name="sqlParas">参数</param>
        /// <returns>受影响的行数</returns>
        public int UpdateCmd(string sqlStr, MySqlParameter[] sqlParas)
        {
            int resultNum = 0;
            using (MySqlConnection dbConn = new MySqlConnection(this.ConnStr))
            {
                using (MySqlCommand cmd = new MySqlCommand(sqlStr, dbConn))
                {
                    try
                    {
                        dbConn.Open();
                        MySqlDataAdapter sqlCmd = new MySqlDataAdapter(sqlStr, dbConn);
                        sqlCmd.UpdateCommand = cmd;
                        if (sqlParas != null)
                        {
                            foreach (MySqlParameter parm in sqlParas)
                            {
                                // 如果传递的参数没有对应的值,则设为null值 （自己写的）
                                if (parm.Direction == ParameterDirection.InputOutput || parm.Direction == ParameterDirection.Input && parm.Value == null)
                                {
                                    parm.Value = DBNull.Value;
                                }
                                sqlCmd.UpdateCommand.Parameters.Add(parm);
                            }
                        }
                        resultNum = sqlCmd.UpdateCommand.ExecuteNonQuery();
                    }
                    catch (Exception ex)
                    {
                        dbConn.Close();
                        MessageBox.Show(ex.ToString() + "\r\n" + sqlStr);
                    }
                }
            }
            return resultNum;
        }


        /// <summary>
        /// 删除
        /// </summary>
        /// <param name="sqlStr">SQL语句</param>
        /// <param name="sqlParas">参数</param>
        /// <returns>受影响的行数</returns>
        public int DeleteCmd(string sqlStr, MySqlParameter[] sqlParas)
        {
            int resultNum = 0;
            using (MySqlConnection dbConn = new MySqlConnection(this.ConnStr))
            {
                using (MySqlCommand cmd = new MySqlCommand(sqlStr, dbConn))
                {
                    try
                    {
                        dbConn.Open();
                        MySqlDataAdapter sqlCmd = new MySqlDataAdapter(sqlStr, dbConn);
                        sqlCmd.DeleteCommand = cmd;
                        if (sqlParas != null)
                        {
                            sqlCmd.DeleteCommand.Parameters.AddRange(sqlParas);
                        }
                        resultNum = sqlCmd.DeleteCommand.ExecuteNonQuery();
                    }
                    catch (Exception ex)
                    {
                        dbConn.Close();
                        MessageBox.Show(ex.ToString() + "\r\n" + sqlStr);
                    }
                }
            }
            return resultNum;
        }


        /// <summary>
        /// 事务，一次执行最好不超过1000条，过多会超过内存分配限制，速度也会变得很慢
        /// </summary>
        /// <param name="sqlArr">要批量执行的语句</param>
        /// <param name="sqlParas">参数</param>
        /// <returns></returns>
        public bool Transaction(ArrayList sqlArr, MySqlParameter[] sqlParas)
        {
            using (MySqlConnection dbConn = new MySqlConnection(this.ConnStr))
            {
                dbConn.Open();
                using (MySqlTransaction transaction = dbConn.BeginTransaction())
                {
                    try
                    {
                        foreach(string sql in sqlArr)
                        {
                            using (MySqlCommand cmd = new MySqlCommand(sql, dbConn))
                            {
                                cmd.Transaction = transaction;
                                if (sqlParas != null)
                                {
                                    cmd.Parameters.AddRange(sqlParas);
                                }
                                cmd.ExecuteNonQuery();
                            }
                        }
                        transaction.Commit();
                        return true;
                    }
                    catch (Exception ex)
                    {
                        transaction.Rollback();
                        MessageBox.Show(ex.ToString() + "\r\n");
                        return false;
                    }
                    finally
                    {
                        dbConn.Close();
                    }
                }
               
            }
        }

        /// <summary>
        /// 从MySQL数据库中填充ComboBox下拉选项（支持参数化查询，防SQL注入）
        /// </summary>
        /// <param name="query">参数化访问数据库语句</param>
        /// <param name="comboBox">下拉菜单控件</param>
        /// <param name="displayField">需要在下拉菜单控件中显示的字段</param>
        /// <param name="MySqlConnectionString">MySQL数据库连接字符串</param>
        /// <param name="parameters">SQL参数集合（键为参数名，值为参数值）</param>
        public static void FillComboBoxFromMySql(string query, ComboBox comboBox, string displayField, string MySqlConnectionString, MySqlParameter[] parameters = null)
        {
            try
            {
                using (var connection = new MySqlConnection(MySqlConnectionString))
                using (var command = new MySqlCommand(query, connection))
                {
                    // 核心防注入逻辑：添加参数（替代字符串拼接）
                    if (parameters != null && parameters.Length > 0) // 注意：数组用Length，集合用Count
                    {
                        command.Parameters.AddRange(parameters); // 无需ToArry()，直接传数组
                    }

                    connection.Open();
                    comboBox.BeginUpdate(); // 批量更新时提高性能
                    comboBox.Items.Clear(); // 先清空原有项

                    using (var reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            if (reader[displayField] != DBNull.Value)
                            {
                                comboBox.Items.Add(reader[displayField]);
                            }
                        }
                    }
                    comboBox.EndUpdate();
                    if (comboBox.Items.Count > 0 && !comboBox.IsDisposed)
                    {
                        comboBox.SelectedIndex = 0;
                    }
                }
            }
            catch (MySqlException ex)
            {
                MessageBox.Show($"数据库操作出错：{ex.Message}", "错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"发生错误：{ex.Message}", "错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }  

    }
}

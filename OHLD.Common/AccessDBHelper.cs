using System;
using System.Collections;
using System.Data;
using System.Data.OleDb;
using System.Windows.Forms;


namespace OHLD.Common
{
    public class AccessDBHelper
    {
        /// <summary>
        /// 获取或设置数据库连接字符串
        /// </summary>
        public string ConnStr { get; set; }







        public AccessDBHelper(string connStr)
        {
            this.ConnStr = connStr;
        }

        /// <summary>
        /// 执行脚本创建数据库
        /// </summary>
        /// <param name="script">建库脚本</param>
        /// <returns>返回成功或失败</returns>
        public bool CreatDB(string script)
        {
            bool ok = false;
            using (OleDbConnection dbConn = new OleDbConnection(this.ConnStr))
            {
                try
                {
                    dbConn.Open();
                    OleDbCommand sqlCmd = new OleDbCommand(script, dbConn);
                    sqlCmd.ExecuteNonQuery();
                    ok = true;
                }
                catch (Exception ex)
                {
                    //log.Error(ex.ToString());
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
        public DataTable GetDataTable(string sqlStr, OleDbParameter[] sqlParas)
        {
            DataTable dt = new DataTable();
            using (OleDbConnection dbConn = new OleDbConnection(this.ConnStr))
            {
                try
                {
                    dbConn.Open();
                    OleDbDataAdapter sqlDa = new OleDbDataAdapter(sqlStr, dbConn);
                    sqlDa.SelectCommand.CommandTimeout = 600;
                    if (sqlParas != null)
                    {
                        sqlDa.SelectCommand.Parameters.AddRange(sqlParas);
                    }
                    sqlDa.Fill(dt);
                }
                catch (Exception ex)
                {
                    //this.log.Error(ex.ToString() + "\r\n" + sqlStr);
                }
            }
            return dt;
        }

        /// <summary>
        /// 从access数据库中读取数据填充ComboBox下拉选项
        /// </summary>
        /// <param name="query">连接数据库字符串</param>
        /// <param name="comboBox">下拉框的名称</param>
        /// <param name="displayField">字段</param>
        public static void FillComboBoxFromOleDb(string query, ComboBox comboBox, string displayField ,string ConnectionString)
        {
            try
            {
                using (var connection = new OleDbConnection(ConnectionString))
                using (var command = new OleDbCommand(query, connection))
                {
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
            catch (OleDbException ex)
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

        /// <summary>
        /// 多表语句查询
        /// </summary>
        /// <param name="sqlStr">多条SQL语句，分号分隔</param>
        /// <param name="sqlParas">参数</param>
        /// <returns>数据集</returns>
        //public DataSet GetDataSet(string sqlStr, OleDbParameter[] sqlParas)
        //{
        //    DataSet ds = new DataSet();
        //    using (OleDbConnection dbConn = new OleDbConnection(this.ConnStr))
        //    {
        //        try
        //        {
        //            dbConn.Open();
        //            OleDbDataAdapter sqlDa = new OleDbDataAdapter(sqlStr, dbConn);
        //            sqlDa.SelectCommand.CommandTimeout = 600;
        //            if (sqlParas != null)
        //            {
        //                sqlDa.SelectCommand.Parameters.AddRange(sqlParas);
        //            }
        //            sqlDa.Fill(ds);
        //        }
        //        catch (Exception ex)
        //        {
        //            //this.log.Error(ex.ToString() + "\r\n" + sqlStr);
        //        }
        //    }
        //    return ds;
        //}

        /// <summary>
        /// 插入
        /// </summary>
        /// <param name="sqlStr">SQL语句</param>
        /// <param name="sqlParas">参数</param>
        /// <returns>受影响的行数</returns>
        public int InsertCmd(string sqlStr, OleDbParameter[] sqlParas)
        {
            int resultNum = 0;
            using (OleDbConnection dbConn = new OleDbConnection(this.ConnStr))
            {
                using (OleDbCommand cmd = new OleDbCommand(sqlStr, dbConn))
                {
                    try
                    {
                        dbConn.Open();
                        OleDbDataAdapter sqlCmd = new OleDbDataAdapter(sqlStr, dbConn);
                        sqlCmd.InsertCommand = cmd;
                        if (sqlParas != null)
                        {
                            foreach (OleDbParameter parm in sqlParas)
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
                        //this.log.Error(ex.ToString() + "\r\n" + sqlStr);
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
        public int UpdateCmd(string sqlStr, OleDbParameter[] sqlParas)
        {
            int resultNum = 0;
            using (OleDbConnection dbConn = new OleDbConnection(this.ConnStr))
            {
                using (OleDbCommand cmd = new OleDbCommand(sqlStr, dbConn))
                {
                    try
                    {
                        dbConn.Open();
                        OleDbDataAdapter sqlCmd = new OleDbDataAdapter(sqlStr, dbConn);
                        sqlCmd.UpdateCommand = cmd;
                        if (sqlParas != null)
                        {
                            foreach (OleDbParameter parm in sqlParas)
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
                        //this.log.Error(ex.ToString() + "\r\n" + sqlStr);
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
        public int DeleteCmd(string sqlStr, OleDbParameter[] sqlParas)
        {
            int resultNum = 0;
            using (OleDbConnection dbConn = new OleDbConnection(this.ConnStr))
            {
                using (OleDbCommand cmd = new OleDbCommand(sqlStr, dbConn))
                {
                    try
                    {
                        dbConn.Open();
                        OleDbDataAdapter sqlCmd = new OleDbDataAdapter(sqlStr, dbConn);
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
                        //this.log.Error(ex.ToString() + "\r\n" + sqlStr);
                    }
                }
            }
            return resultNum;
        }


        /// <summary>
        /// 事务
        /// </summary>
        /// <param name="sqlArr">失去了语句</param>
        /// <param name="sqlParas">参数</param>
        /// <returns></returns>
        public bool Transaction(ArrayList sqlArr, OleDbParameter[] sqlParas)
        {
            using (OleDbConnection dbConn = new OleDbConnection(this.ConnStr))
            {
                dbConn.Open();
                using (OleDbTransaction transaction = dbConn.BeginTransaction())
                {
                    try
                    {
                        foreach(string sql in sqlArr)
                        {
                            using (OleDbCommand cmd = new OleDbCommand(sql, dbConn))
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
    }
}

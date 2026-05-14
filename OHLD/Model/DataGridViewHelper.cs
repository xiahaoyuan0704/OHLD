using System;
using MySql.Data.MySqlClient;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.OleDb;//连接本地access数据库需要使用这个命名空间
using System.Data;
using Excel = Microsoft.Office.Interop.Excel;
using OHLD.UI;
using OHLD.Model.Structure;
using OHLD.Common;

namespace OHLD.Model
{
 
    public static class DataGridViewHelper
    {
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
        /// <summary>
        /// 为DataGridView添加行号
        /// </summary>
        /// <param name="dataGridView"></param>
        public static void AddRowNumbers(DataGridView dataGridView)
        {
            dataGridView.CellPainting += (sender, e) =>
            {
                if (e.ColumnIndex < 0 && e.RowIndex >= 0)
                {
                    e.Paint(e.ClipBounds, DataGridViewPaintParts.All);
                    Rectangle indexrect = e.CellBounds;
                    indexrect.Inflate(-2, -2);
                    TextRenderer.DrawText(e.Graphics, (e.RowIndex + 1).ToString(), e.CellStyle.Font, indexrect, e.CellStyle.ForeColor, TextFormatFlags.Right);
                    e.Handled = true;
                }
            };
        }

        /// <summary>
        /// 从DataGridView导出二维数组
        /// </summary>
        /// <param name="dataGridView">dataGridView名称</param>
        /// <param name="Column">从第0列开始，共计导出多少列</param>
        /// <returns></returns>
        public static object[,] PutOutArr(DataGridView dataGridView, int Column)//导出二维数组
        {
            object[,] ProjArr = new object[dataGridView.Rows.Count + 1, Column];//创建一个二维数组，用于存储DataGridView:ProjData的数据

            for (int col = 0; col < Column; col++)//表头行导出
            {
                ProjArr[0, col] = dataGridView.Columns[col].HeaderText;
            }

            for (int row = 0; row < dataGridView.Rows.Count; row++)//内容行导出，将二维数组的值设置为DataGridView中的值
            {
                for (int col = 0; col < Column; col++)
                {
                    ProjArr[row + 1, col] = dataGridView.Rows[row].Cells[col].Value;
                }
            }
            return ProjArr;
        }

        /// <summary>
        /// 从DataGridView导出指定行行区间数据到二维数组（含表头）
        /// </summary>
        /// <param name="dataGridView">DataGridView控件</param>
        /// <param name="Column">导出的列数（从第0列开始）</param>
        /// <param name="startRow">开始行索引（包含，从0开始）</param>
        /// <param name="endRow">结束行索引（包含，从0开始）</param>
        /// <returns>纯数据二维数组，无表头</returns>
        /// <exception cref="ArgumentOutOfRangeException"></exception>
        public static object[,] PutOutArrInRow(DataGridView dataGridView, int Column, int startRow, int endRow)
        {
            // 校验参数合法性：行号不能小于0、结束行不能大于总行数、开始行不能大于结束行
            if (startRow < 0 || endRow >= dataGridView.Rows.Count || startRow > endRow)
            {
                throw new ArgumentOutOfRangeException(nameof(startRow), "行号参数错误：开始行/结束行超出范围，或开始行大于结束行");
            }

            // 计算需要导出的总行数（数据行数量）
            int dataRowCount = endRow - startRow + 1;
            // 创建二维数组：行数=表头(1行)+数据行，列数=指定列数
            object[,] ProjArr = new object[dataRowCount + 1, Column];

            // 1. 导出表头（第一行）
            for (int col = 0; col < Column; col++)
            {
                ProjArr[0, col] = dataGridView.Columns[col].HeaderText;
            }

            // 2. 导出指定区间的内容行
            // arrayRow：二维数组中的行索引（从1开始，0是表头）
            int arrayRow = 1;
            // 遍历DataGridView中 startRow 到 endRow 的行
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = 0; col < Column; col++)
                {
                    ProjArr[arrayRow, col] = dataGridView.Rows[row].Cells[col].Value;
                }
                arrayRow++;
            }

            return ProjArr;
        }


        /// <summary>
        /// 通用加载单列式导/地线参数（缓存+返回Excel行数据）
        /// </summary>
        /// <param name="dgv">工程数据表格</param>
        /// <param name="colIndex">需要读取的型号列下标</param>
        /// <param name="wireCache">全局导地线缓存字典</param>
        /// <returns>型号 + 对应参数数组集合</returns>
        public static List<(string ModelName, object[] ParamArr)> GetConductorParamList( DataGridView dgv,int colIndex, Dictionary<string, Conductor> wireCache,string wireType)
        {
            var resultList = new List<(string, object[])>();

            // 1.提取当前列所有不重复型号
            object[] arrModel = GetDistinctColumn(colIndex, dgv);

            // 2.过滤+去重
            var distinctNames = arrModel
                .Where(x => x != null)
                .Select(x => x.ToString().Trim())
                .Where(x => x != "Empty" && !string.IsNullOrEmpty(x))
                .Distinct()
                .ToList();

            // 3.循环查询+缓存+组装参数
            foreach (string name in distinctNames)
            {
                if (wireCache.ContainsKey(name))
                    continue;

                string sql = "SELECT * FROM wire WHERE name = @Name";
                var paras = new List<MySqlParameter>
            {
                new MySqlParameter("@Name", name)
            };

                // --------------------------
                // 关键：不使用扩展方法，避免二义性
                // --------------------------
                DataTable dt = Global.dbSystem.GetDataTable(sql, paras.ToArray());
                Conductor model = null;

                if (dt != null && dt.Rows.Count > 0)
                {
                    model = new Conductor();
                    foreach (var prop in typeof(Conductor).GetProperties())
                    {
                        if (dt.Columns.Contains(prop.Name) && dt.Rows[0][prop.Name] != DBNull.Value)
                        {
                            prop.SetValue(model, dt.Rows[0][prop.Name]);
                        }
                    }
                }

                if (model == null)
                    continue;

                wireCache.Add(name, model);

                object[] paramRow = new object[]
                {
                model.area,
                model.diameter,
                model.RTS,
                model.weight,
                model.elas,
                model.alpha,
                model.coolvalue,
                model.linef,
                model.dancingCoff,
                wireType
                };

                resultList.Add((name, paramRow));
            }


            return resultList;
        }
        /// <summary>
        /// 杆塔荷载通用加载地线金具串绝缘子参数（缓存+返回Excel行数据）
        /// </summary>
        /// <param name="DG_ProjData"></param>
        /// <returns></returns>
        public static Dictionary<string, Insulator> GetBWingInsulatorCache(DataGridView DG_ProjData)
        {
            Dictionary<string, Insulator> cache = new Dictionary<string, Insulator>();

            // 第一步：遍历全表，收集唯一串
            for (int i = 0; i < DG_ProjData.Rows.Count; i++)
            {
                DataGridViewRow row = DG_ProjData.Rows[i];
                if (row.IsNewRow) continue;

                // 后侧 BWireStr01
                string type2 = GetSafeStr(row.Cells[39]);//
                string mat2 = GetSafeStr(row.Cells[40]);//
                string model2 = GetSafeStr(row.Cells[41]);//
                int num2 = GetSafeInt(row.Cells[42]);//BWireStr01_insNum

                // 前侧 BWireStr02
                string type1 = GetSafeStr(row.Cells[43]);//
                string mat1 = GetSafeStr(row.Cells[44]);//
                string model1 = GetSafeStr(row.Cells[45]);//
                int num1 = GetSafeInt(row.Cells[46]);//BWireStr02_insNum

                // KEY
                string key2 = $"{type2}_{mat2}_{model2}_{num2}";
                string key1 = $"{type1}_{mat1}_{model1}_{num1}";

                // 加入缓存（自动去重）
                AddToInsulatorCache(cache, key2);
                AddToInsulatorCache(cache, key1);
            }

            // 第二步：一次性计算所有串
            foreach (var kvp in cache)
            {
                string[] parts = kvp.Key.Split('_');
                if (parts.Length >= 4)
                {
                    string type = parts[0];
                    string mat = parts[1];
                    string model = parts[2];
                    int.TryParse(parts[3], out int num);
                    kvp.Value.CalInsPara(type, mat, model, num);
                }
            }

            return cache;
        }

        /// <summary>
        /// 杆塔荷载通用从工程数据表提取【导线悬垂串/耐张串】缓存（5个参数：类型+材质+型号+数量+垂直角）
        /// 自动去重 + 自动调用 CalInsPara(type, mat, model, num, vangle)
        /// </summary>
        public static Dictionary<string, Insulator> GetWingInsulatorCache(DataGridView DG_ProjData)
        {
            Dictionary<string, Insulator> cache = new Dictionary<string, Insulator>();

            // 1. 遍历全表，收集唯一导线串
            for (int i = 0; i < DG_ProjData.Rows.Count; i++)
            {
                DataGridViewRow row = DG_ProjData.Rows[i];
                if (row.IsNewRow) continue;

                // ===== 前侧 WireStr02 =====
                string type2 = GetSafeStr(row.Cells[24]);//WireStr02_Type
                string mat2 = GetSafeStr(row.Cells[26]);//WireStr02_insMaterial
                string model2 = GetSafeStr(row.Cells[27]);//WireStr02_insType
                int num2 = GetSafeInt(row.Cells[28]);//WireStr02_insNum
                double vangle2 = GetSafeDouble(row.Cells[25]);//WireStr02_Vangle

                // ===== 后侧 WireStr01 =====
                string type1 = GetSafeStr(row.Cells[29]);//WireStr01_Type
                string mat1 = GetSafeStr(row.Cells[31]);//WireStr01_insMaterial
                string model1 = GetSafeStr(row.Cells[32]);//WireStr01_insType
                int num1 = GetSafeInt(row.Cells[33]);//WireStr01_insNum
                double vangle1 = GetSafeDouble(row.Cells[30]);//WireStr01_Vangle

                // 生成KEY（5参数）
                string key2 = $"{type2}_{mat2}_{model2}_{num2}_{vangle2}";
                string key1 = $"{type1}_{mat1}_{model1}_{num1}_{vangle1}";

                // 加入缓存（自动去重）
                AddToInsulatorCache(cache, key2);
                AddToInsulatorCache(cache, key1);
            }

            // 2. 一次性计算所有绝缘子串
            foreach (var kvp in cache)
            {
                string[] parts = kvp.Key.Split('_');
                if (parts.Length >= 5)
                {
                    string type = parts[0];
                    string mat = parts[1];
                    string model = parts[2];
                    int.TryParse(parts[3], out int num);
                    double.TryParse(parts[4], out double vangle);

                    // 调用5参数重载
                    kvp.Value.CalInsPara(type, mat, model, num, vangle);
                }
            }

            return cache;
        }

        private static string GetSafeStr(DataGridViewCell cell)
        {
            if (cell == null || cell.Value == null)
                return "Empty";

            string val = cell.Value.ToString().Trim();
            return string.IsNullOrEmpty(val) ? "Empty" : val;
        }

        // 安全获取int（空/无效 → 返回0）
        private static int GetSafeInt(DataGridViewCell cell)
        {
            if (cell == null || cell.Value == null)
                return 0;

            if (int.TryParse(cell.Value.ToString().Trim(), out int result))
                return result;

            return 0;
        }
        private static double GetSafeDouble(DataGridViewCell cell)
        {
            if (cell == null || cell.Value == null)
                return 0.0;

            if (double.TryParse(cell.Value.ToString().Trim(), out double result))
                return result;

            return 0.0;
        }
        private static void AddToInsulatorCache(Dictionary<string, Insulator> cache, string key)
        {
            // 无效KEY不加入
            if (string.IsNullOrWhiteSpace(key))
                return;

            if (!cache.ContainsKey(key))
            {
                cache[key] = new Insulator();
            }
        }
        /// <summary>
        /// 检查DataGridView单元格数据是否在云端数据库中存在
        /// </summary>
        /// <param name="i"></param>
        /// <param name="col"></param>
        /// <param name="dataGridView"></param>
        /// <param name="MySqlTableName"></param>
        /// <param name="Field"></param>
        /// <param name="cellValue"></param>
        public static void CheckDataGrid(int i, int col, DataGridView dataGridView, string MySqlTableName, string Field, object cellValue)
        {
            if (dataGridView.Rows.Count == 0) return;
            //连接云端数据库weather表
            string query = $"SELECT * FROM " + MySqlTableName + " WHERE " + Field + " = @name";
            using (MySqlConnection connection01 = new MySqlConnection(Global.SQLConnectionString))
            {
                MySqlCommand comm01 = new MySqlCommand(query, connection01);
                try
                {
                    comm01.Parameters.AddWithValue("@name", cellValue.ToString());
                    connection01.Open();
                    using (MySqlDataReader dr1 = comm01.ExecuteReader())
                    {
                        if (!dr1.Read())
                        {
                            dataGridView.Rows[i].Cells[col].Style.BackColor = Color.Red;// 设置背景色为红色                            
                        }
                        else
                        { dataGridView.Rows[i].Cells[col].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的
                    }
                }
                catch (MySqlException ex11)
                {
                    Console.WriteLine($"Error Code: {ex11.Number}, Message: {ex11.Message}");
                }
                finally
                {
                    comm01.Cancel(); // 在close前调用cancel,防止数据库连接超时报错！！！
                }
            }
        }



        /// <summary>
        /// DataGridView导出到Excel，已经进行了释放com资源处理
        /// </summary>
        /// <param name="sheetName"></param>
        /// <param name="dataGridView"></param>
        public static void PutOutExcel(string sheetName, DataGridView dataGridView)
        {
            // 声明所有 COM 对象（含 Range，核心对象不提前释放）
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Range tempRange = null; // 管理所有隐式 Range

            try
            {
                // 1. 初始化 Excel，先设置基础属性（避免后续访问失效）
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    return;
                }
                xlApp.Visible = false;       // 导出时隐藏，避免界面闪烁
                xlApp.DisplayAlerts = false; // 关闭导出过程中的弹窗

                // 2. 创建工作簿/工作表
                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);
                xlWorkSheet = (Excel.Worksheet)xlWorkBook.Sheets["Sheet1"];
                xlWorkSheet.Name = sheetName;

                // 3. 筛选有效列（排除RowOrder）
                var validColumnIndices = new List<int>();
                for (int i = 0; i < dataGridView.Columns.Count; i++)
                {
                    var col = dataGridView.Columns[i];
                    if (!col.Name.Equals("RowOrder", StringComparison.OrdinalIgnoreCase) && col.Visible)
                    {
                        validColumnIndices.Add(i);
                    }
                }
                if (validColumnIndices.Count == 0)
                {
                    MessageBox.Show("无有效列可导出（已过滤RowOrder列）！");
                    return;
                }

                // 4. 构建过滤后的数据数组
                object[,] filteredData = GetFilteredData(dataGridView, validColumnIndices);

                // 5. 导出数据：显式声明 Range，用完即释放（核心修复点）
                tempRange = xlWorkSheet.Cells[1, 1].Resize(filteredData.GetLength(0), filteredData.GetLength(1)) as Excel.Range;
                tempRange.Value = filteredData;
                ReleaseComObject(tempRange); // 立即释放 Range，避免泄漏

                // 6. 导出完成：恢复Excel设置，显示界面
                xlApp.DisplayAlerts = true;
                MessageBox.Show("导出成功！", "操作成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                xlApp.Visible = true;                
            }
            catch (Exception ex)
            {
                // 异常时：彻底关闭Excel，释放所有资源
                MessageBox.Show($"导出失败: {ex.Message}\n{ex.StackTrace}", "程序异常", MessageBoxButtons.OK, MessageBoxIcon.Error);

                // 释放临时 Range
                ReleaseComObject(tempRange);

                // 关闭并释放核心对象
                if (xlWorkSheet != null) ReleaseComObject(xlWorkSheet);
                if (xlWorkBook != null)
                {
                    xlWorkBook.Close(SaveChanges: false);
                    ReleaseComObject(xlWorkBook);
                }
                if (xlApp != null)
                {
                    xlApp.Quit();
                    ReleaseComObject(xlApp);
                }

                // 强制回收，清理残留
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
            }
            finally
            {
                // 兜底释放：仅释放临时 Range（核心对象保留，供用户编辑Excel）
                ReleaseComObject(tempRange);

                // 绝对禁止：此处不释放 xlWorkSheet/xlWorkBook/xlApp，也不访问 xlApp 的任何属性
            }
        }
        /// <summary>
        /// 构建过滤后的数据数组（排除RowOrder列）
        /// </summary>
        /// <param name="dgv">DataGridView</param>
        /// <param name="validColumnIndices">有效列索引列表</param>
        /// <returns>过滤后的二维数据数组</returns>
        private static object[,] GetFilteredData(DataGridView dgv, System.Collections.Generic.List<int> validColumnIndices)
        {
            // 行数 = 表头行 + 数据行（排除新行）
            int rowCount = dgv.Rows.Count - (dgv.AllowUserToAddRows ? 1 : 0) + 1;
            int colCount = validColumnIndices.Count;

            // 初始化二维数组
            object[,] data = new object[rowCount, colCount];

            // 第一步：导出表头（第一行）
            for (int colIdx = 0; colIdx < colCount; colIdx++)
            {
                int dgvColIndex = validColumnIndices[colIdx];
                data[0, colIdx] = dgv.Columns[dgvColIndex].HeaderText;
            }

            // 第二步：导出数据行（从第二行开始）
            int dataRowIndex = 1;
            foreach (DataGridViewRow row in dgv.Rows)
            {
                if (row.IsNewRow) continue; // 跳过新行

                for (int colIdx = 0; colIdx < colCount; colIdx++)
                {
                    int dgvColIndex = validColumnIndices[colIdx];
                    data[dataRowIndex, colIdx] = row.Cells[dgvColIndex].Value ?? DBNull.Value;
                }
                dataRowIndex++;
            }

            return data;
        }
        /// <summary>
        /// 导出DataGridView数据到Excel：无数据仅导出表头，有数据导出表头+第一行
        /// </summary>
        /// <param name="sheetName">Excel工作表名称</param>
        /// <param name="dgv">数据源DataGridView</param>
        public static void PutOutExcelModel(string sheetName, DataGridView dgv)
        {
            // 校验输入参数
            if (dgv == null || dgv.Columns.Count == 0)
            {
                MessageBox.Show("DataGridView无有效列数据，无法导出！");
                return;
            }

            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;

            try
            {
                // 启动Excel应用
                xlApp = new Excel.Application();
                xlWorkBook = xlApp.Workbooks.Add();
                xlWorkSheet = (Excel.Worksheet)xlWorkBook.Worksheets[1];
                xlWorkSheet.Name = sheetName;

                int colCount = dgv.Columns.Count;
                // 判断是否存在数据行（排除新行、隐藏行）
                bool hasData = dgv.Rows.Count > 0 && !dgv.Rows[0].IsNewRow;

                // 构建导出数组：1行表头 + (0或1行数据)
                int rowCount = hasData ? 2 : 1;
                object[,] exportData = new object[rowCount, colCount];

                // 填充表头
                for (int i = 0; i < colCount; i++)
                {
                    exportData[0, i] = dgv.Columns[i].HeaderText;
                }

                // 填充第一行有效数据
                if (hasData)
                {
                    for (int i = 0; i < colCount; i++)
                    {
                        exportData[1, i] = dgv.Rows[0].Cells[i].Value ?? string.Empty;
                    }
                }

                // 批量写入Excel（效率更高）
                xlWorkSheet.Range["A1"].Resize[rowCount, colCount].Value = exportData;
                MessageBox.Show("模板导出成功，请填写后发管理员录入");
                xlApp.Visible = true;
                
            }
            catch (Exception ex)
            {
                MessageBox.Show($"导出失败：{ex.Message}");
            }
            finally
            {
                try
                {
                    // 1. 释放工作表对象（仅释放引用，不主动关闭Excel）
                    ReleaseComObject(xlWorkSheet);

                    // 2. 注意：此处不主动关闭工作簿/退出Excel！
                    // 因为你要手动操作并关闭Excel，程序只释放引用，不干预手动操作

                    // 3. 仅释放xlWorkBook的引用（不关闭），保留xlApp让你手动操作
                    if (xlWorkBook != null)
                    {
                        ReleaseComObject(xlWorkBook);
                        xlWorkBook = null;
                    }

                    // 4. 关键：不调用xlApp.Quit()！让Excel由你手动控制关闭
                    // 仅释放xlApp的引用（但保留进程，直到你手动关闭）
                    if (xlApp != null)
                    {
                        ReleaseComObject(xlApp);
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

        /// <summary>
        /// 封装COM对象释放方法，简化代码
        /// </summary>
        private static void ReleaseComObject(object obj)
        {
            // 1. 空值直接返回，避免无效操作
            if (obj == null)
                return;

            try
            {
                // 2. 循环释放，确保 RCW 计数降至 0（关键：解决计数残留问题）
                while (System.Runtime.InteropServices.Marshal.ReleaseComObject(obj) > 0)
                {
                    // 持续释放，直到引用计数为 0
                }
            }
            catch (Exception)
            {
                // 3. 捕获释放异常（对象已销毁/无效时触发），静默处理不崩溃
            }
            finally
            {
                // 4. 强制重置为 null，避免后续误判
                obj = null;
            }
        }

        public static Dictionary<string, InsulatorString> LoadAllInsulatorStringCache()
        {
            var cache = new Dictionary<string, InsulatorString>();
            string sql = "SELECT * FROM insulator_string";
            DataTable dt = Global.dbSystem.GetDataTable(sql, new MySqlParameter[0]);

            foreach (DataRow row in dt.Rows)
            {
                string model = row["Model"].ToString();
                if (!cache.ContainsKey(model))
                {
                    // 把当前 DataRow 复制到一个只有一行的 DataTable 里
                    DataTable singleRowTable = dt.Clone(); // 复制结构（列）
                    singleRowTable.ImportRow(row);        // 复制数据（当前行）

                    // 用 DataTable 版本的 ToSingleModel<T>()
                    var insulator = singleRowTable.ToSingleModel<InsulatorString>();
                    cache.Add(model, insulator);
                }
            }
            return cache;
        }

        // 同理，InsulatorX 也这样改
        public static Dictionary<string, InsulatorX> LoadAllInsulatorXCache()
        {
            var cache = new Dictionary<string, InsulatorX>();
            string sql = "SELECT * FROM insulator";
            DataTable dt = Global.dbSystem.GetDataTable(sql, new MySqlParameter[0]);

            foreach (DataRow row in dt.Rows)
            {
                string model = row["Model"].ToString();
                string mat = row["Material"].ToString();
                string key = model + "_" + mat;
                if (!cache.ContainsKey(key))
                {
                    DataTable singleRowTable = dt.Clone();
                    singleRowTable.ImportRow(row);
                    var insulator = singleRowTable.ToSingleModel<InsulatorX>();
                    cache.Add(key, insulator);
                }
            }
            return cache;
        }



        /// <summary>
        /// 云数据库中的数据全部导出到DataGridView
        /// </summary>
        /// <param name="tableName"></param>
        /// <param name="columnHeaders"></param>
        /// <param name="dataGridView"></param>
        public static void CloudAllToDGV(string tableName, List<string> columnHeaders, DataGridView dataGridView)
        {
            try
            {
                // 1. 获取 MySQL 列顺序（添加日志）
                List<string> mysqlColumnNames = GetMysqlTableColumnOrder(tableName);
                if (mysqlColumnNames.Count == 0)
                {
                    MessageBox.Show($"错误：表 `{tableName}` 未获取到任何列信息！");
                    return;
                }
                // 测试：弹窗显示获取到的列顺序（验证是否正确）
                // MessageBox.Show($"表 {tableName} 列顺序：{string.Join("，", mysqlColumnNames)}");

                // 2. 构造查询语句（添加日志）
                string query = $"SELECT `{string.Join("`, `", mysqlColumnNames)}` FROM `{tableName}`";
                // 测试：弹窗显示查询语句（验证是否正确）
                // MessageBox.Show($"查询语句：{query}");

                using (MySqlConnection connection01 = new MySqlConnection(Global.SQLConnectionString))
                {
                    MySqlCommand comm = new MySqlCommand(query, connection01);
                    try
                    {
                        connection01.Open();
                        DataTable dataTable1 = new DataTable();
                        MySqlDataAdapter adapter1 = new MySqlDataAdapter(comm);
                        int rowCount = adapter1.Fill(dataTable1); // 获取查询到的行数

                        // 测试：弹窗显示数据行数（验证是否查询到数据）
                        // MessageBox.Show($"查询到 {rowCount} 行数据");

                        if (rowCount == 0)
                        {
                            MessageBox.Show($"表 `{tableName}` 中无数据！");
                            dataGridView.DataSource = null;
                            return;
                        }

                        // 3. 绑定数据（关键：先清空原有列，避免残留）
                        dataGridView.DataSource = null; // 清空旧数据
                        dataGridView.Columns.Clear(); // 清空旧列
                        dataGridView.DataSource = dataTable1;

                        // 4. 强制列顺序和表头
                        if (columnHeaders.Count != mysqlColumnNames.Count)
                        {
                            MessageBox.Show($"警告：表头数量（{columnHeaders.Count}）与表列数量（{mysqlColumnNames.Count}）不匹配！");
                            return;
                        }

                        for (int i = 0; i < mysqlColumnNames.Count; i++)
                        {
                            DataGridViewColumn col = dataGridView.Columns[mysqlColumnNames[i]];
                            if (col == null)
                            {
                                MessageBox.Show($"警告：未找到列 `{mysqlColumnNames[i]}`！");
                                continue;
                            }
                            col.DisplayIndex = i; // 强制顺序
                            col.HeaderText = columnHeaders[i]; // 设置表头
                        }

                        // 样式设置
                        dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                        dataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                        dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
                    }
                    catch (MySqlException ex02)
                    {
                        MessageBox.Show($"数据库查询失败：{ex02.Message}\n查询语句：{query}");
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show($"数据绑定失败：{ex.Message}");
                    }
                    finally
                    {
                        comm.Cancel();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"CloudAllToDGV 整体异常：{ex.Message}");
            }
        }
        /// <summary>
        /// 获取 MySQL 表的真实列名（按表定义顺序）
        /// </summary>
        /// <param name="tableName">表名</param>
        /// <returns>列名列表（顺序与 MySQL 表一致）</returns>
        public static List<string> GetMysqlTableColumnOrder(string tableName)
        {
            List<string> columnNames = new List<string>();
            try
            {
                // 从连接字符串中提取数据库名（无需手动填写）
                MySqlConnectionStringBuilder builder = new MySqlConnectionStringBuilder(Global.SQLConnectionString);
                string databaseName = builder.Database; // 自动获取数据库名

                string query = $"SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS " +
                               $"WHERE TABLE_SCHEMA = @DatabaseName " +
                               $"AND TABLE_NAME = @TableName " +
                               $"ORDER BY ORDINAL_POSITION;"; // 按表定义顺序排序

                using (MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString))
                {
                    using (MySqlCommand cmd = new MySqlCommand(query, conn))
                    {
                        cmd.Parameters.AddWithValue("@DatabaseName", databaseName);
                        cmd.Parameters.AddWithValue("@TableName", tableName);
                        conn.Open();
                        MySqlDataReader reader = cmd.ExecuteReader();
                        while (reader.Read())
                        {
                            columnNames.Add(reader["COLUMN_NAME"].ToString());
                        }
                        reader.Close();
                    }
                }
            }
            catch (MySqlException ex)
            {
                MessageBox.Show($"获取列顺序失败：{ex.Message}");
            }
            catch (Exception ex)
            {
                MessageBox.Show($"提取数据库名失败：{ex.Message}");
            }
            return columnNames;
        }
        /// <summary>
        /// 按照query01连接云端数据库，按照List<string> myStringArray01重新添加表头名称，按照Col列数，将表头列重新
        /// </summary>
        /// <param name="query"></param>
        /// <param name="myStringArray01"></param>
        /// <param name="Col"></param>
        /// <param name="dataGridView"></param>
        public static void CloudToDGVforSpacer(string query, List<string> myStringArray01, DataGridView dataGridView)
        {
            using (MySqlConnection connection01 = new MySqlConnection(Global.SQLConnectionString))
            {
                MySqlCommand comm = new MySqlCommand(query, connection01);
                try
                {
                    connection01.Open();
                    DataTable dataTable1 = new DataTable();
                    MySqlDataAdapter adapter1 = new MySqlDataAdapter(comm);
                    adapter1.Fill(dataTable1);
                    dataGridView.DataSource = dataTable1;
                    string[] myStringArray = myStringArray01.ToArray();

                    for (int i = 0; i < myStringArray01.Count; i++)//Col是列数
                    {
                        dataGridView.Columns[i].HeaderText = myStringArray[i];
                    }

                    dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; // 设置行交替色
                    dataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; //设置表头文字居中对齐
                    dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
                }
                catch (MySqlException ex02)
                {
                    Console.WriteLine(ex02.Message);
                }
                finally
                {
                    comm.Cancel(); // 在close前调用cancel,防止数据库连接超时报错！！！
                }
            }
        }
        /// <summary>
        /// 将云端数据库数据表导入到DataGridView，并自动设置表头为注释
        /// </summary>
        /// <param name="query">链接语句</param>
        /// <param name="tableName">云端数据库数据表名称</param>
        /// <param name="dataGridView">DataGridView名</param>
        public static void CloudToDGV(string query, string tableName, DataGridView dataGridView, MySqlParameter[] parameters = null)
        {
            try
            {
                // 1. 先获取“字段名-注释”映射（原有逻辑，完全不变）
                var columnCommentMap = GetColumnCommentMap(tableName);

                using (var connection = new MySqlConnection(Global.SQLConnectionString))
                {
                    connection.Open();
                    // 新增：创建MySqlCommand，用于绑定参数（核心参数化逻辑）
                    using (var cmd = new MySqlCommand(query, connection))
                    {
                        // 绑定参数：有参数则添加，无参数则和原逻辑一致，兼容原有调用
                        if (parameters != null && parameters.Length > 0)
                        {
                            cmd.Parameters.AddRange(parameters);
                        }
                        // 用绑定好参数的cmd创建适配器，替代原直接传query的方式
                        using (var adapter = new MySqlDataAdapter(cmd))
                        {
                            var dataTable = new DataTable();
                            adapter.Fill(dataTable);
                            dataGridView.DataSource = dataTable;

                            // 2. 自动设置表头为注释（原有逻辑，完全不变）
                            foreach (DataColumn col in dataTable.Columns)
                            {
                                if (columnCommentMap.TryGetValue(col.ColumnName, out string comment))
                                {
                                    dataGridView.Columns[col.ColumnName].HeaderText = comment;
                                }
                            }

                            // 原有样式设置（原有逻辑，完全不变）
                            dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                            dataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                            dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"数据库连接失败: {ex.Message}\n\n将使用示例数据", "数据库错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }


        /// <summary>
        /// 将云端数据表导入到FilterableDataGridView，并自动设置表头为注释
        /// </summary>
        /// <param name="query"></param>
        /// <param name="tableName"></param>
        /// <param name="dataGridView"></param>
        public static void CloudToFDGV(string query, string tableName, FilterableDataGridView dataGridView, MySqlParameter[] parameters = null)
        {
            try
            {
                // 1. 先获取“字段名-注释”映射
                var columnCommentMap = GetColumnCommentMap(tableName);
                using (var connection = new MySqlConnection(Global.SQLConnectionString))
                {
                    connection.Open();
                    using (var adapter = new MySqlDataAdapter(query, connection))
                    {
                        // 核心新增：如果有参数，添加到适配器的查询命令中
                        if (parameters != null && parameters.Length > 0)
                        {
                            adapter.SelectCommand.Parameters.AddRange(parameters);
                        }
                        var dataTable = new DataTable();
                        adapter.Fill(dataTable);
                        dataGridView.SetDataSource(dataTable);

                        // 2. 自动设置表头为注释
                        foreach (DataColumn col in dataTable.Columns)
                        {
                            if (columnCommentMap.TryGetValue(col.ColumnName, out string comment))
                            {
                                dataGridView.Columns[col.ColumnName].HeaderText = comment;
                            }
                        }
                        dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                        dataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                        dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"数据库连接失败: {ex.Message}\n\n将使用示例数据", "数据库错误",
                MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>
        /// 获取MySQL表的“字段名-注释”映射字典
        /// </summary>
        /// <param name="tableName">表名</param>
        /// <returns>字段名（Key）→ 注释（Value）的字典</returns>
        public static Dictionary<string, string> GetColumnCommentMap(string tableName)
        {
            var commentMap = new Dictionary<string, string>();
            string query = @"SELECT COLUMN_NAME, COLUMN_COMMENT FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = @TableName;";

            using (var connection = new MySqlConnection(Global.SQLConnectionString))
            {
                connection.Open();
                using (var cmd = new MySqlCommand(query, connection))
                {
                    cmd.Parameters.AddWithValue("@TableName", tableName);
                    using (var reader = cmd.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            string columnName = reader["COLUMN_NAME"].ToString();
                            string comment = reader["COLUMN_COMMENT"].ToString();
                            // 若注释为空，默认用字段名
                            commentMap[columnName] = string.IsNullOrEmpty(comment) ? columnName : comment;
                        }
                    }
                }
            }
            return commentMap;
        }

      

        /// <summary>
        /// 将表头行字符串放入DataGridView。
        /// </summary>
        /// <param name="myStringArray01"></param>
        /// <param name="dataGridView"></param>
        public static void StrToDGVHeaderText(List<string> myStringArray01, DataGridView dataGridView)
        {
            string[] myStringArray = myStringArray01.ToArray();
            int Col = myStringArray.Length;
            for (int i = 0; i<Col; i++)//Col是列数
            {
                dataGridView.Columns[i].HeaderText = myStringArray[i];
            }
        }

        /// <summary>
        /// DataGridView导出到本地数据库Access
        /// </summary>
        /// <param name="query"></param>
        /// <param name="myStringArray01"></param>
        /// <param name="Col"></param>
        /// <param name="dataGridView"></param>
        public static void AccessToDGV(string query, List<string> myStringArray01, int Col, DataGridView dataGridView)
        {

            using (OleDbConnection connection01 = new OleDbConnection(Global.LocalConnectionString))
            {
                OleDbCommand comm = new OleDbCommand(query, connection01);
                try
                {
                    connection01.Open();
                    DataTable dataTable1 = new DataTable();
                    OleDbDataAdapter adapter1 = new OleDbDataAdapter(comm);
                    adapter1.Fill(dataTable1);
                    dataGridView.DataSource = dataTable1;
                    string[] myStringArray = myStringArray01.ToArray();

                    for (int i = 0; i < Col; i++)//Col是列数
                    {
                        dataGridView.Columns[i].HeaderText = myStringArray[i];
                    }

                    dataGridView.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; // 设置行交替色
                    dataGridView.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter; //设置表头文字居中对齐
                    //dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCellsExceptHeader;
                    dataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
                    dataGridView.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;//居中对齐
                    if (dataGridView.Columns["RowOrder"] != null)
                    {
                        dataGridView.Columns["RowOrder"].Visible = false;
                        // 额外防护：即使显示了也禁止编辑（双保险）
                        dataGridView.Columns["RowOrder"].ReadOnly = true;
                        dataGridView.Columns["RowOrder"].Resizable = DataGridViewTriState.False;
                    }
                }
                    catch (OleDbException ex02)
                {
                    Console.WriteLine(ex02.Message);
                }
                finally
                {
                    comm.Cancel(); // 在close前调用cancel,防止数据库连接超时报错！！！
                }
            }
        }


        /// <summary>
        /// 从一个数组里，筛选出【不存在于数据库表中】的元素，返回这些 “数据库里没有” 的元素。
        /// </summary>
        /// <param name="arr1"></param>
        /// <param name="connectionString">连接云数据库</param>
        /// <param name="tableName">MySql数据库的数据表名称</param>
        /// <param name="columnName">字段名称</param>
        /// <returns></returns>
        public static object[] FilterNonDatabaseElements(object[] arr1, string connectionString, string tableName, string columnName)
        {
            List<object> resultList = new List<object>();
            foreach (object item in arr1)
            {
                if (!IsElementInDatabase(item, connectionString, tableName, columnName))
                { resultList.Add(item); }
            }
            return resultList.ToArray();
        }
        /// <summary>
        /// 
        /// </summary>
        /// <param name="value"></param>
        /// <param name="connectionString"></param>
        /// <param name="tableName"></param>
        /// <param name="columnName"></param>
        /// <returns></returns>

        private static bool IsElementInDatabase(object value, string connectionString, string tableName, string columnName)
        {
            using (MySqlConnection connection01 = new MySqlConnection(connectionString))
            {
                connection01.Open();
                string query = $"SELECT COUNT(1) FROM {tableName} WHERE {columnName} = @Value";
                MySqlCommand comm01 = new MySqlCommand(query, connection01);
                comm01.Parameters.AddWithValue("@Value", value);
                int count = Convert.ToInt32(comm01.ExecuteScalar());
                return count > 0;
            }
        }
        /// <summary>
        /// 更新数据库（支持更新已有行+插入新增行），这段代码是数据库管理的userinform专用的，其它代码不能用这个
        /// </summary>
        /// <param name="dataGridView"></param>
        /// <param name="tableName"></param>
        /// <param name="connectionString"></param>
        public static void BulkUpdateDataGridToMySql(DataGridView dataGridView, string tableName, string connectionString)
        {
            if (dataGridView.Rows.Count == 0 || dataGridView.Columns.Count == 0)
                return;

            using (var connection = new MySqlConnection(connectionString))
            {
                connection.Open();
                using (var transaction = connection.BeginTransaction())
                {
                    try
                    {
                        SyncGridColumnsWithMySqlAA(connection, dataGridView, tableName, transaction);

                        foreach (DataGridViewRow row in dataGridView.Rows.Cast<DataGridViewRow>())
                        {
                            if (row.IsNewRow)
                                continue;

                            // 1. 获取关键值：原始RTX（Tag）、新RTX
                            string originalRtx = row.Tag?.ToString();
                            string newRtx = row.Cells["UserRTX"].Value?.ToString();

                            // 2. 校验新RTX不能为空（主键约束）
                            if (string.IsNullOrEmpty(newRtx))
                            {
                                MessageBox.Show($"行{row.Index + 1}的UserRTX不能为空，跳过该行", "警告", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                                continue;
                            }

                            // 3. 区分：已有行（UPDATE）、新增行（INSERT）
                            if (!string.IsNullOrEmpty(originalRtx))
                            {
                                // 已有行：执行UPDATE（用原始RTX定位，更新所有字段）
                                var updateSql = $"UPDATE `{tableName}` " +
                                               "SET `UserRTX` = @NewUserRTX, `ID` = @ID, `UserName` = @UserName, `Department` = @Department " +
                                               "WHERE `UserRTX` = @OriginalUserRTX";

                                using (var command = new MySqlCommand(updateSql, connection, transaction))
                                {
                                    command.Parameters.AddWithValue("@NewUserRTX", newRtx);
                                    command.Parameters.AddWithValue("@OriginalUserRTX", originalRtx);
                                    command.Parameters.AddWithValue("@ID", row.Cells["ID"].Value ?? DBNull.Value);
                                    command.Parameters.AddWithValue("@UserName", row.Cells["UserName"].Value ?? DBNull.Value);
                                    command.Parameters.AddWithValue("@Department", row.Cells["Department"].Value ?? DBNull.Value);

                                    int affectedRows = command.ExecuteNonQuery();
                                    if (affectedRows == 0)
                                    {
                                        throw new Exception($"行{row.Index + 1}更新失败：未找到原始主键为{originalRtx}的记录");
                                    }

                                    // 更新Tag为新值（后续修改时用）
                                    row.Tag = newRtx;
                                }
                            }
                            else
                            {
                                // 新增行：执行INSERT（无需WHERE条件，直接插入新数据）
                                // 先校验新RTX是否已存在（避免主键重复）
                                if (IsRtxExists(connection, transaction, tableName, newRtx))
                                {
                                    throw new Exception($"行{row.Index + 1}插入失败：UserRTX={newRtx}已存在（主键重复）");
                                }

                                var insertSql = $"INSERT INTO `{tableName}` (`UserRTX`, `ID`, `UserName`, `Department`) " +
                                               "VALUES (@NewUserRTX, @ID, @UserName, @Department)";

                                using (var command = new MySqlCommand(insertSql, connection, transaction))
                                {
                                    command.Parameters.AddWithValue("@NewUserRTX", newRtx);
                                    command.Parameters.AddWithValue("@ID", row.Cells["ID"].Value ?? DBNull.Value);
                                    command.Parameters.AddWithValue("@UserName", row.Cells["UserName"].Value ?? DBNull.Value);
                                    command.Parameters.AddWithValue("@Department", row.Cells["Department"].Value ?? DBNull.Value);

                                    command.ExecuteNonQuery();
                                    // 插入成功后，给Tag赋值（避免下次保存时再次当作新增行）
                                    row.Tag = newRtx;
                                }
                            }
                        }

                        transaction.Commit();
                        MessageBox.Show("数据保存成功（更新已有行+插入新增行）！", "操作成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        transaction.Rollback();
                        MessageBox.Show($"数据保存失败：{ex.Message}", "操作失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        throw;
                    }
                }
            }
        }
        private static bool IsRtxExists(MySqlConnection connection, MySqlTransaction transaction, string tableName, string rtx)
        {
            string query = $"SELECT COUNT(1) FROM `{tableName}` WHERE `UserRTX` = @UserRTX";
            using (var command = new MySqlCommand(query, connection, transaction))
            {
                command.Parameters.AddWithValue("@UserRTX", rtx);
                int count = Convert.ToInt32(command.ExecuteScalar());
                return count > 0; // 大于0表示已存在
            }
        }


        private static void SyncGridColumnsWithMySqlAA(MySqlConnection connection, DataGridView dataGridView, string tableName, MySqlTransaction transaction)
        {
            var queryColumnsSql = $@"SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_SCHEMA = DATABASE() AND TABLE_NAME = @TableName ORDER BY ORDINAL_POSITION";

            using (var command = new MySqlCommand(queryColumnsSql, connection, transaction))
            {
                command.Parameters.AddWithValue("@TableName", tableName);
                var reader = command.ExecuteReader();

                var dbColumnNames = new List<string>();
                while (reader.Read())
                {
                    var colName = reader["COLUMN_NAME"].ToString()?.ToLower();
                    if (!string.IsNullOrEmpty(colName))
                        dbColumnNames.Add(colName);
                }
                reader.Close();

                foreach (DataGridViewColumn gridCol in dataGridView.Columns)
                {
                    if (!dbColumnNames.Contains(gridCol.Name.ToLower()))
                    {
                        throw new Exception($"DataGridView 列 [{gridCol.Name}] 在 MySQL 表 [{tableName}] 中不存在，请检查列名是否一致！");
                    }
                }
            }
        }


        /// <summary>
        /// 将 DataGridView 数据批量保存到 MySQL 数据库（先清空表，再批量插入）
        /// </summary>
        /// <param name="dataGridView">要保存的 DataGridView</param>
        /// <param name="tableName">MySQL 目标表名</param>
        /// <param name="connectionString">MySQL 连接字符串（格式：server=xxx;user=xxx;pwd=xxx;database=xxx;）</param>
        public static void BulkInsertDataGridToMySql(DataGridView dataGridView, string tableName, string connectionString)
        {
            // 空数据直接返回
            if (dataGridView.Rows.Count == 0 || dataGridView.Columns.Count == 0)
                return;

            // MySQL 连接（使用 using 自动释放资源）
            using (var connection = new MySqlConnection(connectionString))
            {
                connection.Open();

                // 开启事务：确保清空表和插入数据原子性（要么全成功，要么全回滚）
                using (var transaction = connection.BeginTransaction())
                {
                    try
                    {
                        // 关键步骤1：同步 DataGridView 列名与 MySQL 表字段（确保列名一致）
                        SyncGridColumnsWithMySql(connection, dataGridView, tableName, transaction);

                        // 关键步骤2：清空目标表现有数据（如果需要保留历史数据，注释此行）
                        var deleteCommand = new MySqlCommand($"DELETE FROM `{tableName}`", connection, transaction);
                        deleteCommand.ExecuteNonQuery();

                        // 关键步骤3：构建插入语句（字段名用`包裹，避免关键字冲突）
                        var columnNames = string.Join(", ", dataGridView.Columns.Cast<DataGridViewColumn>().Select(c => $"`{c.Name}`")); // MySQL 字段名转义                        

                        // 构建参数占位符（@p0, @p1, ..., @pn）
                        var parameters = Enumerable.Range(0, dataGridView.Columns.Count).Select(i => $"@p{i}").ToList();

                        // 完整插入SQL
                        var insertSql = $"INSERT INTO `{tableName}` ({columnNames}) VALUES ({string.Join(", ", parameters)})";

                        // 关键步骤4：批量插入（参数化查询，避免SQL注入，提升效率）
                        using (var command = new MySqlCommand(insertSql, connection, transaction))
                        {
                            // 初始化参数（根据列数创建参数）
                            InitializeMySqlParameters(command, dataGridView.Columns);

                            // 遍历 DataGridView 行，批量执行插入
                            foreach (DataGridViewRow row in dataGridView.Rows.Cast<DataGridViewRow>())
                            {
                                // 跳过新行（DataGridView 默认的空行）
                                if (row.IsNewRow)
                                    continue;
                                
                                MapRowDataToMySqlParameters(row, command.Parameters);// 将行数据映射到参数

                                // 执行插入（批量执行时，MySQL 会自动优化）
                                command.ExecuteNonQuery();
                            }
                        }

                        // 提交事务（所有操作成功后生效）
                        transaction.Commit();
                        MessageBox.Show("数据保存到 MySQL 成功！", "操作成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        // 回滚事务（任何一步失败，恢复到操作前状态）
                        transaction.Rollback();
                        MessageBox.Show($"数据保存失败：{ex.Message}", "操作失败", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        throw; // 向上抛出异常，方便上层处理
                    }
                }
            }
        }

        /// <summary>
        /// 同步 DataGridView 列名与 MySQL 表字段（确保列名一致，避免插入失败）
        /// </summary>
        private static void SyncGridColumnsWithMySql(MySqlConnection connection, DataGridView dataGridView, string tableName, MySqlTransaction transaction)
        {
            // 查询 MySQL 表的所有字段名（忽略大小写，MySQL 字段名默认不区分大小写）
            var queryColumnsSql = $@"
            SELECT COLUMN_NAME 
            FROM INFORMATION_SCHEMA.COLUMNS 
            WHERE TABLE_SCHEMA = DATABASE() 
              AND TABLE_NAME = @TableName 
            ORDER BY ORDINAL_POSITION";

            using (var command = new MySqlCommand(queryColumnsSql, connection, transaction))
            {
                command.Parameters.AddWithValue("@TableName", tableName);
                var reader = command.ExecuteReader();

                // 收集 MySQL 表的字段名（转为小写，统一对比）
                var dbColumnNames = new List<string>();
                while (reader.Read())
                {
                    var colName = reader["COLUMN_NAME"].ToString()?.ToLower();
                    if (!string.IsNullOrEmpty(colName))
                        dbColumnNames.Add(colName);
                }
                reader.Close();

                // 检查 DataGridView 列是否在 MySQL 表中存在（不存在则抛出异常）
                foreach (DataGridViewColumn gridCol in dataGridView.Columns)
                {
                    if (!dbColumnNames.Contains(gridCol.Name.ToLower()))
                    {
                        throw new Exception($"DataGridView 列 [{gridCol.Name}] 在 MySQL 表 [{tableName}] 中不存在，请检查列名是否一致！");
                    }
                }
            }
        }

        /// <summary>
        /// 初始化 MySQL 参数（根据 DataGridView 列类型设置参数类型，提升插入效率）
        /// </summary>
        private static void InitializeMySqlParameters(MySqlCommand command, DataGridViewColumnCollection columns)
        {
            for (int i = 0; i < columns.Count; i++)
            {
                var col = columns[i];
                var param = new MySqlParameter($"@p{i}", GetMySqlDbType(col.ValueType));
                // 设置参数默认值（避免空值插入失败）
                param.Value = DBNull.Value;
                command.Parameters.Add(param);
            }
        }

        /// <summary>
        /// 将 .NET 类型映射为 MySQL 数据类型
        /// </summary>
        private static MySqlDbType GetMySqlDbType(Type netType)
        {
            if (netType == typeof(int) || netType == typeof(int?))
            {
                return MySqlDbType.Int32;
            }
            else if (netType == typeof(long) || netType == typeof(long?))
            {
                return MySqlDbType.Int64;
            }
            else if (netType == typeof(decimal) || netType == typeof(decimal?))
            {
                return MySqlDbType.Decimal;
            }
            else if (netType == typeof(double) || netType == typeof(double?))
            {
                return MySqlDbType.Double;
            }
            else if (netType == typeof(float) || netType == typeof(float?))
            {
                return MySqlDbType.Float;
            }
            else if (netType == typeof(DateTime) || netType == typeof(DateTime?))
            {
                return MySqlDbType.DateTime;
            }
            else if (netType == typeof(bool) || netType == typeof(bool?))
            {
                return MySqlDbType.Bit;
            }
            else if (netType == typeof(string))
            {
                return MySqlDbType.VarChar;
            }
            else if (netType == typeof(byte[]))
            {
                return MySqlDbType.Blob;
            }
            else
            {
                return MySqlDbType.VarChar; // 默认字符串类型，兼容大部分场景
            }
        }


        /// <summary>
        /// 将 DataGridView 行数据映射到 MySQL 参数（处理空值、类型转换）
        /// </summary>
        private static void MapRowDataToMySqlParameters(DataGridViewRow row, MySqlParameterCollection parameters)
        {
            for (int i = 0; i < parameters.Count; i++)
            {
                var cellValue = row.Cells[i].Value;

                // 处理空值（DBNull 或 null 转为 MySQL 可识别的 DBNull.Value）
                if (MathLibrary.IsNullOrEmpty(cellValue))
                {
                    parameters[i].Value = DBNull.Value;
                    continue;
                }

                // 处理数值类型精度（解决之前浮点数 2.8 变成 2.799999 的问题）
                if (cellValue is double dValue)
                {
                    parameters[i].Value = Math.Round(dValue, 2); // 保留2位小数，可根据需求调整
                }
                else if (cellValue is float fValue)
                {
                    parameters[i].Value = Math.Round(fValue, 2);
                }
                // 处理 DateTime 类型（确保 MySQL 能识别）
                else if (cellValue is DateTime dtValue)
                {
                    parameters[i].Value = dtValue.ToString("yyyy-MM-dd HH:mm:ss");
                }
                // 其他类型直接赋值（MySQL 会自动兼容大部分基础类型）
                else
                {
                    parameters[i].Value = cellValue;
                }
            }
        }


        public static void BulkInsertDataGridToAccess(DataGridView dataGridView, string tableName, string connectionString)
        {
            if (dataGridView.InvokeRequired)
            {
                dataGridView.Invoke(new Action(() => BulkInsertDataGridToAccess(dataGridView, tableName, connectionString)));
                return;
            }

            if (dataGridView.Rows.Count == 0 || dataGridView.Columns.Count == 0) return;

            bool originalAllowAddRows = dataGridView.AllowUserToAddRows;
            dataGridView.AllowUserToAddRows = false;

            var gridData = new List<object[]>();
            var validColumnIndices = new List<int>();
            lock (dataGridView)
            {
                dataGridView.Enabled = false;

                for (int i = 0; i < dataGridView.Columns.Count; i++)
                {
                    var col = dataGridView.Columns[i];
                    if (col.Visible && !col.Name.Equals("RowOrder", StringComparison.OrdinalIgnoreCase))
                    {
                        validColumnIndices.Add(i);
                    }
                }

                // 只对小数做2位四舍五入，字符串/日期/整数完全不动 ✅
                foreach (DataGridViewRow row in dataGridView.Rows)
                {
                    var rowData = new object[validColumnIndices.Count];
                    for (int i = 0; i < validColumnIndices.Count; i++)
                    {
                        int colIndex = validColumnIndices[i];
                        var val = row.Cells[colIndex].Value;

                        if (val == null || val == DBNull.Value || string.IsNullOrWhiteSpace(val.ToString()))
                        {
                            rowData[i] = DBNull.Value;
                        }
                        else
                        {
                            // ✅ 只处理小数，自动四舍五入2位，解决精度问题
                            if (double.TryParse(val.ToString(), out double d))
                            {
                                rowData[i] = Math.Round(d, 2); // 2位小数，你可改成3
                            }
                            // ✅ 字符串、日期、其他 完全不修改，原样保存
                            else
                            {
                                rowData[i] = val;
                            }
                        }
                    }
                    gridData.Add(rowData);
                }
            }

            try
            {
                using (var conn = new OleDbConnection(connectionString))
                {
                    conn.Open();
                    using (var trans = conn.BeginTransaction())
                    {
                        EnsureRowOrderColumnExists(conn, tableName, trans);

                        // ✅ 关键：自动获取数据库字段类型
                        var dbCols = GetTableColumns(conn, tableName, trans);
                        var businessCols = dbCols
                            .Where(c => !c.Name.Equals("RowOrder", StringComparison.OrdinalIgnoreCase))
                            .Take(validColumnIndices.Count)
                            .ToList();

                        var columnNames = businessCols.Select(c => $"[{c.Name}]").ToList();
                        columnNames.Add("[RowOrder]");
                        string colsStr = string.Join(", ", columnNames);

                        new OleDbCommand($"DELETE FROM [{tableName}]", conn, trans).ExecuteNonQuery();

                        int paramCount = columnNames.Count;
                        string paramPlaceholders = string.Join(", ", Enumerable.Range(0, paramCount).Select(p => $"@p{p}"));
                        string sql = $"INSERT INTO [{tableName}] ({colsStr}) VALUES ({paramPlaceholders})";

                        using (var cmd = new OleDbCommand(sql, conn, trans))
                        {
                            cmd.Parameters.Clear();

                            // ✅ 自动根据数据库类型创建参数（文本=文本，数字=数字，完全匹配）
                            for (int i = 0; i < businessCols.Count; i++)
                            {
                                var colType = businessCols[i].Type;
                                var p = cmd.Parameters.Add($"@p{i}", colType);
                                p.SourceColumn = businessCols[i].Name;
                            }

                            // ✅ RowOrder 固定为整数
                            cmd.Parameters.Add($"@p{paramCount - 1}", OleDbType.Integer);

                            // 插入数据
                            for (int r = 0; r < gridData.Count; r++)
                            {
                                var row = gridData[r];
                                for (int i = 0; i < row.Length; i++)
                                {
                                    cmd.Parameters[i].Value = row[i];
                                }
                                cmd.Parameters[paramCount - 1].Value = r;
                                cmd.ExecuteNonQuery();
                            }
                        }

                        trans.Commit();
                    }
                }
            }
            finally
            {
                lock (dataGridView)
                {
                    dataGridView.Enabled = true;
                    dataGridView.AllowUserToAddRows = originalAllowAddRows;
                }
            }
        }

        // ✅ 辅助类：存储字段名 + 对应OleDb类型
        public class DbColumn
        {
            public string Name { get; set; }
            public OleDbType Type { get; set; }
        }

        // ✅ 核心：自动读取Access表所有字段的真实类型（文本/数字/小数/日期）
        private static List<DbColumn> GetTableColumns(OleDbConnection conn, string tableName, OleDbTransaction trans)
        {
            var list = new List<DbColumn>();
            using (var cmd = new OleDbCommand($"SELECT TOP 1 * FROM [{tableName}]", conn, trans))
            {
                using (var reader = cmd.ExecuteReader(CommandBehavior.SchemaOnly))
                {
                    var dt = reader.GetSchemaTable();
                    foreach (DataRow row in dt.Rows)
                    {
                        string colName = row["ColumnName"].ToString();
                        Type netType = (Type)row["DataType"];
                        OleDbType oleType = OleDbType.VarWChar;

                        if (netType == typeof(string)) oleType = OleDbType.VarWChar;
                        else if (netType == typeof(double) || netType == typeof(decimal)) oleType = OleDbType.Decimal;
                        else if (netType == typeof(int)) oleType = OleDbType.Integer;
                        else if (netType == typeof(DateTime)) oleType = OleDbType.Date;
                        else oleType = OleDbType.Variant;

                        list.Add(new DbColumn { Name = colName, Type = oleType });
                    }
                }
            }
            return list;
        }


        //public static void BulkInsertDataGridToAccess(DataGridView dataGridView, string tableName, string connectionString)
        //{
        //    // 前置校验：锁定Grid，禁止UI干扰
        //    if (dataGridView.InvokeRequired)
        //    {
        //        dataGridView.Invoke(new Action(() => BulkInsertDataGridToAccess(dataGridView, tableName, connectionString)));
        //        return;
        //    }

        //    if (dataGridView.Rows.Count == 0 || dataGridView.Columns.Count == 0) return;

        //    // 新增：保存原始AllowUserToAddRows状态（关键，避免覆盖用户原有设置）
        //    bool originalAllowAddRows = dataGridView.AllowUserToAddRows;
        //    // 强制禁用自动新增行，从根源杜绝空行
        //    dataGridView.AllowUserToAddRows = false;

        //    // 1. 缓存Grid所有行数据（脱离UI线程，避免遍历过程中行顺序变化）
        //    var gridData = new List<object[]>();
        //    var validColumnIndices = new List<int>(); // 仅保存有效列的索引，避免后续计算
        //    lock (dataGridView)
        //    {
        //        // 禁用Grid操作，防止保存时行/列变化（移除AllowUserToAddRows的临时修改）
        //        dataGridView.Enabled = false;

        //        // 筛选有效列（排除RowOrder、隐藏列）
        //        for (int i = 0; i < dataGridView.Columns.Count; i++)
        //        {
        //            var col = dataGridView.Columns[i];
        //            if (col.Visible && !col.Name.Equals("RowOrder", StringComparison.OrdinalIgnoreCase))
        //            {
        //                validColumnIndices.Add(i);
        //            }
        //        }

        //        // 缓存每行数据（按Grid显示顺序，一次性读取）
        //        // 修改：直接遍历，无需判断IsNewRow（因为已禁用AllowUserToAddRows，无新行）
        //        foreach (DataGridViewRow row in dataGridView.Rows)
        //        {
        //            var rowData = new object[validColumnIndices.Count];
        //            for (int i = 0; i < validColumnIndices.Count; i++)
        //            {
        //                int colIndex = validColumnIndices[i];
        //                rowData[i] = row.Cells[colIndex].Value ?? DBNull.Value;
        //            }
        //            gridData.Add(rowData); // 缓存的行顺序 = Grid显示顺序，永不改变
        //        }
        //    }

        //    try
        //    {
        //        using (var connection = new OleDbConnection(connectionString))
        //        {
        //            connection.Open();
        //            // 使用Access支持的隔离级别 ReadCommitted
        //            using (var transaction = connection.BeginTransaction(IsolationLevel.ReadCommitted))
        //            {
        //                //try
        //                //{
        //                    // 2. 确保RowOrder字段存在
        //                    EnsureRowOrderColumnExists(connection, tableName, transaction);

        //                    // 3. 获取数据库字段名（仅用于拼接SQL，不修改Grid）
        //                    var dbColumnNames = GetDatabaseColumnNames(connection, tableName);
        //                    var businessDbColumns = dbColumnNames
        //                        .Where(c => !c.Equals("RowOrder", StringComparison.OrdinalIgnoreCase))
        //                        .Take(validColumnIndices.Count) // 仅取和Grid有效列匹配的数量
        //                        .Select(c => $"[{c}]")
        //                        .ToList();
        //                    businessDbColumns.Add("[RowOrder]"); // 固定最后一列
        //                    string columnNames = string.Join(", ", businessDbColumns);

        //                    // 4. 删除现有数据（清空旧数据，避免干扰）
        //                    new OleDbCommand($"DELETE FROM [{tableName}]", connection, transaction).ExecuteNonQuery();

        //                    // 5. 构建参数化SQL（参数数量 = 业务列数 + 1）
        //                    int paramCount = businessDbColumns.Count;
        //                    string parameters = string.Join(", ", Enumerable.Range(0, paramCount).Select(i => $"@p{i}"));
        //                    string insertSql = $"INSERT INTO [{tableName}] ({columnNames}) VALUES ({parameters})";

        //                    using (var cmd = new OleDbCommand(insertSql, connection, transaction))
        //                    {
        //                        // 6. 初始化参数（一次性创建，重复赋值）
        //                        cmd.Parameters.Clear();
        //                        for (int i = 0; i < paramCount; i++)
        //                        {
        //                            cmd.Parameters.Add($"@p{i}", OleDbType.Variant);
        //                        }

        //                        // 7. 按缓存的行数据批量插入（顺序绝对固定）
        //                        for (int rowIndex = 0; rowIndex < gridData.Count; rowIndex++)
        //                        {
        //                            var rowData = gridData[rowIndex];
        //                            // 7.1 赋值业务列（严格按缓存顺序）
        //                            for (int i = 0; i < rowData.Length; i++)
        //                            {
        //                                cmd.Parameters[$"@p{i}"].Value = rowData[i];
        //                            }
        //                            // 7.2 赋值RowOrder（行索引 = 行序，绝对连续）
        //                            cmd.Parameters[$"@p{paramCount - 1}"].Value = rowIndex;
        //                            // 7.3 执行插入
        //                            cmd.ExecuteNonQuery();
        //                        }

        //                        // 8. 行序校验：插入完成后立即验证（防偶发错乱）
        //                        VerifyRowOrder(connection, tableName, transaction, gridData.Count);
        //                    }

        //                    transaction.Commit();
        //                //}
        //                //catch (Exception ex)
        //                //{
        //                //    transaction.Rollback();
        //                //    throw new Exception($"保存失败：{ex.Message}", ex);
        //                //}
        //            }
        //        }
        //    }
        //    finally
        //    {
        //        // 恢复Grid操作
        //        lock (dataGridView)
        //        {
        //            dataGridView.Enabled = true;
        //            // 关键：恢复用户原始的AllowUserToAddRows设置（而非强制开启）
        //            dataGridView.AllowUserToAddRows = originalAllowAddRows;
        //        }
        //    }
        //}

        /// <summary>
        /// 读取数据：强制按RowOrder排序，绝对还原Grid顺序 + 无空行
        /// </summary>
        public static DataTable LoadDataFromAccess(string tableName, string connectionString)
        {
            var dt = new DataTable();
            using (var conn = new OleDbConnection(connectionString))
            {
                conn.Open();
                // 强制按RowOrder升序，且用TOP 100 PERCENT确保排序生效
                string selectSql = $"SELECT TOP 100 PERCENT * FROM [{tableName}] ORDER BY RowOrder ASC";
                using (var adapter = new OleDbDataAdapter(selectSql, conn))
                {
                    adapter.Fill(dt);
                }
            }
            // 1. 隐藏DataTable中的RowOrder列（绑定到Grid后自动不显示）
            if (dt.Columns.Contains("RowOrder"))
            {
                dt.Columns["RowOrder"].ColumnMapping = MappingType.Hidden;
            }
            return dt;
        }

        #region 核心辅助方法（防错关键）
        /// <summary>
        /// 缓存Grid数据前，先获取数据库字段名（不修改Grid列名）
        /// </summary>
        private static List<string> GetDatabaseColumnNames(OleDbConnection conn, string tableName)
        {
            return conn.GetSchema("Columns", new[] { null, null, tableName, null })
                .AsEnumerable()
                .OrderBy(r => Convert.ToInt32(r["ORDINAL_POSITION"]))
                .Select(r => r["COLUMN_NAME"].ToString().Trim())
                .ToList();
        }

        /// <summary>
        /// 确保RowOrder字段存在
        /// </summary>
        private static void EnsureRowOrderColumnExists(OleDbConnection conn, string tableName, OleDbTransaction tran)
        {
            var schema = conn.GetSchema("Columns", new[] { null, null, tableName, "RowOrder" });
            if (schema.Rows.Count == 0)
            {
                new OleDbCommand($"ALTER TABLE [{tableName}] ADD COLUMN RowOrder LONG", conn, tran).ExecuteNonQuery();
            }
        }

        /// <summary>
        /// 行序校验：确保插入的RowOrder是连续的0,1,2...N-1
        /// </summary>
        private static void VerifyRowOrder(OleDbConnection conn, string tableName, OleDbTransaction tran, int rowCount)
        {
            var cmd = new OleDbCommand($@"
            SELECT COUNT(*) FROM (
                SELECT RowOrder FROM [{tableName}] 
                ORDER BY RowOrder ASC
            ) AS T 
            WHERE RowOrder NOT BETWEEN 0 AND {rowCount - 1}", conn, tran);
            int errorCount = Convert.ToInt32(cmd.ExecuteScalar());
            if (errorCount > 0)
            {
                throw new Exception($"行序校验失败：发现{errorCount}行RowOrder异常，数据顺序可能错乱");
            }
        }
        #endregion



        /// <summary>
        /// 将9列的二维数组dataArr显示到dataGridView1中
        /// </summary>
        /// <param name="dataArr">数据源：9列的二维数组</param>
        /// <param name="dataGridView">目标DataGridView控件</param>
        public static void ShowDataArrInGridView(object[,] dataArr, DataGridView dataGridView)
            {
            // 检查数组是否有效
            if (dataArr == null)
            {
                throw new ArgumentNullException(nameof(dataArr), "二维数组不能为null");
            }

            int rowCount = dataArr.GetLength(0); // 数组行数
            int colCount = dataArr.GetLength(1); // 数组列数

            // 1. 创建DataTable并使用DataGridView的列名
            DataTable projDt = new DataTable();
            foreach (DataGridViewColumn col in dataGridView.Columns)
            {
                // 使用现有列名和类型（如果需要严格匹配类型可修改此处）
                projDt.Columns.Add(col.Name, typeof(object));
            }

            // 2. 向DataTable添加数据行（从数组第一行开始）
            for (int i = 0; i < rowCount; i++) // i从0开始，全部数据行都导入
            {
                DataRow row = projDt.NewRow();
                for (int j = 0; j < colCount; j++)
                {
                    // 处理空值
                    row[j] = dataArr[i, j] ?? DBNull.Value;
                }
                projDt.Rows.Add(row);
            }

            // 3. 将DataTable绑定到DataGridView
            dataGridView.DataSource = projDt;
        }



        /// <summary>
        /// 检查DataGridView指定两列的组合数据是否存在于MySQL数据库表中，不存在则标红单元格并返回结果
        /// </summary>
        /// <param name="col1">第一列索引</param>
        /// <param name="col2">第二列索引</param>
        /// <param name="dataGridView">目标DataGridView</param>
        /// <param name="connectionString">数据库连接字符串</param>
        /// <param name="tableName">数据库表名</param>
        /// <param name="columnName1">数据库对应第一列名</param>
        /// <param name="columnName2">数据库对应第二列名</param>
        /// <returns>是否存在无效数据（组合不存在于数据库）</returns>
        public static bool CheckColumnPairExists(int col1, int col2, DataGridView dataGridView,string connectionString, string tableName, string columnName1, string columnName2)
        {
            bool hasInvalidData = false;// 标记是否存在无效数据            
            object[,] pairValues = GetDistinctColumnPairsAs2DArray(col1, col2, dataGridView);// 1. 获取两列的不重复组合数据
            if (pairValues == null || pairValues.GetLength(0) == 0)
                return hasInvalidData;

            // 2. 过滤出数据库中不存在的组合
            object[,] nonDatabasePairs = FilterNonDatabasePairs(pairValues, connectionString, tableName, columnName1, columnName2);

            // 将无效组合存入HashSet以便快速查询（处理null和空值）
            HashSet<Tuple<string, string>> invalidPairs = new HashSet<Tuple<string, string>>();
            for (int i = 0; i < nonDatabasePairs.GetLength(0); i++)
            {
                string val1 = nonDatabasePairs[i, 0]?.ToString()?.Trim() ?? string.Empty;
                string val2 = nonDatabasePairs[i, 1]?.ToString()?.Trim() ?? string.Empty;
                invalidPairs.Add(Tuple.Create(val1, val2));
            }

            // 3. 遍历DataGridView行，标记无效单元格
            foreach (DataGridViewRow row in dataGridView.Rows)
            {
                if (row.IsNewRow) continue;

                // 获取两列单元格值
                DataGridViewCell cell1 = row.Cells[col1];
                DataGridViewCell cell2 = row.Cells[col2];

                string val1 = cell1.Value?.ToString()?.Trim() ?? string.Empty;
                string val2 = cell2.Value?.ToString()?.Trim() ?? string.Empty;

                // 判断：两列都空则不标红；否则检查是否为无效组合
                bool isBothEmpty = string.IsNullOrEmpty(val1) && string.IsNullOrEmpty(val2);
                bool isInvalid = !isBothEmpty && invalidPairs.Contains(Tuple.Create(val1, val2));

                // 标红无效组合的单元格（两列都标红）
                if (isInvalid)
                {
                    cell1.Style.BackColor = Color.Red;
                    cell2.Style.BackColor = Color.Red;
                    hasInvalidData = true;
                }
                else
                {
                    cell1.Style.BackColor = Color.White;
                    cell2.Style.BackColor = Color.White;
                }
            }

            return hasInvalidData;
        }

        /// <summary>
        /// 获取 DataGridView 中两列组合的所有不重复项，并以二维数组形式返回。
        /// </summary>
        /// <param name="col1">第一列的索引。</param>
        /// <param name="col2">第二列的索引。</param>
        /// <param name="dataGridView">数据源 DataGridView。</param>
        /// <returns>一个 object[,] 二维数组，每行包含两个元素，分别对应两列的值。</returns>
        public static object[,] GetDistinctColumnPairsAs2DArray(int col1, int col2, DataGridView dataGridView)
        {
            // 1. 输入验证
            if (dataGridView == null)
                throw new ArgumentNullException(nameof(dataGridView));

            if (dataGridView.Rows.Count < 1 || dataGridView.Columns.Count == 0)
                return new object[0, 0]; // 返回一个空的二维数组

            if (col1 < 0 || col1 >= dataGridView.Columns.Count || col2 < 0 || col2 >= dataGridView.Columns.Count)
                throw new ArgumentOutOfRangeException("列索引超出范围。");

            // 2. 使用 HashSet<Tuple<object, object>> 来自动处理重复项
            HashSet<Tuple<object, object>> uniquePairs = new HashSet<Tuple<object, object>>();

            foreach (DataGridViewRow row in dataGridView.Rows)
            {
                if (row.IsNewRow) continue;

                object value1 = row.Cells[col1].Value;
                object value2 = row.Cells[col2].Value;

                uniquePairs.Add(Tuple.Create(value1, value2));
            }

            // 3. 将 HashSet<Tuple> 转换为 object[,]
            int resultCount = uniquePairs.Count;
            object[,] resultArray = new object[resultCount, 2]; // 行数为不重复项的数量，列数固定为2

            int index = 0;
            foreach (var pair in uniquePairs)
            {
                resultArray[index, 0] = pair.Item1; // 第一列
                resultArray[index, 1] = pair.Item2; // 第二列
                index++;
            }
            return resultArray;
        }

        /// <summary>
        /// 过滤二维数组，仅保留在指定数据库表中不能找到对应字段组合的行。
        /// </summary>
        /// <param name="dataArray">包含两列数据组合的二维数组 (object[,])。</param>
        /// <param name="connectionString">数据库连接字符串。</param>
        /// <param name="tableName">要查询的数据库表名。</param>
        /// <param name="columnName1">数据库表中与数组第一列对应的字段名。</param>
        /// <param name="columnName2">数据库表中与数组第二列对应的字段名。</param>
        /// <returns>过滤后的二维数组。</returns>
        public static object[,] FilterNonDatabasePairs(object[,] dataArray, string connectionString, string tableName, string columnName1, string columnName2)
        {
            // 1. 输入验证
            if (dataArray == null || dataArray.GetLength(0) == 0)
            {
                return new object[0, 0];
            }
            if (string.IsNullOrEmpty(tableName) || string.IsNullOrEmpty(columnName1) || string.IsNullOrEmpty(columnName2))
            {
                throw new ArgumentException("表名和列名不能为空。");
            }

            // 2. 使用 List 来临时存储有效的行数据
            List<object[]> validRows = new List<object[]>();

            int rowCount = dataArray.GetLength(0);

            // 3. 遍历二维数组的每一行
            for (int i = 0; i < rowCount; i++)
            {
                object value1 = dataArray[i, 0];
                object value2 = dataArray[i, 1];

                // 4. 检查这对组合是否存在于数据库中
                if (!ArePairInDatabase(value1, value2, connectionString, tableName, columnName1, columnName2))
                {
                    // 如果存在，则将这一行添加到 List 中
                    validRows.Add(new object[] { value1, value2 });
                }
            }

            // 5. 将 List<object[]> 转换为 object[,]
            int resultRowCount = validRows.Count;
            object[,] resultArray = new object[resultRowCount, 2];

            for (int i = 0; i < resultRowCount; i++)
            {
                resultArray[i, 0] = validRows[i][0];
                resultArray[i, 1] = validRows[i][1];
            }

            return resultArray;
        }

        /// <summary>
        /// 检查指定的两个值组合是否存在于数据库的指定表和字段中。
        /// </summary>
        /// <param name="value1">对应 columnName1 的值。</param>
        /// <param name="value2">对应 columnName2 的值。</param>
        /// <param name="connectionString">数据库连接字符串。</param>
        /// <param name="tableName">要查询的数据库表名。</param>
        /// <param name="columnName1">数据库字段名。</param>
        /// <param name="columnName2">数据库字段名。</param>
        /// <returns>如果存在则返回 true，否则返回 false。</returns>
        private static bool ArePairInDatabase(object value1, object value2, string connectionString, string tableName, string columnName1, string columnName2)
        {
            // 动态构建 SQL 查询语句
            string query = $"SELECT COUNT(1) FROM `{tableName}` WHERE `{columnName1}` = @Value1 AND `{columnName2}` = @Value2";

            using (MySqlConnection connection = new MySqlConnection(connectionString))
            {
                using (MySqlCommand command = new MySqlCommand(query, connection))
                {
                    // 使用参数化查询，避免 SQL 注入风险
                    command.Parameters.AddWithValue("@Value1", value1 ?? DBNull.Value);
                    command.Parameters.AddWithValue("@Value2", value2 ?? DBNull.Value);

                    try
                    {
                        connection.Open();
                        // ExecuteScalar 执行查询并返回第一行第一列的值
                        long count = (long)command.ExecuteScalar();
                        return count > 0;
                    }
                    catch (Exception ex)
                    {
                        // 异常处理，例如记录日志
                        Console.WriteLine($"数据库查询出错: {ex.Message}");
                        // 发生异常时，为避免误保留数据，返回 true（视为存在，不保留此行）
                        return true;
                    }
                }
            }
        }
        /// <summary>
        /// 检查DataGridView指定列的数据是否存在于数据库表中，不存在则标红并返回检查结果
        /// </summary>
        /// <param name="cols">DataGridView的目标列索引</param>
        /// <param name="dataGridView">目标DataGridView控件</param>
        /// <param name="connectionString">数据库连接字符串</param>
        /// <param name="tableName">数据库表名</param>
        /// <param name="columnName">数据库表中的字段名</param>
        /// <returns>是否存在不存在于数据库的值（存在则返回true）</returns>
        public static bool CheckColumnDataExists(int cols, DataGridView dataGridView, string connectionString, string tableName, string columnName)
        {
            // 标记是否存在无效数据
            bool hasInvalidData = false;

            // 安全校验：避免传入无效的DataGridView或列索引
            if (dataGridView == null || cols < 0 || cols >= dataGridView.Columns.Count)
            {
                throw new ArgumentOutOfRangeException(nameof(cols), "列索引无效或DataGridView未实例化");
            }

            // 1. 获取目标列的所有不重复值
            object[] columnValues = GetDistinctColumn(cols, dataGridView);
            if (columnValues == null || columnValues.Length == 0)
            {
                // 无数据时，列头标为浅绿色（默认全有效）
                dataGridView.Columns[cols].HeaderCell.Style.BackColor = Color.LightGreen;
                return hasInvalidData;
            }

            // 2. 过滤出数据库中不存在的值
            object[] nonDatabaseValuesArr = FilterNonDatabaseElements(columnValues, connectionString, tableName, columnName);
            HashSet<string> nonDatabaseValues = new HashSet<string>(nonDatabaseValuesArr.Where(v => v != null).Select(v => v.ToString()?.Trim()),
                StringComparer.OrdinalIgnoreCase);

            // 3. 遍历DataGridView行，标记无效单元格
            int totalRows = dataGridView.Rows.Count;
            for (int i = 0; i < totalRows; i++)
            {
                // 跳过新行（如果启用了AllowUserToAddRows）
                if (dataGridView.Rows[i].IsNewRow) continue;

                DataGridViewCell cell = dataGridView.Rows[i].Cells[cols];
                string cellValue = cell.Value?.ToString()?.Trim();

                // 判断是否为无效值（非空且不存在于数据库中）
                bool isInvalid = !string.IsNullOrEmpty(cellValue) && nonDatabaseValues.Contains(cellValue);

                // 设置单元格样式：无效标红，有效标白
                cell.Style.BackColor = isInvalid ? Color.Red : Color.White;

                // 更新无效数据标记
                if (isInvalid)
                    hasInvalidData = true;
            }

            // 4. 核心新增：根据无效数据标记设置列头背景色
            // 有无效数据 → 列头标红；全有效 → 列头标浅绿色
            DataGridViewColumn targetColumn = dataGridView.Columns[cols];
            targetColumn.HeaderCell.Style.BackColor = hasInvalidData ? Color.Red : Color.LightGreen;

            return hasInvalidData;
        }


        /// <summary>
        /// 获取DataGridView指定列的所有不重复值，它返回一个 object [] 数组，注意！不包含表头行！

        /// </summary>
        public static object[] GetDistinctColumn(int columnIndex, DataGridView dataGridView)
        {
            if (columnIndex < 0 || columnIndex >= dataGridView.Columns.Count)
                return Array.Empty<object>();

            HashSet<object> distinctValues = new HashSet<object>();
            foreach (DataGridViewRow row in dataGridView.Rows)
            {
                if (!row.IsNewRow && row.Cells[columnIndex].Value != null)
                    distinctValues.Add(row.Cells[columnIndex].Value);
            }
            return distinctValues.ToArray();
        }



        // ---------------------- 塔型校验（内置循环+列头样式设置） ----------------------
        /// <summary>
        /// 校验整列塔型数据（"1"/"2"为有效）
        /// 无效单元格标红，列内有无效数据列头标红，全有效列头标浅绿色
        /// </summary>
        /// <param name="dataGridView">目标DataGridView</param>
        /// <param name="cellIndex">需要校验的列索引</param>
        public static bool ValidateTowerTypeCell(DataGridView dataGridView, int cellIndex)
        {

            // 1. 安全校验：避免无效参数导致异常
            if (dataGridView == null || cellIndex < 0 || cellIndex >= dataGridView.Columns.Count)
                throw new ArgumentOutOfRangeException(nameof(cellIndex), "列索引无效或DataGridView未实例化");

            // 2. 标记是否存在无效数据（参照CheckColumnDataExists方法）
            bool hasInvalidData = false;
            int rowCount = dataGridView.Rows.Count;
            if (rowCount <= 0)
            {
                // 无数据时，列头标浅绿色（全有效）
                dataGridView.Columns[cellIndex].HeaderCell.Style.BackColor = Color.LightGreen;
                return hasInvalidData;
            }

            // 3. 内置行循环，校验每个单元格
            for (int i = 0; i < rowCount; i++)
            {
                // 跳过新行（允许用户添加行时，避免校验未录入数据的行）
                if (dataGridView.Rows[i].IsNewRow) continue;
                DataGridViewRow gridRow = dataGridView.Rows[i];
                object cellValue = gridRow.Cells[cellIndex].Value;
                string cellText = cellValue?.ToString() ?? string.Empty;

                // 4. 校验逻辑："1"/"2"为有效，否则为无效
                bool isValid = cellText == "1" || cellText == "2";
                if (isValid)// 有效单元格标白
                {
                    gridRow.Cells[cellIndex].Style.BackColor = Color.White; 
                }
                else// 无效单元格标红，更新无效数据标记
                {
                    gridRow.Cells[cellIndex].Style.BackColor = Color.Red;
                    hasInvalidData = true;
                }
            }
            // 5. 参照CheckColumnDataExists，设置列头背景色（核心需求）
            DataGridViewColumn targetColumn = dataGridView.Columns[cellIndex];
            targetColumn.HeaderCell.Style.BackColor = hasInvalidData ? Color.Red : Color.LightGreen;
            return hasInvalidData;
        }

        /// <summary>
        /// 校验整列非负Double数据（空白/≥0的double为有效）
        /// 无效单元格标红，列内有无效数据列头标红，全有效列头标浅绿色
        /// </summary>
        /// <param name="dataGridView">目标DataGridView</param>
        /// <param name="cellIndex">需要校验的列索引</param>
        public static bool ValidateNonNegativeDoubleCell(DataGridView dataGridView, int cellIndex)
        {
            // 1. 安全校验：避免无效参数导致异常
            if (dataGridView == null || cellIndex < 0 || cellIndex >= dataGridView.Columns.Count)
                throw new ArgumentOutOfRangeException(nameof(cellIndex), "列索引无效或DataGridView未实例化");

            // 2. 标记是否存在无效数据（参照CheckColumnDataExists方法）
            bool hasInvalidData = false;
            int rowCount = dataGridView.Rows.Count;
            if (rowCount <= 0)
            {
                // 无数据时，列头标浅绿色（全有效）
                dataGridView.Columns[cellIndex].HeaderCell.Style.BackColor = Color.LightGreen;
                return hasInvalidData;
            }

            // 3. 内置行循环，校验每个单元格
            for (int i = 0; i < rowCount; i++)
            {
                // 跳过新行（允许用户添加行时，避免校验未录入数据的行）
                if (dataGridView.Rows[i].IsNewRow) continue;

                DataGridViewRow gridRow = dataGridView.Rows[i];
                object cellValue = gridRow.Cells[cellIndex].Value;
                string cellText = cellValue?.ToString() ?? string.Empty;

                // 4. 校验逻辑：空白/非负double为有效，否则为无效
                bool isValid = string.IsNullOrWhiteSpace(cellText) || IsNonNegativeDouble(cellText);
                if (isValid)
                {
                    // 有效单元格标白
                    gridRow.Cells[cellIndex].Style.BackColor = Color.White;
                }
                else
                {
                    // 无效单元格标红，更新无效数据标记
                    gridRow.Cells[cellIndex].Style.BackColor = Color.Red;
                    hasInvalidData = true;
                }
            }

            // 5. 参照CheckColumnDataExists，设置列头背景色（核心需求）
            DataGridViewColumn targetColumn = dataGridView.Columns[cellIndex];
            targetColumn.HeaderCell.Style.BackColor = hasInvalidData ? Color.Red : Color.LightGreen;
            return hasInvalidData;
        }

        /// <summary>
        /// 这是个非常特殊的方法，专用于材料统计功能中校验第47列数据：当第6列同行数据为空/0/1 且 第47列数据≥1时，标红该单元格；

        /// 第47列有标红单元格则列头标红，全部正常则列头标浅绿色
        /// </summary>
        /// <param name="dataGridView">目标DataGridView</param>
        /// <returns>是否存在标红的单元格（true=有，false=无）</returns>
        public static bool ValidateColumn47ByColumn6(DataGridView dataGridView)
        {
            // 1. 安全校验：避免无效参数/列索引越界
            const int column6Index = 6;    // 
            const int column47Index = 47;  // 第47列
            if (dataGridView == null)
                throw new ArgumentNullException(nameof(dataGridView), "DataGridView未实例化");
            if (column6Index >= dataGridView.Columns.Count || column47Index >= dataGridView.Columns.Count)
                throw new ArgumentOutOfRangeException("列索引超出DataGridView列范围，请检查列数量");

            // 2. 标记是否存在需要标红的单元格
            bool hasInvalidCell = false;
            int rowCount = dataGridView.Rows.Count;
            if (rowCount <= 0)
            {
                // 无数据时，第47列表头标浅绿色
                dataGridView.Columns[column47Index].HeaderCell.Style.BackColor = Color.LightGreen;
                return hasInvalidCell;
            }

            // 3. 循环校验每一行数据
            for (int i = 0; i < rowCount; i++)
            {
                DataGridViewRow gridRow = dataGridView.Rows[i];
                // 跳过新行（未录入数据的空行）
                if (gridRow.IsNewRow) continue;

                // ===== 步骤1：获取第6列单元格值并判断是否为空/0/1 =====
                object col6Value = gridRow.Cells[column6Index].Value;
                string col6Text = col6Value?.ToString() ?? string.Empty;
                bool isCol6Invalid = false;

                // 判断第6列值：空白 或 转换为数字后是0/1
                if (string.IsNullOrWhiteSpace(col6Text))
                {
                    isCol6Invalid = true;
                }
                else
                {
                    if (int.TryParse(col6Text, out int col6Num))
                    {
                        isCol6Invalid = (col6Num == 0 || col6Num == 1);
                    }
                    else
                    {
                        // 非数字视为"无效"（等同于空/0/1）
                        isCol6Invalid = true;
                    }
                }

                // ===== 步骤2：获取第47列单元格值并判断是否≥1 =====
                object col47Value = gridRow.Cells[column47Index].Value;
                string col47Text = col47Value?.ToString() ?? string.Empty;
                bool isCol47GtEq1 = false;

                if (double.TryParse(col47Text, out double col47Num))
                {
                    isCol47GtEq1 = (col47Num >= 1);
                }
                // 非数字则视为不满足≥1的条件

                // ===== 步骤3：判断是否需要标红第47列单元格 =====
                if (isCol6Invalid && isCol47GtEq1)
                {
                    // 满足条件：第47列单元格标红
                    gridRow.Cells[column47Index].Style.BackColor = Color.Red;
                    hasInvalidCell = true; // 标记存在无效单元格
                }
                else
                {
                    // 不满足条件：单元格标白（恢复默认）
                    gridRow.Cells[column47Index].Style.BackColor = Color.White;
                }
            }

            // 4. 设置第47列表头背景色：有标红单元格则红，否则浅绿
            DataGridViewColumn column47 = dataGridView.Columns[column47Index];
            column47.HeaderCell.Style.BackColor = hasInvalidCell ? Color.Red : Color.LightGreen;

            // 5. 返回是否存在标红单元格（供外部判断）
            return hasInvalidCell;
        }

        public static bool ValidateNonNegativeDoubleCellWithoutBlank(DataGridView dataGridView, int cellIndex)
        {
            // 1. 安全校验：避免无效参数导致异常
            if (dataGridView == null || cellIndex < 0 || cellIndex >= dataGridView.Columns.Count)
                throw new ArgumentOutOfRangeException(nameof(cellIndex), "列索引无效或DataGridView未实例化");

            // 2. 标记是否存在无效数据（参照CheckColumnDataExists方法）
            bool hasInvalidData = false;
            int rowCount = dataGridView.Rows.Count;
            if (rowCount <= 0)
            {
                // 无数据时，列头标浅绿色（全有效）
                dataGridView.Columns[cellIndex].HeaderCell.Style.BackColor = Color.LightGreen;
                return hasInvalidData;
            }

            // 3. 内置行循环，校验每个单元格
            for (int i = 0; i < rowCount; i++)
            {
                // 跳过新行（允许用户添加行时，避免校验未录入数据的行）
                if (dataGridView.Rows[i].IsNewRow) continue;

                DataGridViewRow gridRow = dataGridView.Rows[i];
                object cellValue = gridRow.Cells[cellIndex].Value;
                string cellText = cellValue?.ToString() ?? string.Empty;

                // 4. 校验逻辑：非负double为有效，否则为无效
                bool isValid = IsNonNegativeDouble(cellText);
                if (isValid)
                {
                    // 有效单元格标白
                    gridRow.Cells[cellIndex].Style.BackColor = Color.White;
                }
                else
                {
                    // 无效单元格标红，更新无效数据标记
                    gridRow.Cells[cellIndex].Style.BackColor = Color.Red;
                    hasInvalidData = true;
                }
            }

            // 5. 参照CheckColumnDataExists，设置列头背景色（核心需求）
            DataGridViewColumn targetColumn = dataGridView.Columns[cellIndex];
            targetColumn.HeaderCell.Style.BackColor = hasInvalidData ? Color.Red : Color.LightGreen;
            return hasInvalidData;
        }
        // ---------------------- 正整数校验（内置循环+列头样式设置） ----------------------
        /// <summary>
        /// 校验整列正整数数据（空白/≥0的32位整数为有效）
        /// 无效单元格标红，列内有无效数据列头标红，全有效列头标浅绿色
        /// </summary>
        /// <param name="dataGridView">目标DataGridView</param>
        /// <param name="cellIndex">需要校验的列索引</param>
        public static bool ValidatePositiveIntegerCell(DataGridView dataGridView, int cellIndex)
        {
            // 1. 安全校验：避免无效参数导致异常
            if (dataGridView == null || cellIndex < 0 || cellIndex >= dataGridView.Columns.Count)
                throw new ArgumentOutOfRangeException(nameof(cellIndex), "列索引无效或DataGridView未实例化");

            // 2. 标记是否存在无效数据（参照CheckColumnDataExists方法）
            bool hasInvalidData = false;
            int rowCount = dataGridView.Rows.Count;
            if (rowCount <= 0)
            {
                // 无数据时，列头标浅绿色（全有效）
                dataGridView.Columns[cellIndex].HeaderCell.Style.BackColor = Color.LightGreen;
                return hasInvalidData;
            }

            // 3. 内置行循环，校验每个单元格
            for (int i = 0; i < rowCount; i++)
            {
                // 跳过新行（允许用户添加行时，避免校验未录入数据的行）
                if (dataGridView.Rows[i].IsNewRow) continue;

                DataGridViewRow gridRow = dataGridView.Rows[i];
                object cellValue = gridRow.Cells[cellIndex].Value;
                string cellText = cellValue?.ToString() ?? string.Empty;

                // 4. 校验逻辑：空白/非负整数为有效，否则为无效
                bool isValid = string.IsNullOrWhiteSpace(cellText) || IsPositiveInteger(cellText);
                if (isValid)
                {
                    // 有效单元格标白
                    gridRow.Cells[cellIndex].Style.BackColor = Color.White;
                }
                else
                {
                    // 无效单元格标红，更新无效数据标记
                    gridRow.Cells[cellIndex].Style.BackColor = Color.Red;
                    hasInvalidData = true;
                }
            }

            // 5. 参照CheckColumnDataExists，设置列头背景色（核心需求）
            DataGridViewColumn targetColumn = dataGridView.Columns[cellIndex];
            targetColumn.HeaderCell.Style.BackColor = hasInvalidData ? Color.Red : Color.LightGreen;
            return hasInvalidData;
        }
        // ---------------------- 正整数校验（内置循环+列头样式设置） ----------------------
        /// <summary>
        /// 校验整列正整数数据（≥0的32位整数为有效，空白也不行）
        /// 无效单元格标红，列内有无效数据列头标红，全有效列头标浅绿色
        /// </summary>
        /// <param name="dataGridView">目标DataGridView</param>
        /// <param name="cellIndex">需要校验的列索引</param>
        public static bool ValidatePositiveIntegerCellWithoutBlank(DataGridView dataGridView, int cellIndex)
        {
            // 1. 安全校验：避免无效参数导致异常
            if (dataGridView == null || cellIndex < 0 || cellIndex >= dataGridView.Columns.Count)
                throw new ArgumentOutOfRangeException(nameof(cellIndex), "列索引无效或DataGridView未实例化");

            // 2. 标记是否存在无效数据（参照CheckColumnDataExists方法）
            bool hasInvalidData = false;
            int rowCount = dataGridView.Rows.Count;
            if (rowCount <= 0)
            {
                // 无数据时，列头标浅绿色（全有效）
                dataGridView.Columns[cellIndex].HeaderCell.Style.BackColor = Color.LightGreen;
                return hasInvalidData;
            }

            // 3. 内置行循环，校验每个单元格
            for (int i = 0; i < rowCount; i++)
            {
                // 跳过新行（允许用户添加行时，避免校验未录入数据的行）
                if (dataGridView.Rows[i].IsNewRow) continue;

                DataGridViewRow gridRow = dataGridView.Rows[i];
                object cellValue = gridRow.Cells[cellIndex].Value;
                string cellText = cellValue?.ToString() ?? string.Empty;

                // 4. 校验逻辑：非负整数为有效，否则为无效
                bool isValid = IsPositiveInteger(cellText);
                if (isValid)
                {
                    // 有效单元格标白
                    gridRow.Cells[cellIndex].Style.BackColor = Color.White;
                }
                else
                {
                    // 无效单元格标红，更新无效数据标记
                    gridRow.Cells[cellIndex].Style.BackColor = Color.Red;
                    hasInvalidData = true;
                }
            }

            // 5. 参照CheckColumnDataExists，设置列头背景色（核心需求）
            DataGridViewColumn targetColumn = dataGridView.Columns[cellIndex];
            targetColumn.HeaderCell.Style.BackColor = hasInvalidData ? Color.Red : Color.LightGreen;
            return hasInvalidData;
        }
        /// <summary>
        /// 判断字符串是否为大于等于0的double型数（非负双精度浮点数）
        /// </summary>
        /// <param name="value">需要判断的字符串</param>
        /// <returns>是大于等于0的double返回true，否则返回false</returns>
        public static bool IsNonNegativeDouble(string value)
        {
            return double.TryParse(value, out double result) && result >= 0;
        }

        /// <summary>
        /// 判断字符串是否为0或正整数（32位，范围：0 ~ 2147483647）
        /// </summary>
        /// <param name="value">需要判断的字符串</param>
        /// <returns>是非负整数返回true，否则返回false</returns>
        public static bool IsPositiveInteger(string value)
        {
            return int.TryParse(value, out int result) && result >= 0;
        }

        #region 通用删除行方法（核心封装，仅操作界面，不操作数据库）
        /// <summary>
        /// 通用方法：删除DataGridView中选中的行，仅修改界面显示，不操作数据库
        /// </summary>
        /// <param name="dgv">需要执行删除操作的DataGridView控件</param>
        /// <returns>删除操作是否执行成功</returns>
        public static bool DeleteSelectedRowsFromDGV(DataGridView dgv)
        {
            // 空值校验：传入的DataGridView为null，直接返回失败
            if (dgv == null)
            {
                MessageBox.Show("DataGridView控件实例不能为空！", "参数错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }

            // 校验是否选中行
            if (dgv.SelectedRows.Count == 0)
            {
                MessageBox.Show("请先选中要删除的行！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }

            // 删除确认弹窗
            DialogResult confirmResult = MessageBox.Show(
                "确定要删除选中的行吗？仅删除界面显示数据，不会修改数据库！",
                "删除确认",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning);

            if (confirmResult != DialogResult.Yes)
            {
                return false;
            }

            try
            {
                // 倒序遍历删除，避免删除行后索引错乱
                for (int i = dgv.SelectedRows.Count - 1; i >= 0; i--)
                {
                    DataGridViewRow selectedRow = dgv.SelectedRows[i];
                    // 跳过控件自带的空白新行，防止异常
                    if (selectedRow.IsNewRow) continue;

                    // 区分两种场景：绑定数据源 / 手动添加行
                    if (selectedRow.DataBoundItem != null)
                    {
                        // 场景1：DataGridView绑定了DataTable/List等数据源，从数据源删除
                        if (selectedRow.DataBoundItem is DataRowView drv)
                        {
                            drv.Row.Delete(); // 标记行删除，配合DataTable.AcceptChanges()生效
                        }
                    }
                    else
                    {
                        // 场景2：手动添加的行，直接移除控件行
                        dgv.Rows.Remove(selectedRow);
                    }
                }

                MessageBox.Show("选中行已成功删除（仅界面数据）！", "操作成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"删除行失败：{ex.Message}", "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }
        #endregion


        /// <summary>
        /// 
        /// </summary>
        /// <param name="dgv">DataGridView</param>
        /// <param name="columnTooltips"></param>
        /// <param name="customToolTip"></param>
        public static void BindColumnTooltips(DataGridView dgv, List<string> columnTooltips, ToolTip customToolTip = null)
    {
        // 验证参数合法性
        if (dgv == null)
            throw new ArgumentNullException(nameof(dgv), "DataGridView 控件不能为空");
        if (columnTooltips == null)
            throw new ArgumentNullException(nameof(columnTooltips), "提示文本列表不能为空");

        // 选择使用自定义 ToolTip 或默认全局实例
        ToolTip toolTip = customToolTip ?? _defaultToolTip;

        // 绑定鼠标进入单元格事件
        dgv.CellMouseEnter += (sender, e) =>
        {
            // 排除：标题行（e.RowIndex = -1）、无效列（e.ColumnIndex < 0）、列索引超出提示列表范围
            if (e.RowIndex < 0 || e.ColumnIndex < 0 || e.ColumnIndex >= columnTooltips.Count)
            {
                toolTip.Hide((IWin32Window)dgv.FindForm() ?? dgv); // 隐藏已有提示
                return;
            }

            // 直接从列表中获取当前列的提示文本（核心：索引对应）
            string tipText = columnTooltips[e.ColumnIndex]?.Trim() ?? "";

            // 只有提示文本非空时才显示
            if (!string.IsNullOrEmpty(tipText))
            {
                // 获取鼠标在窗体上的坐标（避免提示超出窗体）
                Point mouseScreenPos = Cursor.Position;
                Form parentForm = dgv.FindForm();
                Point mouseFormPos = parentForm != null
                    ? parentForm.PointToClient(mouseScreenPos)
                    : dgv.PointToClient(mouseScreenPos);

                // 在鼠标右下方10px处显示提示（显示3秒）
                toolTip.Show(tipText, parentForm ?? (IWin32Window)dgv, // 统一类型为IWin32Window
                    mouseFormPos.X + 10,
                    mouseFormPos.Y + 10,
                    3000);// 显示时长（毫秒）
            }
            else
            {
                toolTip.Hide((IWin32Window)dgv.FindForm() ?? dgv); // 提示文本为空时隐藏
            }
        };

        // 绑定鼠标离开单元格事件（优化体验：离开后立即隐藏提示）
        dgv.CellMouseLeave += (sender, e) =>
        {
            toolTip.Hide((IWin32Window)dgv.FindForm() ?? dgv);
        };

        // 绑定单元格失去焦点事件（防止切换单元格后提示残留）
        dgv.CellLeave += (sender, e) =>
        {
            toolTip.Hide((IWin32Window)dgv.FindForm() ?? dgv);
        };
        }
        private static readonly ToolTip _defaultToolTip = new ToolTip
        {
            AutoPopDelay = 5000,  // 默认显示5秒
            InitialDelay = 500,   // 鼠标悬停500毫秒后显示
            ReshowDelay = 200     // 重复显示延迟
        };

    }
}

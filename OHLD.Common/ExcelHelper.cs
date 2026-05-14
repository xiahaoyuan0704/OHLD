using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Text;
using NPOI.HSSF.UserModel;
using NPOI.SS.Formula.Eval;
using NPOI.SS.UserModel;
using System.Linq;
using NPOI.SS.Util;
using System.Text.RegularExpressions;
using NPOI.XSSF.UserModel;
using Excel = Microsoft.Office.Interop.Excel;
using System.Windows.Forms;
using System.Runtime.InteropServices;
using System.Drawing;
using System.Threading.Tasks;

namespace OHLD.Common
{
    public class ExcelHelper
    {
        public static Form _waitForm;

        /// <summary>
        /// List<object[]> 转 object[,] 二维数组（用于Excel批量写入）
        /// </summary>
        public static object[,] To2DArray(List<object[]> list)
        {
            if (list == null || list.Count == 0) return null;

            int rows = list.Count;
            int cols = list[0].Length;
            object[,] arr = new object[rows, cols];

            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    arr[i, j] = list[i][j];
                }
            }
            return arr;
        }

        // 封装Excel单元格赋值+自动释放COM对象的方法
        public static void SetCellValue(Excel.Worksheet worksheet, int row, int col, object value)

        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Cells[row, col];
                range.Value = value;
            }
            finally
            {
                ReleaseObject(range); // 调用你已有的释放方法
            }
        }

        // 补充：设置自动换行+自动释放COM对象的方法
        public static void SetWrapText(Excel.Worksheet worksheet, string rangeStr, bool wrapText)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Range[rangeStr] as Excel.Range;
                range.WrapText = wrapText;
            }
            finally
            {
                if (range != null) ReleaseObject(range);
            }
        }

        // 封装Excel区域赋值二维数组+自动释放COM对象的方法（批量赋值用）
        public static void SetRangeValue(Excel.Worksheet worksheet, int startRow, int startCol, int rows, int cols, object value)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Cells[startRow, startCol].Resize(rows, cols);
                range.Value = value;
            }
            finally
            {
                ReleaseObject(range);
            }
        }
        /// <summary>
        /// 获取Excel单元格值+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="startRow"></param>
        /// <param name="startCol"></param>
        /// <param name="rows"></param>
        /// <param name="cols"></param>
        /// <returns></returns>
        public static object GetRangeValue(Excel.Worksheet worksheet, int startRow, int startCol, int rows, int cols)
        {
            Excel.Range range = null;
            object value = null;
            try
            {
                range = worksheet.Cells[startRow, startCol].Resize(rows, cols);
                value = range.Value;
            }
            finally
            {
                ReleaseObject(range);
            }
            return value;
        }
        /// <summary>
        /// 获取Excel单个单元格值+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="row"></param>
        /// <param name="col"></param>
        /// <returns></returns>
        public static object GetCellValue(Excel.Worksheet worksheet, int row, int col)
        {
            // 复用 GetRangeValue，取 1 行 1 列的区域就是单个单元格
            return GetRangeValue(worksheet, row, col, 1, 1);
        }

        /// <summary>
        /// 给Excel指定范围的单元格设置背景色（兼容固定范围/动态范围）+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet">目标工作表</param>
        /// <param name="rangeStr">范围字符串（如"A1:AY1"、"I2:I100"）</param>
        /// <param name="color">背景色</param>
        public static void SetRangeBackColor(Excel.Worksheet worksheet, string rangeStr, Color color)
        {
            Excel.Range range = null;
            try
            {
                // 根据范围字符串获取Range对象
                range = worksheet.Range[rangeStr] as Excel.Range;
                // 设置背景色（和你原有逻辑一致）
                range.Interior.Color = ColorTranslator.ToOle(color);
            }
            finally
            {
                // 确保Range对象释放，避免COM泄漏
                if (range != null) ReleaseObject(range);
            }
        }
        /// <summary>
        /// 设置Excel单元格底色颜色+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="row"></param>
        /// <param name="col"></param>
        /// <param name="color"></param>
        public static void SetCellBackColor(Excel.Worksheet worksheet, int row, int col, Color color)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Cells[row, col];
                range.Interior.Color = ColorTranslator.ToOle(color);
            }
            finally
            {
                ReleaseObject(range);
            }
        }
        /// <summary>
        /// 给Excel指定范围的单元格设置背景色（兼容固定范围/动态范围）+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet">目标工作表</param>
        /// <param name="rangeStr">范围字符串（如"A1:AY1"、"I2:I100"）</param>
        /// <param name="color">背景色</param>
        public static void SetRangeFontColor(Excel.Worksheet worksheet, string rangeStr, Color color)
        {
            Excel.Range range = null;
            try
            {
                // 根据范围字符串获取Range对象
                range = worksheet.Range[rangeStr];
                // 设置背景色（和你原有逻辑一致）
                range.Font.Color = ColorTranslator.ToOle(color);
            }
            finally
            {
                // 确保Range对象释放，避免COM泄漏
                if (range != null) ReleaseObject(range);
            }
        }
        /// <summary>
        /// 设置Excel单元格字体颜色+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="row"></param>
        /// <param name="col"></param>
        /// <param name="color"></param>
        public static void SetCellFontColor(Excel.Worksheet worksheet, int row, int col, Color color)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Cells[row, col];
                range.Font.Color = ColorTranslator.ToOle(color);
            }
            finally
            {
                ReleaseObject(range);
            }
        }
        /// <summary>
        /// 设置Excel列宽+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="columnRange"></param>
        /// <param name="width"></param>
        public static void SetColumnWidth(Excel.Worksheet worksheet, string columnRange, double width)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Range[columnRange] as Excel.Range;
                range.ColumnWidth = width;
            }
            finally
            {
                if (range != null) ExcelHelper.ReleaseObject(range);
            }
        }
        /// <summary>
        /// 设置Excel行高+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="rowRange"></param>
        /// <param name="height"></param>
        public static void SetRowHeight(Excel.Worksheet worksheet, string rowRange, double height)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Range[rowRange] as Excel.Range;
                range.RowHeight = height;
            }
            finally
            {
                if (range != null) ExcelHelper.ReleaseObject(range);
            }
        }

        /// <summary>
        /// 合并单元格+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="startRow"></param>
        /// <param name="startCol"></param>
        /// <param name="rows"></param>
        /// <param name="cols"></param>
        public static void MergeCells(Excel.Worksheet worksheet, int startRow, int startCol, int rows, int cols)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Cells[startRow, startCol].Resize(rows, cols) as Excel.Range;
                range.Merge(Type.Missing);
            }
            finally
            {
                if (range != null) ExcelHelper.ReleaseObject(range);
            }
        }

        /// <summary>
        /// 极简版：删除Excel工作表指定行，自动释放COM资源（和示例代码风格一致）
        /// </summary>
        /// <param name="worksheet">目标工作表对象</param>
        /// <param name="rowRange">要删除的行范围（如"347:348"）</param>
        public static void DeleteRows(Excel.Worksheet worksheet, string rowRange)
        {
            Excel.Range rowRangeObj = null; // 声明行范围对象，用于后续释放
            try
            {
                // 核心操作：获取行范围并删除（删除后下方行上移）
                rowRangeObj = worksheet.Rows[rowRange] as Excel.Range;
                rowRangeObj.Delete(Excel.XlDeleteShiftDirection.xlShiftUp);
            }
            finally
            {
                // 无论是否出错，都释放行范围的COM对象（和示例的finally逻辑一致）
                if (rowRangeObj != null) ReleaseObject(rowRangeObj);
            }
        }
        /// <summary>
        /// 删除excel的列（带COM对象安全释放）
        /// </summary>
        /// <param name="sheet">Excel工作表对象</param>
        /// <param name="startCol">起始列（数字索引，从1开始）</param>
        /// <param name="endCol">结束列（数字索引，从1开始）</param>
        public static void DeleteColumnRange(Excel.Worksheet sheet, int startCol, int endCol)
        {
            // 定义列Range对象，用于后续释放
            Excel.Range colRange = null;
            try
            {
                // 从右向左删除避免索引变化
                for (int i = endCol; i >= startCol; i--)
                {
                    // 每次获取列对象时先释放上一次的引用
                    if (colRange != null)
                    {
                        ExcelHelper.ReleaseObject(colRange);
                        colRange = null;
                    }

                    // 获取当前要删除的列Range
                    colRange = sheet.Columns[i];
                    // 执行删除操作
                    colRange.Delete();
                }
            }
            catch (Exception ex)
            {
                // 捕获删除过程中的异常，避免COM对象泄漏
                throw new Exception($"删除Excel列失败（列范围：{startCol}-{endCol}）：{ex.Message}", ex);
            }
            finally
            {
                // 最终释放列Range对象（关键：即使出错也会执行）
                if (colRange != null)
                {
                    ExcelHelper.ReleaseObject(colRange);
                    colRange = null;
                }
            }
        }
        /// <summary>
        /// 设置Excel边框粗细+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="rangeStr"></param>
        /// <param name="borderIndex"></param>
        /// <param name="weight"></param>
        public static void SetRangeBorderWeight(Excel.Worksheet worksheet, string rangeStr, Excel.XlBordersIndex borderIndex, Excel.XlBorderWeight weight)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Range[rangeStr] as Excel.Range;
                range.Borders[borderIndex].Weight = weight;
            }
            finally
            {
                if (range != null) ExcelHelper.ReleaseObject(range);
            }
        }

        /// <summary>
        /// 设置Excel单元格字体大小+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="startRow"></param>
        /// <param name="startCol"></param>
        /// <param name="rows"></param>
        /// <param name="cols"></param>
        /// <param name="size"></param>
        public static void SetRangeFontSize(Excel.Worksheet worksheet, int startRow, int startCol, int rows, int cols, int size)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Cells[startRow, startCol].Resize(rows, cols) as Excel.Range;
                range.Font.Size = size;
            }
            finally
            {
                if (range != null) ExcelHelper.ReleaseObject(range);
            }
        }
        /// <summary>
        /// 设置Excel水平居中+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="rangeStr"></param>
        /// <param name="alignment"></param>
        public static void SetHorizontalAlignment(Excel.Worksheet worksheet, string rangeStr, Excel.XlHAlign alignment)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Range[rangeStr] as Excel.Range;
                range.HorizontalAlignment = alignment;
            }
            finally
            {
                if (range != null) ExcelHelper.ReleaseObject(range);
            }
        }
        // 补充：设置垂直对齐方式
        public static void SetVerticalAlignment(Excel.Worksheet worksheet, string rangeStr, Excel.XlVAlign alignment)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Range[rangeStr] as Excel.Range;
                range.VerticalAlignment = alignment;
            }
            finally
            {
                if (range != null) ReleaseObject(range);
            }
        }
        /// <summary>
        /// 设置Excel边框+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="rangeStr"></param>
        /// <param name="lineStyle"></param>
        public static void SetBordersLine(Excel.Worksheet worksheet, string rangeStr, Excel.XlLineStyle lineStyle)
        {
            Excel.Range range = null;
            try
            {
                range = worksheet.Range[rangeStr] as Excel.Range;
                range.Borders.LineStyle = lineStyle;
            }
            finally
            {
                if (range != null) ExcelHelper.ReleaseObject(range);
            }
        }
        /// <summary>
        /// 从第a行第b列开始，向下x行，向右y列加边框
        /// </summary>
        /// <param name="a">起始行</param>
        /// <param name="b">起始列</param>
        /// <param name="x">向下行数</param>
        /// <param name="y">向右列数</param>
        public static void SetRangeBordersLine(Excel.Worksheet worksheet, int a, int b, int x, int y, Excel.XlLineStyle lineStyle)
        {
            Excel.Range range = null;
            try
            {
                // 直接计算结束位置
                int endRow = a + x - 1;
                int endCol = b + y - 1;

                // 【核心简化】直接用数字行列获取区域，不用转字母！
                range = worksheet.Range[
                    worksheet.Cells[a, b],
                    worksheet.Cells[endRow, endCol]
                ];

                // 设置边框
                range.Borders.LineStyle = lineStyle;
            }
            finally
            {
                if (range != null) ExcelHelper.ReleaseObject(range);
            }
        }
        /// <summary>
        /// 设置 cells 的小数位数+自动释放COM对象的方法
        /// </summary>
        /// <param name="worksheet"></param>
        /// <param name="row"></param>
        /// <param name="column"></param>
        /// <param name="operation"></param>
        public static void SetCellNumberFormat(Excel.Worksheet worksheet, int row, int column, string format)
        {
            Excel.Range tempRange = null;
            try
            {
                tempRange = worksheet.Cells[row, column];
                tempRange.NumberFormat = format;
            }
            finally
            {
                ReleaseObject(tempRange);
            }
        }
        /// <summary>
        /// 为单元格区域设置数字格式（复用SetCellNumberFormat的模板，支持Resize区域）
        /// </summary>
        /// <param name="worksheet">目标工作表</param>
        /// <param name="startRow">起始行号</param>
        /// <param name="startColumn">起始列号</param>
        /// <param name="rowCount">区域行数（如Resize(1,11)的1）</param>
        /// <param name="columnCount">区域列数（如Resize(1,11)的11）</param>
        /// <param name="format">数字格式（如"0.00"）</param>
        public static void SetRangeNumberFormat(Excel.Worksheet worksheet, int startRow, int startColumn, int rowCount, int columnCount, string format)
        {
            Excel.Range tempRange = null;
            try
            {
                // 等效于：worksheet.Cells[startRow, startColumn].Resize(rowCount, columnCount)
                tempRange = worksheet.Cells[startRow, startColumn].Resize[rowCount, columnCount];
                tempRange.NumberFormat = format;
            }
            finally
            {
                // 释放COM对象，和你的SetCellNumberFormat方法一致
                ReleaseObject(tempRange);
            }
        }
        /// <summary>
        /// 给Excel指定范围的单元格添加下拉选项（数据验证）+自动释放COM对象
        /// </summary>
        /// <param name="worksheet">目标工作表</param>
        /// <param name="rangeStr">单元格范围字符串（如"B2:B100"、"J2:J50"）</param>
        /// <param name="dropDownItems">下拉选项列表（如new List<string>{"1","2"}、new List<string>{"是","否"}）</param>
        /// <param name="alertStyle">验证提示样式（默认：停止提示）</param>
        public static void SetRangeValidation(Excel.Worksheet worksheet, string rangeStr, List<string> dropDownItems, Excel.XlDVAlertStyle alertStyle = Excel.XlDVAlertStyle.xlValidAlertStop)
        {
            Excel.Range range = null;
            try
            {
                // 1. 获取目标单元格范围
                range = worksheet.Range[rangeStr] as Excel.Range;
                if (range == null)
                {
                    throw new ArgumentNullException(nameof(range), $"无法找到指定的单元格范围：{rangeStr}");
                }

                // 2. 先清除原有数据验证（避免冲突）
                range.Validation.Delete();

                // 3. 拼接下拉选项（转为逗号分隔的字符串）
                string validationFormula = string.Join(",", dropDownItems);

                // 4. 添加下拉列表验证
                range.Validation.Add(
                    Type: Excel.XlDVType.xlValidateList,       // 验证类型：列表
                    AlertStyle: alertStyle,                    // 提示样式
                    Operator: Excel.XlFormatConditionOperator.xlBetween, // 运算符（列表验证固定用xlBetween）
                    Formula1: validationFormula                // 下拉选项内容
                );

                // 可选：设置输入提示
                range.Validation.IgnoreBlank = true;          // 允许空值
                range.Validation.InCellDropdown = true;       // 显示下拉箭头
            }
            catch (Exception ex)
            {
                throw new Exception($"给范围{rangeStr}添加下拉选项失败：{ex.Message}", ex);
            }
            finally
            {
                // 确保COM对象释放
                if (range != null)
                {
                    ReleaseObject(range);
                }
            }
        }

        // 重载版本：支持行+列的方式指定单个单元格（方便单独给某个单元格加下拉）
        /// <summary>
        /// 给单个Excel单元格添加下拉选项（数据验证）+自动释放COM对象
        /// </summary>
        /// <param name="worksheet">目标工作表</param>
        /// <param name="row">行号（从1开始）</param>
        /// <param name="col">列号（从1开始）</param>
        /// <param name="dropDownItems">下拉选项列表</param>
        /// <param name="alertStyle">验证提示样式</param>
        public static void SetCellValidation(Excel.Worksheet worksheet, int row, int col, List<string> dropDownItems, Excel.XlDVAlertStyle alertStyle = Excel.XlDVAlertStyle.xlValidAlertStop)
        {
            
            Excel.Range range = null;
            try
            {
                range = worksheet.Cells[row, col] as Excel.Range;
                if (range == null)
                {
                    throw new ArgumentNullException(nameof(range), $"无法找到单元格：行{row}，列{col}");
                }

                range.Validation.Delete();
                string validationFormula = string.Join(",", dropDownItems);
                range.Validation.Add(
                    Type: Excel.XlDVType.xlValidateList,
                    AlertStyle: alertStyle,
                    Operator: Excel.XlFormatConditionOperator.xlBetween,
                    Formula1: validationFormula
                );

                range.Validation.IgnoreBlank = true;
                range.Validation.InCellDropdown = true;
            }
            catch (Exception ex)
            {
                throw new Exception($"给单元格({row},{col})添加下拉选项失败：{ex.Message}", ex);
            }
            finally
            {
                if (range != null)
                {
                    ReleaseObject(range);
                }
            }
        }



        // ========== 新增：创建等待提示框的方法 ==========
        private static void ShowWaitForm()
        {
            // 创建提示框Form
            _waitForm = new Form
            {
                Text = "处理中",
                Size = new Size(300, 100),
                StartPosition = FormStartPosition.CenterScreen,
                FormBorderStyle = FormBorderStyle.FixedSingle, // 固定大小，不可调整
                MaximizeBox = false,
                MinimizeBox = false,
                ControlBox = false, // 隐藏关闭按钮，防止用户手动关闭
                TopMost = true // 置顶显示
            };

            // 添加提示标签
            Label lblWait = new Label
            {
                Text = "处理中，请稍等……",
                Font = new Font("微软雅黑", 12, FontStyle.Regular),
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleCenter
            };
            _waitForm.Controls.Add(lblWait);

            // 异步显示提示框（不阻塞主线程）
            Task.Run(() =>
            {
                if (_waitForm != null && !_waitForm.IsDisposed)
                {
                    _waitForm.ShowDialog();
                }
            });
        }

        // ========== 新增：关闭等待提示框的方法 ==========
        private static void CloseWaitForm()
        {
            if (_waitForm != null && !_waitForm.IsDisposed)
            {
                _waitForm.Invoke(new Action(() =>
                {
                    _waitForm.Close();
                    _waitForm.Dispose();
                }));
                _waitForm = null;
            }
        }

        #region 从DataTable导出到excel文件中，支持xls和xlsx格式
        #region 导出为xls文件内部方法
        /// <summary>
        /// 从datatable 中导出到excel
        /// </summary>
        /// <param name="strFileName">excel文件名</param>
        /// <param name="dtSource">datatabe源数据</param>
        /// <param name="strHeaderText">表名</param>
        /// <param name="dir">存储datatable列名和Excel列名中英文之间的对应关系</param>
        /// <param name="sheetnum">sheet的编号</param>
        /// <returns></returns>
        static MemoryStream ExportDT(String strFileName, DataTable dtSource, string strHeaderText, Dictionary<string, string> dir, int sheetnum)
        {
            //创建工作簿和sheet
            IWorkbook workbook = new HSSFWorkbook();
            using (Stream writefile = new FileStream(strFileName, FileMode.OpenOrCreate, FileAccess.Read))
            {
                if (writefile.Length > 0 && sheetnum > 0)
                {
                    workbook = WorkbookFactory.Create(writefile);
                }
            }

            ISheet sheet = null;
            ICellStyle dateStyle = workbook.CreateCellStyle();
            IDataFormat format = workbook.CreateDataFormat();
            dateStyle.DataFormat = format.GetFormat("yyyy-mm-dd");
            int[] arrColWidth = new int[dtSource.Columns.Count];
            foreach (DataColumn item in dtSource.Columns)
            {
                arrColWidth[item.Ordinal] = Encoding.GetEncoding(936).GetBytes(item.ColumnName.ToString()).Length;
            }
            for (int i = 0; i < dtSource.Rows.Count; i++)
            {
                for (int j = 0; j < dtSource.Columns.Count; j++)
                {
                    int intTemp = Encoding.GetEncoding(936).GetBytes(dtSource.Rows[i][j].ToString()).Length;
                    if (intTemp > arrColWidth[j])
                    {
                        arrColWidth[j] = intTemp;
                    }
                }
            }
            int rowIndex = 0;
            foreach (DataRow row in dtSource.Rows)
            {
                #region 新建表，填充表头，填充列头，样式
                if (rowIndex == 0)
                {
                    string sheetName = strHeaderText + (sheetnum == 0 ? "" : sheetnum.ToString());
                    if (workbook.GetSheetIndex(sheetName) >= 0)
                    {
                        workbook.RemoveSheetAt(workbook.GetSheetIndex(sheetName));
                    }
                    sheet = workbook.CreateSheet(sheetName);
                    #region 表头及样式
                    {
                        sheet.AddMergedRegion(new CellRangeAddress(0, 0, 0, dtSource.Columns.Count - 1));
                        IRow headerRow = sheet.CreateRow(0);
                        headerRow.HeightInPoints = 25;
                        headerRow.CreateCell(0).SetCellValue(strHeaderText);
                        ICellStyle headStyle = workbook.CreateCellStyle();
                        headStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;
                        IFont font = workbook.CreateFont();
                        font.FontHeightInPoints = 20;
                        font.Boldweight = 700;
                        headStyle.SetFont(font);
                        headerRow.GetCell(0).CellStyle = headStyle;

                        rowIndex = 1;
                    }
                    #endregion

                    #region 列头及样式

                    if (rowIndex == 1)
                    {
                        IRow headerRow = sheet.CreateRow(1);//第二行设置列名
                        ICellStyle headStyle = workbook.CreateCellStyle();
                        headStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;
                        IFont font = workbook.CreateFont();
                        font.FontHeightInPoints = 10;
                        font.Boldweight = 700;
                        headStyle.SetFont(font);
                        //写入列标题
                        foreach (DataColumn column in dtSource.Columns)
                        {
                            headerRow.CreateCell(column.Ordinal).SetCellValue(dir[column.ColumnName]);
                            headerRow.GetCell(column.Ordinal).CellStyle = headStyle;
                            //设置列宽
                            sheet.SetColumnWidth(column.Ordinal, (arrColWidth[column.Ordinal] + 1) * 256 * 2);
                        }
                        rowIndex = 2;
                    }
                    #endregion
                }
                #endregion

                #region 填充内容

                IRow dataRow = sheet.CreateRow(rowIndex);
                foreach (DataColumn column in dtSource.Columns)
                {
                    ICell newCell = dataRow.CreateCell(column.Ordinal);
                    string drValue = row[column].ToString();
                    switch (column.DataType.ToString())
                    {
                        case "System.String": //字符串类型
                            double result;
                            if (isNumeric(drValue, out result))
                            {
                                //数字字符串
                                double.TryParse(drValue, out result);
                                newCell.SetCellValue(result);
                                break;
                            }
                            else
                            {
                                newCell.SetCellValue(drValue);
                                break;
                            }

                        case "System.DateTime": //日期类型
                            DateTime dateV;
                            DateTime.TryParse(drValue, out dateV);
                            newCell.SetCellValue(dateV);

                            newCell.CellStyle = dateStyle; //格式化显示
                            break;
                        case "System.Boolean": //布尔型
                            bool boolV = false;
                            bool.TryParse(drValue, out boolV);
                            newCell.SetCellValue(boolV);
                            break;
                        case "System.Int16": //整型
                        case "System.Int32":
                        case "System.Int64":
                        case "System.Byte":
                            int intV = 0;
                            int.TryParse(drValue, out intV);
                            newCell.SetCellValue(intV);
                            break;
                        case "System.Decimal": //浮点型
                        case "System.Double":
                            double doubV = 0;
                            double.TryParse(drValue, out doubV);
                            newCell.SetCellValue(doubV);
                            break;
                        case "System.DBNull": //空值处理
                            newCell.SetCellValue("");
                            break;
                        default:
                            newCell.SetCellValue(drValue.ToString());
                            break;
                    }

                }
                #endregion
                rowIndex++;
            }

            using (MemoryStream ms = new MemoryStream())
            {
                workbook.Write(ms);
                ms.Flush();
                ms.Position = 0;
                return ms;
            }

        }
        #endregion

        #region 导出为xlsx文件内部方法
        /// <summary>
        /// 从datatable 中导出到excel
        /// </summary>
        /// <param name="dtSource">datatable数据源</param>
        /// <param name="strHeaderText">表名</param>
        /// <param name="fs">文件流</param>
        /// <param name="readfs">内存流</param>
        /// <param name="sheetnum">sheet索引</param>
        static void ExportDTI(DataTable dtSource, string strHeaderText, FileStream fs, MemoryStream readfs, Dictionary<string, string> dir, int sheetnum)
        {

            IWorkbook workbook = new XSSFWorkbook();
            if (readfs.Length > 0 && sheetnum > 0)
            {
                workbook = WorkbookFactory.Create(readfs);
            }
            ISheet sheet = null;
            ICellStyle dateStyle = workbook.CreateCellStyle();
            IDataFormat format = workbook.CreateDataFormat();
            dateStyle.DataFormat = format.GetFormat("yyyy-mm-dd");

            //取得列宽
            int[] arrColWidth = new int[dtSource.Columns.Count];
            foreach (DataColumn item in dtSource.Columns)
            {
                arrColWidth[item.Ordinal] = Encoding.GetEncoding(936).GetBytes(item.ColumnName.ToString()).Length;
            }
            for (int i = 0; i < dtSource.Rows.Count; i++)
            {
                for (int j = 0; j < dtSource.Columns.Count; j++)
                {
                    int intTemp = Encoding.GetEncoding(936).GetBytes(dtSource.Rows[i][j].ToString()).Length;
                    if (intTemp > arrColWidth[j])
                    {
                        arrColWidth[j] = intTemp;
                    }
                }
            }
            int rowIndex = 0;

            foreach (DataRow row in dtSource.Rows)
            {
                #region 新建表，填充表头，填充列头，样式

                if (rowIndex == 0)
                {
                    #region 表头及样式
                    {
                        string sheetName = strHeaderText + (sheetnum == 0 ? "" : sheetnum.ToString());
                        if (workbook.GetSheetIndex(sheetName) >= 0)
                        {
                            workbook.RemoveSheetAt(workbook.GetSheetIndex(sheetName));
                        }
                        sheet = workbook.CreateSheet(sheetName);
                        sheet.AddMergedRegion(new CellRangeAddress(0, 0, 0, dtSource.Columns.Count - 1));
                        IRow headerRow = sheet.CreateRow(0);
                        headerRow.HeightInPoints = 25;
                        headerRow.CreateCell(0).SetCellValue(strHeaderText);

                        ICellStyle headStyle = workbook.CreateCellStyle();
                        headStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;
                        IFont font = workbook.CreateFont();
                        font.FontHeightInPoints = 20;
                        font.Boldweight = 700;
                        headStyle.SetFont(font);
                        headerRow.GetCell(0).CellStyle = headStyle;
                    }
                    #endregion

                    #region 列头及样式
                    {
                        IRow headerRow = sheet.CreateRow(1);
                        ICellStyle headStyle = workbook.CreateCellStyle();
                        headStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;
                        IFont font = workbook.CreateFont();
                        font.FontHeightInPoints = 10;
                        font.Boldweight = 700;
                        headStyle.SetFont(font);


                        foreach (DataColumn column in dtSource.Columns)
                        {
                            headerRow.CreateCell(column.Ordinal).SetCellValue(dir[column.ColumnName]);
                            headerRow.GetCell(column.Ordinal).CellStyle = headStyle;
                            //设置列宽
                            sheet.SetColumnWidth(column.Ordinal, (arrColWidth[column.Ordinal] + 1) * 256 * 2);
                        }
                    }

                    #endregion

                    rowIndex = 2;
                }
                #endregion

                #region 填充内容
                IRow dataRow = sheet.CreateRow(rowIndex);
                foreach (DataColumn column in dtSource.Columns)
                {
                    ICell newCell = dataRow.CreateCell(column.Ordinal);
                    string drValue = row[column].ToString();
                    switch (column.DataType.ToString())
                    {
                        case "System.String": //字符串类型
                            double result;
                            if (isNumeric(drValue, out result))
                            {

                                double.TryParse(drValue, out result);
                                newCell.SetCellValue(result);
                                break;
                            }
                            else
                            {
                                newCell.SetCellValue(drValue);
                                break;
                            }
                        case "System.DateTime": //日期类型
                            DateTime dateV;
                            DateTime.TryParse(drValue, out dateV);
                            newCell.SetCellValue(dateV);

                            newCell.CellStyle = dateStyle; //格式化显示
                            break;
                        case "System.Boolean": //布尔型
                            bool boolV = false;
                            bool.TryParse(drValue, out boolV);
                            newCell.SetCellValue(boolV);
                            break;
                        case "System.Int16": //整型
                        case "System.Int32":
                        case "System.Int64":
                        case "System.Byte":
                            int intV = 0;
                            int.TryParse(drValue, out intV);
                            newCell.SetCellValue(intV);
                            break;
                        case "System.Decimal": //浮点型
                        case "System.Double":
                            double doubV = 0;
                            double.TryParse(drValue, out doubV);
                            newCell.SetCellValue(doubV);
                            break;
                        case "System.DBNull": //空值处理
                            newCell.SetCellValue("");
                            break;
                        default:
                            newCell.SetCellValue(drValue.ToString());
                            break;
                    }
                }
                #endregion
                rowIndex++;
            }
            workbook.Write(fs);
            fs.Close();
        }
        #endregion

        #region 导出excel表格
        /// <summary>
        ///  DataTable导出到Excel文件，xls文件
        /// </summary>
        /// <param name="dtSource">数据源</param>
        /// <param name="strHeaderText">表名</param>
        /// <param name="strFileName">excel文件名</param>
        /// <param name="dir">datatable和excel列名对应字典</param>
        /// <param name="sheetRow">每个sheet存放的行数</param>
        public static void ExportDTtoExcel(DataTable dtSource, string strHeaderText, string strFileName, Dictionary<string, string> dir, bool isNew, int sheetRow = 50000)
        {
            int currentSheetCount = GetSheetNumber(strFileName);//现有的页数sheetnum
            if (sheetRow <= 0)
            {
                sheetRow = dtSource.Rows.Count;
            }
            string[] temp = strFileName.Split('.');
            string fileExtens = temp[temp.Length - 1];
            int sheetCount = (int)Math.Ceiling((double)dtSource.Rows.Count / sheetRow);//sheet数目
            if (temp[temp.Length - 1] == "xls" && dtSource.Columns.Count < 256 && sheetRow < 65536)
            {
                if (isNew)
                {
                    currentSheetCount = 0;
                }
                for (int i = currentSheetCount; i < currentSheetCount + sheetCount; i++)
                {
                    DataTable pageDataTable = dtSource.Clone();
                    int hasRowCount = dtSource.Rows.Count - sheetRow * (i - currentSheetCount) < sheetRow ? dtSource.Rows.Count - sheetRow * (i - currentSheetCount) : sheetRow;
                    for (int j = 0; j < hasRowCount; j++)
                    {
                        pageDataTable.ImportRow(dtSource.Rows[(i - currentSheetCount) * sheetRow + j]);
                    }

                    using (MemoryStream ms = ExportDT(strFileName, pageDataTable, strHeaderText, dir, i))
                    {
                        using (FileStream fs = new FileStream(strFileName, FileMode.Create, FileAccess.Write))
                        {

                            byte[] data = ms.ToArray();
                            fs.Write(data, 0, data.Length);
                            fs.Flush();
                        }
                    }
                }
            }
            else
            {
                if (temp[temp.Length - 1] == "xls")
                    strFileName = strFileName + "x";
                if (isNew)
                {
                    currentSheetCount = 0;
                }
                for (int i = currentSheetCount; i < currentSheetCount + sheetCount; i++)
                {
                    DataTable pageDataTable = dtSource.Clone();
                    int hasRowCount = dtSource.Rows.Count - sheetRow * (i - currentSheetCount) < sheetRow ? dtSource.Rows.Count - sheetRow * (i - currentSheetCount) : sheetRow;
                    for (int j = 0; j < hasRowCount; j++)
                    {
                        pageDataTable.ImportRow(dtSource.Rows[(i - currentSheetCount) * sheetRow + j]);
                    }
                    FileStream readfs = new FileStream(strFileName, FileMode.OpenOrCreate, FileAccess.Read);
                    MemoryStream readfsm = new MemoryStream();
                    readfs.CopyTo(readfsm);
                    readfs.Close();
                    using (FileStream writefs = new FileStream(strFileName, FileMode.Create, FileAccess.Write))
                    {

                        ExportDTI(pageDataTable, strHeaderText, writefs, readfsm, dir, i);
                    }
                    readfsm.Close();
                }
            }
        }
        #endregion
        #endregion

        #region 从excel文件中将数据导出到datatable/datatable
        /// <summary>
        /// 将制定sheet中的数据导出到datatable中
        /// </summary>
        /// <param name="sheet">需要导出的sheet</param>
        /// <param name="HeaderRowIndex">列头所在行号，-1表示没有列头</param>
        /// <param name="dir">excel列名和DataTable列名的对应字典</param>
        /// <returns></returns>
        static DataTable ImportDt(ISheet sheet, int HeaderRowIndex, Dictionary<string, string> dir)
        {
            DataTable table = new DataTable();
            IRow headerRow;
            int cellCount;
            try
            {
                //没有标头或者不需要表头用excel列的序号（1,2,3..）作为DataTable的列名
                if (HeaderRowIndex < 0)
                {
                    headerRow = sheet.GetRow(0);
                    cellCount = headerRow.LastCellNum;

                    for (int i = headerRow.FirstCellNum; i <= cellCount; i++)
                    {
                        DataColumn column = new DataColumn(Convert.ToString(i));
                        table.Columns.Add(column);
                    }
                }
                //有表头，使用表头做为DataTable的列名
                else
                {
                    headerRow = sheet.GetRow(HeaderRowIndex);
                    cellCount = headerRow.LastCellNum;
                    for (int i = headerRow.FirstCellNum; i <= cellCount; i++)
                    {
                        //如果excel某一列列名不存在：以该列的序号作为Datatable的列名，如果DataTable中包含了这个序列为名的列，那么列名为重复列名+序号
                        if (headerRow.GetCell(i) == null)
                        {
                            if (table.Columns.IndexOf(Convert.ToString(i)) > 0)
                            {
                                DataColumn column = new DataColumn(Convert.ToString("重复列名" + i));
                                table.Columns.Add(column);
                            }
                            else
                            {
                                DataColumn column = new DataColumn(Convert.ToString(i));
                                table.Columns.Add(column);
                            }

                        }
                        //excel中的某一列列名不为空，但是重复了：对应的Datatable列名为“重复列名+序号”
                        else if (table.Columns.IndexOf(headerRow.GetCell(i).ToString()) > 0)
                        {
                            DataColumn column = new DataColumn(Convert.ToString("重复列名" + i));
                            table.Columns.Add(column);
                        }
                        else
                        //正常情况，列名存在且不重复：用excel中的列名作为datatable中对应的列名
                        {
                            string colName = dir.Where(s => s.Value == headerRow.GetCell(i).ToString()).First().Key;
                            DataColumn column = new DataColumn(colName);
                            table.Columns.Add(column);
                        }
                    }
                }
                int rowCount = sheet.LastRowNum;
                for (int i = (HeaderRowIndex + 1); i <= sheet.LastRowNum; i++)//excel行遍历
                {
                    try
                    {
                        IRow row;
                        if (sheet.GetRow(i) == null)//如果excel有空行，则添加缺失的行
                        {
                            row = sheet.CreateRow(i);
                        }
                        else
                        {
                            row = sheet.GetRow(i);
                        }

                        DataRow dataRow = table.NewRow();

                        for (int j = row.FirstCellNum; j <= cellCount; j++)//excel列遍历
                        {
                            try
                            {
                                if (row.GetCell(j) != null)
                                {
                                    switch (row.GetCell(j).CellType)
                                    {
                                        case CellType.String://字符串
                                            string str = row.GetCell(j).StringCellValue;
                                            if (str != null && str.Length > 0)
                                            {
                                                dataRow[j] = str.ToString();
                                            }
                                            else
                                            {
                                                dataRow[j] = default(string);
                                            }
                                            break;
                                        case CellType.Numeric://数字
                                            if (DateUtil.IsCellDateFormatted(row.GetCell(j)))//时间戳数字
                                            {
                                                dataRow[j] = DateTime.FromOADate(row.GetCell(j).NumericCellValue);
                                            }
                                            else
                                            {
                                                dataRow[j] = Convert.ToDouble(row.GetCell(j).NumericCellValue);
                                            }
                                            break;
                                        case CellType.Boolean:
                                            dataRow[j] = Convert.ToString(row.GetCell(j).BooleanCellValue);
                                            break;
                                        case CellType.Error:
                                            dataRow[j] = ErrorEval.GetText(row.GetCell(j).ErrorCellValue);
                                            break;
                                        case CellType.Formula://公式
                                            switch (row.GetCell(j).CachedFormulaResultType)
                                            {
                                                case CellType.String:
                                                    string strFORMULA = row.GetCell(j).StringCellValue;
                                                    if (strFORMULA != null && strFORMULA.Length > 0)
                                                    {
                                                        dataRow[j] = strFORMULA.ToString();
                                                    }
                                                    else
                                                    {
                                                        dataRow[j] = null;
                                                    }
                                                    break;
                                                case CellType.Numeric:
                                                    dataRow[j] = Convert.ToString(row.GetCell(j).NumericCellValue);
                                                    break;
                                                case CellType.Boolean:
                                                    dataRow[j] = Convert.ToString(row.GetCell(j).BooleanCellValue);
                                                    break;
                                                case CellType.Error:
                                                    dataRow[j] = ErrorEval.GetText(row.GetCell(j).ErrorCellValue);
                                                    break;
                                                default:
                                                    dataRow[j] = "";
                                                    break;
                                            }
                                            break;
                                        default:
                                            dataRow[j] = "";
                                            break;
                                    }
                                }
                            }
                            catch (Exception exception)
                            {
                                //loger.Error(exception.ToString());
                            }
                        }
                        table.Rows.Add(dataRow);
                    }
                    catch (Exception exception)
                    {
                        //loger.Error(exception.ToString());
                    }
                }
            }
            catch (Exception exception)
            {
                //loger.Error(exception.ToString());
            }
            return table;
        }

        /// <summary>
        /// 读取Excel文件特定名字sheet的内容到DataTable
        /// </summary>
        /// <param name="strFileName">excel文件路径</param>
        /// <param name="sheet">需要导出的sheet</param>
        /// <param name="HeaderRowIndex">列头所在行号，-1表示没有列头</param>
        /// <param name="dir">excel列名和DataTable列名的对应字典</param>
        /// <returns></returns>
        public static DataTable ImportExceltoDt(string strFileName, Dictionary<string, string> dir, string SheetName, int HeaderRowIndex = 1)
        {
            DataTable table = new DataTable();
            using (FileStream file = new FileStream(strFileName, FileMode.Open, FileAccess.Read))
            {
                if (file.Length > 0)
                {
                    IWorkbook wb = WorkbookFactory.Create(file);
                    ISheet isheet = wb.GetSheet(SheetName);
                    table = ImportDt(isheet, HeaderRowIndex, dir);
                    isheet = null;
                }
            }
            return table;
        }

        /// <summary>
        /// 读取Excel文件某一索引sheet的内容到DataTable
        /// </summary>
        /// <param name="strFileName">excel文件路径</param>
        /// <param name="sheet">需要导出的sheet序号</param>
        /// <param name="HeaderRowIndex">列头所在行号，-1表示没有列头</param>
        /// <param name="dir">excel列名和DataTable列名的对应字典</param>
        /// <returns></returns>
        public static DataTable ImportExceltoDt(string strFileName, Dictionary<string, string> dir, int HeaderRowIndex = 1, int SheetIndex = 0)
        {
            DataTable table = new DataTable();
            using (FileStream file = new FileStream(strFileName, FileMode.Open, FileAccess.Read))
            {
                if (file.Length > 0)
                {
                    IWorkbook wb = WorkbookFactory.Create(file);
                    ISheet isheet = wb.GetSheetAt(SheetIndex);
                    table = ImportDt(isheet, HeaderRowIndex, dir);
                    isheet = null;
                }
            }
            return table;

        }
        #endregion


        // 封装方法：给指定单元格添加批注
        public static void AddCellComment(Excel.Worksheet worksheet, int row, int col, string commentText)
        {
            Excel.Range cell = null;
            Excel.Comment comment = null;

            try
            {
                cell = worksheet.Cells[row, col] as Excel.Range;
                if (cell == null) return;

                // 先清除已有批注（避免AddComment抛异常）
                if (cell.Comment != null)
                {
                    cell.Comment.Delete();
                }

                comment = cell.AddComment(commentText);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"添加单元格批注失败（行{row}列{col}）：{ex.Message}", "操作提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                // 兜底释放：无论是否异常，都释放对象
                // 循环释放确保引用计数清零
                ReleaseObject(comment);
                ReleaseObject(cell);
            }
        }

        // 复用之前优化的释放方法（循环释放+异常处理+置空）
        public static void ReleaseObject(object obj)
        {
            if (obj == null) return;
            try
            {
                while (Marshal.ReleaseComObject(obj) > 0) { }
            }
            catch { }
            finally
            {
                obj = null;
            }
        }
        /// <summary>
        /// 导入excel到文件到DataGridView，已考虑释放Com。
        /// </summary>
        /// <param name="sheetName">要导入的表名称</param>
        /// <param name="arr">表头行的内容</param>
        /// <param name="dataGridView1">要导入的DataGridView名称</param>
        /// 
        public static bool ImportExcel(string sheetName, List<string> myStringArray01, DataGridView dataGridView1)
        {
            // 1. 先弹出确认-取消提示框
            DialogResult confirmResult = MessageBox.Show(
                $"请注意，导入后界面上已有的数据将会被替换！\r\n请准备包含表名为【{sheetName}】的excel文件\r\n是否继续选择文件？",
                "导入确认",
                MessageBoxButtons.OKCancel,
                MessageBoxIcon.Warning);

            // 点击取消或关闭提示框（右上角×），直接返回false，不弹出文件选择框
            if (confirmResult != DialogResult.OK)
            {
                return false;
            }

            // 2. 初始化文件选择对话框
            OpenFileDialog openFileDialog = new OpenFileDialog
            {
                Filter = "Excel files (*.xls,*.xlsx,*.xlsm)|*.xls;*.xlsx;*.xlsm",
                Title = $"请选择包含表名为{sheetName}的excel文件",
                FilterIndex = 1,
                DefaultExt = "xls",
                Multiselect = false,
                RestoreDirectory = true,
                CheckFileExists = true,
                CheckPathExists = true
            };

            // 3. 显示文件选择对话框：取消选择则返回false
            if (openFileDialog.ShowDialog() != DialogResult.OK)
            {
                return false;
            }

            // 声明所有Excel COM对象（提升作用域，确保finally可访问）
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet MyWorksheet = null;
            Excel.Range tempRange = null; // 新增：管理所有Range对象

            bool hasError = false;
            bool needManualCloseExcel = false; // 标记：是否需要用户手动关闭Excel
            bool isExcelOpenedForUser = false;
            bool isWaitFormOpened = false; // 标记等待框是否已打开
            string excelFilePath = openFileDialog.FileName;
            string[] arr = myStringArray01.ToArray();

            try
            {
                // 4. 选择文件后，显示等待提示框
                ShowWaitForm();
                isWaitFormOpened = true;
                xlApp = new Excel.Application();
                xlApp.Visible = false;
                xlApp.DisplayAlerts = false;
                xlWorkBook = xlApp.Workbooks.Open(excelFilePath);
                

                // 检查工作表是否存在
                if (!WorksheetExists(xlWorkBook, sheetName))
                {
                    // 弹出提示前关闭等待框
                    if (isWaitFormOpened)
                    {
                        CloseWaitForm();
                        isWaitFormOpened = false;
                    }
                    MessageBox.Show($"文件缺少名为【'{sheetName}'】的工作表，操作已终止，请检查文件");
                    xlApp.Visible = true;
                    hasError = true;
                    isExcelOpenedForUser = true;
                    return false;
                }

                MyWorksheet = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;
                object[,] dataArr;
                int cols = arr.Length;
                int rowproj = 0;
                (dataArr, rowproj) = LoadExcelData(excelFilePath, sheetName, cols);

                // 表头校验（发现第一个错误立即终止）
                bool isColumnValid = true;
                string errorMsg = string.Empty;
                for (int i = 1; i <= cols; i++)
                {
                    string excelColumnText = Convert.ToString(dataArr[1, i]).Trim();
                    string requiredText = arr[i - 1].Trim();

                    if (!excelColumnText.Contains(requiredText))
                    {
                        isColumnValid = false;
                        // 改用tempRange管理，避免隐式Range泄漏
                        tempRange = MyWorksheet.Cells[1, i] as Excel.Range;
                        tempRange.Interior.Color = ColorTranslator.ToOle(Color.Red);
                        ExcelHelper.ReleaseObject(tempRange); // 立即释放当前Range
                        errorMsg = $"{sheetName}表第{i}列有问题，其表头行应该包含'{requiredText}'相关内容，本操作终止，请检查文件";
                        hasError = true;
                        isExcelOpenedForUser = true;
                        break;
                    }
                }

                // 列名验证失败
                if (!isColumnValid)
                {
                    // 弹出提示前关闭等待框
                    if (isWaitFormOpened)
                    {
                        CloseWaitForm();
                        isWaitFormOpened = false;
                    }
                    MessageBox.Show(errorMsg);
                    xlApp.Visible = true;
                    hasError = true;
                    isExcelOpenedForUser = true;
                    return false;
                }

                // 导入数据到DataGridView
                DataTable ProjDt = new DataTable();
                for (int j = 1; j <= cols; j++)
                {
                    ProjDt.Columns.Add(Convert.ToString(dataArr[1, j]), typeof(object));
                }

                for (int i = 1; i < rowproj; i++)
                {
                    var row = ProjDt.NewRow();
                    for (int j = 0; j < cols; j++)
                    {
                        object cellValue = dataArr[i + 1, j + 1];

                        if (cellValue != null && cellValue != DBNull.Value)
                        {
                            // ✅ 自动处理小数，解决 22.8 → 22.800000001
                            if (double.TryParse(cellValue.ToString(), out double d))
                            {
                                row[j] = Math.Round(d, 2);
                            }
                            else
                            {
                                row[j] = cellValue;
                            }
                        }
                        else
                        {
                            row[j] = DBNull.Value;
                        }
                    }
                    ProjDt.Rows.Add(row);

                }

                // 禁用DataGridView刷新，提升性能
                dataGridView1.SuspendLayout();

                List<int> oldWidths = new List<int>();
                foreach (DataGridViewColumn col in dataGridView1.Columns)
                {
                    oldWidths.Add(col.Width); // 按顺序保存宽度
                }


                dataGridView1.DataSource = ProjDt;


                for (int i = 0; i < dataGridView1.Columns.Count; i++)
                {
                    if (i < oldWidths.Count)
                    {
                        dataGridView1.Columns[i].Width = oldWidths[i];
                        dataGridView1.Columns[i].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                    }
                }

                dataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None; 

                dataGridView1.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue;
                dataGridView1.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                dataGridView1.ResumeLayout();

                // 导入成功，弹出提示前关闭等待框
                if (isWaitFormOpened)
                {
                    CloseWaitForm();
                    isWaitFormOpened = false;
                }
                MessageBox.Show("已完成导入。", "导入成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                ReleaseExcelResources(true, false, tempRange, MyWorksheet, xlWorkBook, xlApp);
                return true;
            }
            catch (Exception ex)
            {
                // 友好的异常提示
                MessageBox.Show($"导入失败：{ex.Message}\n{ex.StackTrace}", "程序异常", MessageBoxButtons.OK, MessageBoxIcon.Error);
                // 异常时关闭等待框，再弹出错误提示
                if (isWaitFormOpened)
                {
                    CloseWaitForm();
                    isWaitFormOpened = false;
                }

                hasError = true;
                isExcelOpenedForUser = true;
                return false;
            }
            finally
            {
                // 兜底关闭等待框
                if (isWaitFormOpened) CloseWaitForm();

                // ------------------------------
                // 【核心逻辑】：成功/失败 分岔处理
                // ------------------------------
                if (needManualCloseExcel && xlApp != null)
                {
                    // 失败场景：弹出Excel，绑定关闭事件，用户手动关闭后自动释放
                    try
                    {
                        xlApp.DisplayAlerts = true;
                        xlApp.Visible = true;

                        // 绑定Excel关闭事件：用户手动关闭后，调用你的释放方法彻底清理
                        xlWorkBook.BeforeClose += (ref bool cancel) =>
                        {
                            ReleaseExcelResources(true, false, tempRange, MyWorksheet, xlWorkBook, xlApp);
                        };
                    }
                    catch
                    {
                        // 极端情况：Excel已失效，直接调用你的释放方法兜底
                        ReleaseExcelResources(true, false, tempRange, MyWorksheet, xlWorkBook, xlApp);
                    }
                }
                else if (!hasError)
                {
                    // 成功场景：兜底释放（防止异常跳出未释放）
                    ReleaseExcelResources(true, false, tempRange, MyWorksheet, xlWorkBook, xlApp);
                }
            }
        }

        /// <summary>
        /// 释放Excel资源（支持场景化控制，避免自动关闭用户需要查看的Excel）
        /// </summary>
        /// <param name="closeExcel">是否彻底关闭Excel进程：
        /// true = 关闭工作簿+退出应用+GC回收（导入成功/后台操作时用）；
        /// false = 仅释放工作表引用，保留Excel进程（用户需要查看时用）
        /// </param>
        /// <param name="saveChanges">关闭工作簿时是否保存修改（仅closeExcel=true时生效）</param>
        /// <param name="comObjects">待释放的Excel COM对象（按 工作表→工作簿→应用 的顺序传入）</param>
        private static void ReleaseExcelResources(bool closeExcel, bool saveChanges = false, params object[] comObjects)
        {
            if (comObjects == null || comObjects.Length == 0) return;

            foreach (var obj in comObjects)
            {
                if (obj == null) continue;
                if (!Marshal.IsComObject(obj))
                    continue;
                try
                {
                    // 1. 工作表：无论是否关闭Excel，都要释放（避免内存泄漏）
                    if (obj is Excel.Worksheet worksheet)
                    {
                        Marshal.ReleaseComObject(worksheet);
                    }
                    // 2. 仅当需要彻底关闭Excel时，才关闭工作簿、退出应用
                    else if (closeExcel)
                    {
                        if (obj is Excel.Workbook workbook)
                        {
                            workbook.Close(SaveChanges: saveChanges); // 按需保存修改
                            Marshal.ReleaseComObject(workbook);
                        }
                        else if (obj is Excel.Application app)
                        {
                            app.Quit(); // 强制退出Excel进程
                            Marshal.ReleaseComObject(app);
                        }
                    }
                    // 3. 通用COM对象：非工作簿/应用的COM对象，无论是否关闭都释放
                    else if (Marshal.IsComObject(obj) && !(obj is Excel.Workbook) && !(obj is Excel.Application))
                    {
                        Marshal.ReleaseComObject(obj);
                    }
                }
                catch (InvalidComObjectException)
                {
                    // 忽略RCW分离异常，对象已经无效，无需再处理
                }
                catch (Exception)
                {
                    // 忽略其他释放异常，避免崩溃
                }
            }

            // 仅彻底关闭时，强制GC回收（确保进程100%退出）
            if (closeExcel)
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect(); // 二次回收，避免COM对象残留
            }
        }


        public static void AddWorksheet(Excel.Sheets sheets, int position, string sheetName)
        {
            // 在指定位置后方插入新工作表
            Excel.Worksheet newSheet = (Excel.Worksheet)sheets.Add(After: sheets[position - 1]);
            newSheet.Name = sheetName;
            ReleaseObject(newSheet);
        }
        /// <summary>
        /// 严格按要求读取Excel：
        /// 1. 数组从1开始，无0行0列
        /// 2. 从上往下遍历
        /// 3. 遇到 第1~cols列全为空的行n，立即截断
        /// 4. 只返回 1 ~ n-1 行数据
        /// </summary>
        public static (object[,], int) LoadExcelData(string filePath, string sheetName, int cols)
        {
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;
            Excel.Range finalRange = null;

            try
            {
                xlApp = new Excel.Application { DisplayAlerts = false, Visible = false };
                xlWorkBook = xlApp.Workbooks.Open(filePath);
                xlWorkSheet = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;

                if (xlWorkSheet == null)
                    return (new object[0, 0], 0);

                // 获取原始数据
                Excel.Range usedRange = xlWorkSheet.UsedRange;
                object[,] rawData = (object[,])usedRange.Value;
                if (rawData == null) return (new object[0, 0], 0);

                int maxRow = rawData.GetUpperBound(0);
                int stopRow = maxRow; // 默认读到最后一行

                // ==============================================
                // 核心逻辑：从上往下找第一个全空行
                // 找到第n行全空 → 只返回 1 ~ n-1 行
                // ==============================================
                for (int n = 1; n <= maxRow; n++)
                {
                    bool isAllEmpty = true;
                    // 判断第n行 1~cols列是否全部为空
                    for (int j = 1; j <= cols; j++)
                    {
                        object val = rawData[n, j];
                        if (val != null && !string.IsNullOrWhiteSpace(val.ToString()))
                        {
                            isAllEmpty = false;
                            break;
                        }
                    }

                    // 发现第一个全空行n → 截断，只保留 1 ~ n-1 行
                    if (isAllEmpty)
                    {
                        stopRow = n - 1;
                        break;
                    }
                }

                // 无有效数据
                if (stopRow < 1)
                    return (new object[0, 0], 0);

                // ==============================================
                // 直接截取 1 ~ stopRow 行，返回纯1开始原生数组
                // ==============================================
                finalRange = xlWorkSheet.Range[
                    xlWorkSheet.Cells[1, 1],
                    xlWorkSheet.Cells[stopRow, cols]
                ];

                // 这个数组：从1开始，无0行0列，原生Excel格式
                object[,] resultArray = (object[,])finalRange.Value;

                return (resultArray, stopRow);
            }
            catch
            {
                return (new object[0, 0], 0);
            }
            finally
            {
                // 安全释放Excel对象
                if (finalRange != null) Marshal.ReleaseComObject(finalRange);
                if (xlWorkSheet != null) Marshal.ReleaseComObject(xlWorkSheet);
                if (xlWorkBook != null) { xlWorkBook.Close(false); Marshal.ReleaseComObject(xlWorkBook); }
                if (xlApp != null) { xlApp.Quit(); Marshal.ReleaseComObject(xlApp); }
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }
        ///// <summary>
        ///// 录入excel文件路径、excel中的具体工作表名称、这个工作表有多少列需要导入二维数组中，返回这个二维数组、返回这个二维数组有多少行--周贺
        ///// </summary>
        ///// <param name="filePath">文件路径</param>
        ///// <param name="sheetName">excel表名称</param>
        ///// <param name="cols">要导入前多少列</param>
        ///// <returns></returns>
        //public static (object[,], int) LoadExcelData(string filePath, string sheetName, int cols)
        //{
        //    Excel.Application xlApp = null;
        //    Excel.Workbook xlWorkBook = null;
        //    Excel.Worksheet xlWorkSheet = null;
        //    Excel.Range usedRange = null;
        //    try
        //    {
        //        xlApp = new Excel.Application { DisplayAlerts = false, Visible = false };
        //        xlWorkBook = xlApp.Workbooks.Open(filePath);
        //        xlWorkSheet = xlWorkBook.Sheets[sheetName] as Excel.Worksheet;

        //        if (xlWorkSheet == null) return (new object[0, 0], 0);

        //        usedRange = xlWorkSheet.UsedRange;
        //        int totalRows = usedRange.Rows.Count;
        //        object[,] excelData = (object[,])usedRange.Value;

        //        return (excelData, totalRows);
        //    }
        //    finally
        //    {
        //        // 释放资源
        //        if (usedRange != null) Marshal.ReleaseComObject(usedRange);
        //        if (xlWorkSheet != null) Marshal.ReleaseComObject(xlWorkSheet);
        //        if (xlWorkBook != null)
        //        {
        //            xlWorkBook.Close(false);
        //            Marshal.ReleaseComObject(xlWorkBook);
        //        }
        //        if (xlApp != null)
        //        {
        //            xlApp.Quit();
        //            Marshal.ReleaseComObject(xlApp);
        //        }
        //        GC.Collect();
        //        GC.WaitForPendingFinalizers();
        //    }
        //}
        /// <summary>
        /// 判断excel文件中是否存在指定的工作表，已考虑释放Com。
        /// </summary>
        /// <param name="workbook"></param>
        /// <param name="sheetName"></param>
        /// <returns></returns>
        public static bool WorksheetExists(Excel.Workbook workbook, string sheetName)
        {
            bool exists = false;
            // 步骤1：收集遍历过程中创建的临时sheet对象（避免循环内释放导致遍历中断）
            List<Excel.Worksheet> tempSheets = new List<Excel.Worksheet>();

            try
            {
                foreach (Excel.Worksheet sheet in workbook.Sheets)
                {
                    tempSheets.Add(sheet); // 先收集，不立即释放
                    if (sheet.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        exists = true;
                        break; // 找到目标工作表后立即退出循环，减少遍历
                    }
                }
            }
            finally
            {
                // 步骤2：遍历完成后，统一释放所有临时sheet对象（核心！）
                foreach (var sheet in tempSheets)
                {
                    ReleaseObject(sheet);
                }
                tempSheets.Clear(); // 清空列表，辅助GC回收
            }
            return exists;
        }



        /// <summary>
        /// 获取excel文件的sheet数目
        /// </summary>
        /// <param name="outputFile"></param>
        /// <returns></returns>
        public static int GetSheetNumber(string outputFile)
        {
            int number = 0;
            using (FileStream readfile = new FileStream(outputFile, FileMode.OpenOrCreate, FileAccess.Read))
            {
                if (readfile.Length > 0)
                {
                    IWorkbook wb = WorkbookFactory.Create(readfile);
                    number = wb.NumberOfSheets;
                }
            }
            return number;
        }

        /// <summary>
        /// 判断内容是否是数字
        /// </summary>
        /// <param name="message"></param>
        /// <param name="result"></param>
        /// <returns></returns>
        public static bool isNumeric(String message, out double result)
        {
            Regex rex = new Regex(@"^[-]?\d+[.]?\d*$");
            result = -1;
            if (rex.IsMatch(message))
            {
                result = double.Parse(message);
                return true;
            }
            else
                return false;
        }

        /// <summary>
        /// 验证导入的Excel是否有数据
        /// </summary>
        /// <param name="excelFileStream"></param>
        /// <returns></returns>
        public static bool HasData(Stream excelFileStream)
        {
            using (excelFileStream)
            {
                IWorkbook workBook = new HSSFWorkbook(excelFileStream);
                if (workBook.NumberOfSheets > 0)
                {
                    ISheet sheet = workBook.GetSheetAt(0);
                    return sheet.PhysicalNumberOfRows > 0;
                }
            }
            return false;
        }



    }
    }

using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.SS.Util;
using System;
using System.Windows.Forms;
using NPOI.SS.Formula.Eval;
using System.Text.RegularExpressions;
using System.Text;

namespace OHLD.Common
{
    public class OleExcel
    {
        #region Excel2003
        /// <summary>
        /// 将Excel文件中的数据读出到DataTable中(xls)
        /// </summary>
        /// <param name="file"></param>
        /// <returns></returns>
        public DataTable ExcelToTableForXLS(string file)
        {
            DataTable dt = new DataTable();
            using (FileStream fs = new FileStream(file, FileMode.Open, FileAccess.Read))
            {
                HSSFWorkbook hssfworkbook = new HSSFWorkbook(fs);
                ISheet sheet = hssfworkbook.GetSheetAt(0);

                //表头
                IRow header = sheet.GetRow(sheet.FirstRowNum);
                List<int> columns = new List<int>();
                for (int i = 0; i < header.LastCellNum; i++)
                {
                    object obj = GetValueTypeForXLS(header.GetCell(i) as HSSFCell);
                    if (obj == null || obj.ToString() == string.Empty)
                    {
                        dt.Columns.Add(new DataColumn("Columns" + i.ToString()));
                        //continue;
                    }
                    else
                        dt.Columns.Add(new DataColumn(obj.ToString()));
                    columns.Add(i);
                }
                //数据
                for (int i = sheet.FirstRowNum + 1; i <= sheet.LastRowNum; i++)
                {
                    DataRow dr = dt.NewRow();
                    bool hasValue = false;
                    foreach (int j in columns)
                    {
                        dr[j] = GetValueTypeForXLS(sheet.GetRow(i).GetCell(j) as HSSFCell);
                        if (dr[j] != null && dr[j].ToString() != string.Empty)
                        {
                            hasValue = true;
                        }
                    }
                    if (hasValue)
                    {
                        dt.Rows.Add(dr);
                    }
                }
            }
            return dt;
        }

        /// <summary>
        /// 将DataTable数据导出到Excel文件中(xls)
        /// </summary>
        /// <param name="dt"></param>
        /// <param name="file"></param>
        public void TableToExcelForXLS(DataTable dt, string sheetName, string file)
        {
            HSSFWorkbook hssfworkbook = new HSSFWorkbook();
            ISheet sheet = hssfworkbook.CreateSheet(sheetName);

            ICellStyle dateStyle = hssfworkbook.CreateCellStyle();  //设置日期显示格式
            IDataFormat format = hssfworkbook.CreateDataFormat();
            dateStyle.DataFormat = format.GetFormat("yyyy/m/d");

            int[] arrColWidth = new int[dt.Columns.Count];    //  设置列的宽度
            foreach (DataColumn item in dt.Columns)
            {
                arrColWidth[item.Ordinal] = Encoding.GetEncoding(936).GetBytes(item.ColumnName.ToString()).Length;
            }
            //for (int i = 0; i < dt.Rows.Count; i++) //遍历所有字符，寻找最大字符长度确定列宽度
            //{
            //    for (int j = 0; j < dt.Columns.Count; j++)
            //    {   //Encoding.GetEncoding(936)是在C#中获取特定代码页(Code Page)的编码方式，936是GB2312的代码页。GB2312是一个简体中文字符集的编码标准。
            //        int intTemp = Encoding.GetEncoding(936).GetBytes(dt.Rows[i][j].ToString()).Length;
            //        if (intTemp > arrColWidth[j])
            //        {
            //            arrColWidth[j] = intTemp;
            //        }
            //    }
            //}

            //填充数据            
            int rowIndex = 0;
            foreach (DataRow dr in dt.Rows)
            {
                if (rowIndex ==0 )  //创建表头
                {
                    IRow headerRow = sheet.CreateRow(rowIndex);//第二行设置列名
                    ICellStyle headStyle = hssfworkbook.CreateCellStyle();//设置格式
                    headStyle.Alignment = NPOI.SS.UserModel.HorizontalAlignment.Center;
                    IFont font = hssfworkbook.CreateFont();
                    font.FontHeightInPoints = 10;//设置字体
                    font.Boldweight = 700;
                    headStyle.SetFont(font);
                    //写入列标题
                    foreach (DataColumn column in dt.Columns)
                    {
                        headerRow.CreateCell(column.Ordinal).SetCellValue(dt.Columns[column.Ordinal].ColumnName);
                        headerRow.GetCell(column.Ordinal).CellStyle = headStyle; //设置列宽
                        sheet.SetColumnWidth(column.Ordinal, (arrColWidth[column.Ordinal] + 1) * 256*2);
                    }
                    rowIndex = 1;
                }

                //填充内容
                IRow newRow = sheet.CreateRow(rowIndex);
                foreach (DataColumn column in dt.Columns)
                {
                    ICell newCell = newRow.CreateCell(column.Ordinal);
                    string drValue = dr[column].ToString();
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
                            newCell.CellStyle = dateStyle; //日期格式化显示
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
                rowIndex++;
            }


            //转为字节数组
            MemoryStream stream = new MemoryStream();
            hssfworkbook.Write(stream);
            var buf = stream.ToArray();

            //保存为Excel文件
            using (FileStream fs = new FileStream(file, FileMode.Create, FileAccess.Write))
            {
                fs.Write(buf, 0, buf.Length);
                fs.Flush();
            }
        }

        /// <summary>
        /// 获取单元格类型(xls)
        /// </summary>
        /// <param name="cell"></param>
        /// <returns></returns>
        private object GetValueTypeForXLS(HSSFCell cell)
        {
            if (cell == null)
                return null;
            switch (cell.CellType)
            {
                case CellType.Blank: //BLANK:
                    return null;
                case CellType.Boolean: //BOOLEAN:
                    return cell.BooleanCellValue;
                case CellType.Numeric: //NUMERIC:
                    return cell.NumericCellValue;
                case CellType.String: //STRING:
                    return cell.StringCellValue;
                case CellType.Error: //ERROR:
                    return cell.ErrorCellValue;
                case CellType.Formula: //FORMULA:
                default:
                    return "=" + cell.CellFormula;
            }
        }
        #endregion


        public DataTable GetTable(string filepath, string sheetName)
        {
            try
            {
                DataTable dt = ExcelToTableForXLS(filepath);

                return dt;
            }
            catch (Exception ex)
            {
                return null;
            }
        }


        /// <summary>x`
        /// 将Excel文件中的数据读到DataTable中
        /// </summary>
        /// <param name="file">文件路径</param>
        /// <param name="sheetName">工作表名称</param>
        /// <param name="columnTypeDic">列名与列类型字典</param>
        /// <returns>DataTable</returns>
        public DataTable ImportToTable(string file, bool isFirstRowColumn = true, string sheetName = null)
        {
            ISheet sheet = null;
            DataTable data = new DataTable();
            int startRow = 0;
            FileStream fs;
            IWorkbook workbook = null;
            int cellCount = 0;//列数
            int rowCount = 0;//行数


            try
            {
                fs = new FileStream(file, FileMode.Open, FileAccess.Read);
                if (file.IndexOf(".xlsx") > 0) // 2007版本
                {
                    workbook = new XSSFWorkbook(fs);
                }
                else if (file.IndexOf(".xls") > 0) // 2003版本
                {
                    workbook = new HSSFWorkbook(fs);
                }
                if (sheetName != null)
                {
                    sheet = workbook.GetSheet(sheetName);//根据给定的sheet名称获取数据
                    if (sheet==null) sheet = workbook.GetSheetAt(0);//如果取表失败，默认取第一个  
                }
                else
                {
                    //也可以根据sheet编号来获取数据
                    sheet = workbook.GetSheetAt(0);//获取第几个sheet表（此处表示如果没有给定sheet名称，默认是第一个sheet表）  
                }
                if (sheet != null)
                {
                    IRow firstRow = sheet.GetRow(0);
                    cellCount = firstRow.LastCellNum; //第一行最后一个cell的编号 即总的列数
                    if (isFirstRowColumn)//如果第一行是标题行
                    {
                        for (int i = firstRow.FirstCellNum; i < cellCount; ++i)//第一行列数循环
                        {
                            DataColumn column = new DataColumn(firstRow.GetCell(i).StringCellValue);//获取标题
                            data.Columns.Add(column);//添加列
                        }
                        startRow = sheet.FirstRowNum + 1;//1（即第二行，第一行0从开始）
                    }
                    else
                    {
                        startRow = sheet.FirstRowNum;//0
                    }
                    //最后一行的标号
                    rowCount = sheet.LastRowNum;
                    for (int i = startRow; i <= rowCount; ++i)//循环遍历所有行
                    {
                        IRow row = sheet.GetRow(i);//第几行
                        if (row == null)
                        {
                            continue; //没有数据的行默认是null;
                        }
                        //将excel表每一行的数据添加到datatable的行中
                        DataRow dataRow = data.NewRow();
                        for (int j = row.FirstCellNum; j < cellCount; ++j)
                        {
                            if (row.GetCell(j) != null ) //同理，没有数据的单元格都默认是null
                            {
                                //dataRow[j] = row.GetCell(j).ToString();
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
                                            dataRow[j] = DateTime.FromOADate(row.GetCell(j).NumericCellValue).ToString("d");    //日期设置为短日期格式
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
                        data.Rows.Add(dataRow);
                    }
                }
                return data;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Exception: " + ex.Message);
                return null;
            }

        }

        /// <summary>
        /// 将Excel文件中的数据读到DataSet中
        /// </summary>
        /// <param name="file">Excel文件路径</param>
        /// <param name="columnTypeDic">列名与列类型字典</param>
        /// <returns>DataSet</returns>
        public DataSet ImportToDataSet(string file, Dictionary<string, Type> columnTypeDic = null)
        {
            DataSet ds = new DataSet();
            FileStream fs = null;
            try
            {
                fs = new FileStream(file, FileMode.Open, FileAccess.Read);
                IWorkbook workbook = WorkbookFactory.Create(fs);
                int sheetCount = workbook.NumberOfSheets;
                for (int i = 0; i < sheetCount; i++)
                {
                    ISheet sheet = workbook.GetSheetAt(i);
                    if (sheet == null) continue;
                    DataTable dt = SheetToDataTable(sheet, columnTypeDic);
                    ds.Tables.Add(dt);
                }
                fs.Close();
                return ds;
            }
            catch (Exception ex)
            {
                if (fs != null)
                {
                    fs.Close();
                }
                return ds;
            }
        }

        /// <summary>
        /// 将Sheet中的数据读出到DataTable中
        /// </summary>
        /// <param name="sheet">ISheet</param>
        /// <param name="columnTypeDic">列名与列类型字典</param>
        /// <returns>DataTable</returns>
        private DataTable SheetToDataTable(ISheet sheet, Dictionary<string, Type> columnTypeDic)
        {
            DataTable dt = new DataTable(sheet.SheetName);
            //表头
            IRow header = sheet.GetRow(sheet.FirstRowNum);
            if (header == null) return dt;
            for (int i = 0; i < header.LastCellNum; i++)
            {
                ICell cell = header.GetCell(i);
                object obj = GetCellValue(cell);
                string columnName = "";
                if (obj == null || string.IsNullOrEmpty(obj.ToString()) || dt.Columns.Contains(obj.ToString()))
                    columnName = "Columns" + i;
                else
                    columnName = obj.ToString();
                if (obj != null && dt.Columns.Contains(obj.ToString()))
                {
                }
                if (columnTypeDic != null && columnTypeDic.ContainsKey(columnName))
                    dt.Columns.Add(columnName, columnTypeDic[columnName]);
                else
                    dt.Columns.Add(columnName);
            }

            //数据
            int firstRowNum = sheet.FirstRowNum;//耗时操作，只读一次，提升效率
            int lastRowNum = sheet.LastRowNum;
            for (int i = firstRowNum + 1; i <= lastRowNum; i++)
            {
                DataRow dr = dt.NewRow();
                bool hasValue = false;
                for (int j = 0; j < header.LastCellNum; j++)
                {
                    IRow row = sheet.GetRow(i);
                    if (row == null) continue;
                    ICell cell = row.GetCell(j);
                    if (cell == null) continue;
                    dr[j] = GetCellValue(cell);
                    if (dr[j] != null && dr[j].ToString() != string.Empty)
                    {
                        hasValue = true;
                    }
                }
                if (hasValue)
                {
                    dt.Rows.Add(dr);
                }
            }
            return dt;
        }

        /// <summary>
        /// 获取单元格的值
        /// </summary>
        /// <param name="cell">ICell</param>
        /// <returns>object</returns>
        private object GetCellValue(ICell cell)
        {
            if (cell == null)
                return null;
            try
            {
                CellType cellType = cell.CellType == CellType.Formula ? cell.CachedFormulaResultType : cell.CellType;
                switch (cellType)
                {
                    case CellType.Blank: //BLANK:
                        return null;
                    case CellType.Boolean: //BOOLEAN:
                        return cell.BooleanCellValue;
                    case CellType.Numeric: //NUMERIC:
                        if (HSSFDateUtil.IsCellDateFormatted(cell))//日期类型
                        {
                            return cell.DateCellValue;
                        }
                        else//其他数字类型
                        {
                            return cell.NumericCellValue;
                        }
                    case CellType.String: //STRING:
                        return cell.StringCellValue;
                    case CellType.Error: //ERROR:
                        return cell.ErrorCellValue;
                    default:
                        return null;
                }
            }
            catch (Exception ex)
            {
                return null;
            }
        }


        /// <summary>
        /// 判断内容是否是数字
        /// </summary>
        /// <param name="message"></param>
        /// <param name="result"></param>
        /// <returns></returns>
        private bool isNumeric(String message, out double result)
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

       
    }

}
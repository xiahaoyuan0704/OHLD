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
using OHLD.Common;
using OHLD.Model;
using Excel = Microsoft.Office.Interop.Excel;
using System.Runtime.InteropServices;
using System.IO;
using PdfiumViewer;

namespace OHLD.UI
{
    public partial class TowerLegsCoordinates : Form
    {
        public static List<string> TowerBaseHead = new List<string> { "杆塔编号", "塔位中心坐标X", "塔位中心坐标Y", "A腿半根开(mm)", "B腿半根开(mm)", "C腿半根开(mm)", "D腿半根开(mm)","A腿立柱边长(mm)", "B腿立柱边长(mm)", "C腿立柱边长(mm)",
                "D腿立柱边长(mm)", "塔基外缘外扩距离(mm)", "是否F直线塔" };
        public static List<string> TowerBasePrompt = new List<string>
                                                {
                                                    "本塔设计编号，不能为空",
                                                    "本塔塔位中心平面坐标（X），不能为空，必须为数字",
                                                    "本塔塔位中心平面坐标（Y），不能为空，必须为数字",
                                                    "A腿半根开，单位mm，只能是数字，且不能为空",
                                                    "B腿半根开，单位mm，只能是数字，且不能为空",
                                                    "C腿半根开，单位mm，只能是数字，且不能为空",
                                                    "D腿半根开，单位mm，只能是数字，且不能为空",
                                                    "立柱如为正方形则为边长，如为圆形则为直径，单位mm，只能是数字，且不能为空",
                                                    "立柱如为正方形则为边长，如为圆形则为直径，单位mm，只能是数字，且不能为空",
                                                    "立柱如为正方形则为边长，如为圆形则为直径，单位mm，只能是数字，且不能为空",
                                                    "立柱如为正方形则为边长，如为圆形则为直径，单位mm，只能是数字，且不能为空",
                                                    "塔基外缘外扩距离，单位mm，只能是数字，且不能为空",
                                                    "如为F型直线塔则填是，否则为空，注意，第一基和最后一基塔不能是F直线塔",   
                                                };
        public TowerLegsCoordinates()
        {
            InitializeComponent();
            DataGridViewHelper.AddRowNumbers(this.DG_TowerBase);//datagridview添加行号

            // 创建右键菜单
            ContextMenuStrip contextMenu = new ContextMenuStrip();
            // 添加菜单项
            ToolStripMenuItem importItem = new ToolStripMenuItem("导入塔基数据");
            ToolStripMenuItem checkItem = new ToolStripMenuItem("检查塔基数据");
            ToolStripMenuItem exportItem = new ToolStripMenuItem("导出塔基数据");
            ToolStripMenuItem deleteItem = new ToolStripMenuItem("删除行");
            ToolStripMenuItem SaveItem = new ToolStripMenuItem("保存");
            
            // 将菜单项添加到菜单中
            contextMenu.Items.AddRange(new ToolStripItem[] { importItem, checkItem, exportItem, deleteItem,SaveItem });
            DG_TowerBase.ContextMenuStrip = contextMenu;// 为DataGridView分配右键菜单

            importItem.Click += (sender, e) =>
            {
                string sheetName = "塔基数据表";//导入的表名称
                bool importSuccess = ExcelHelper.ImportExcel(sheetName, TowerBaseHead, DG_TowerBase);
                if (!importSuccess)
                {
                    return;
                }
                foreach (DataGridViewColumn column in DG_TowerBase.Columns)//不允许按列排序
                { column.SortMode = DataGridViewColumnSortMode.NotSortable; }                
                bool isDataValid = CheckDataGridView();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }

            };// 这里添加导入逻辑

            checkItem.Click += (sender, e) =>
            {
                bool isDataValid = CheckDataGridView();
                if (!isDataValid)
                {
                    MessageBox.Show("校验通过");
                }
            };// 这里添加检查逻辑
            exportItem.Click += (sender, e) =>
            {
                DataGridViewHelper.PutOutExcel("塔基数据表", DG_TowerBase);
            };// 这里添加导出逻辑
            deleteItem.Click += (sender, e) =>
            {
                DataGridViewHelper.DeleteSelectedRowsFromDGV(this.DG_TowerBase);// 这里添加删除逻辑
            };
            SaveItem.Click += (sender, e) =>
            {
                DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerBase, "tower_legs_coordinates", Global.LocalConnectionString);
            };// 这里添加保存逻辑
        }

        private void TowerLegsCoordinates_Load(object sender, EventArgs e)
        {
            this.Text = OverHLDesign.Tablename;//给窗体命名
            DataGridViewHelper.EnableDoubleBuffering(this.DG_TowerBase);// 打开双缓冲区，使得datagridview刷新速度更快
            DataGridViewHelper.BindColumnTooltips(DG_TowerBase, TowerBasePrompt);//给DataGridView每一列设置注释提醒
            // 5 连接本地数据库，填写杆塔明细表相关参数
            string query = string.Format(@"SELECT * FROM {0}", "tower_legs_coordinates");
            int Col = 13;//ACCESS数据库中有几列放在DataGridView中，就取几，用于给表头列重新添加表头名称
            DataGridViewHelper.AccessToDGV(query, TowerBaseHead, Col, DG_TowerBase);//将本地数据库数据放入DataGridView中
            DG_TowerBase.AlternatingRowsDefaultCellStyle.BackColor = Color.AliceBlue; // 设置行交替色
            foreach (DataGridViewColumn column in DG_TowerBase.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }
        }
        private void ImportTool_Click(object sender, EventArgs e)
        {
            string sheetName = "塔基数据表";//导入的表名称
            bool importSuccess = ExcelHelper.ImportExcel(sheetName, TowerBaseHead, DG_TowerBase);
            if (!importSuccess)
            {
                return;
            }
            foreach (DataGridViewColumn column in DG_TowerBase.Columns)//不允许按列排序
            { column.SortMode = DataGridViewColumnSortMode.NotSortable; }
            bool isDataValid = CheckDataGridView();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }
        private void CheckTool_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckDataGridView();
            if (!isDataValid)
            {
                MessageBox.Show("校验通过");
            }
        }
        private void ExportTool_Click(object sender, EventArgs e)
        {
            DataGridViewHelper.PutOutExcel("塔基数据表", DG_TowerBase);
        }
        /// <summary>
        /// 开始坐标计算
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void reduction_Click(object sender, EventArgs e)
        {
            bool isDataValid = CheckDataGridView();
            if (isDataValid)//如果错误就提醒，且不再计算
                return;
            if (DG_TowerBase.Rows.Count < 3)//1判断数据表里到底有几行数据，如果ProjData有三行或三行以上数据才能开始计算，否则就要退出
            {
                MessageBox.Show($"至少导入连续的三个塔才能进行坐标计算，请重新导入塔基数据。");
                return;
            }
            if (DG_TowerBase.Rows.Count == 0)
            {
                MessageBox.Show($"数据为空，请导入塔基数据后再进行计算。");
                return;
            }
            if(DG_TowerBase.Rows[0].Cells[12].Value.ToString()=="是"|| DG_TowerBase.Rows[DG_TowerBase.Rows.Count-1].Cells[12].Value.ToString() == "是")
            {
                MessageBox.Show("第一基和最后一基塔，不能是F直线塔。请修改数据后再进行计算。");
                return;
            }
            
            double[,] arrcoor = new double[DG_TowerBase.Rows.Count-2, 9];//创建一个二维数组，用来存放从第2到倒数第2个塔的A、B、C、D四点坐标+四边形面积
            for (int i = 1; i < DG_TowerBase.Rows.Count-1; i++)
            {
                // 查找合适的行，直到找到第12列不为"是"的行
                int x = 1;
                while (i - x >= 0)
                {
                    // 获取当前检查行的第12列值，并处理可能的DBNull
                    var cellValue = DG_TowerBase.Rows[i - x].Cells[12].Value;
                    string value = cellValue != DBNull.Value ? cellValue.ToString() : "";                    
                    if (value != "是")// 如果不是"是"，则找到目标行，退出循环
                    {
                        break;
                    }
                    x++; // 继续检查上一行
                }

                // 确保不会超出索引范围，没删掉
                if (i - x < 0)
                {                    
                    continue; // 这里简单处理为跳过当前循环// 处理没有找到合适行的情况，可以抛出异常或使用默认值
                }

                int y = 1;
                while (i + y < DG_TowerBase.Rows.Count)
                {
                    var cellValueT2 = DG_TowerBase.Rows[i + y].Cells[12].Value;
                    string valueT2 = cellValueT2 != DBNull.Value ? cellValueT2.ToString() : "";
                    if (valueT2 != "是")
                    {
                        break;
                    }
                    y++;
                }

                if (i + y >= DG_TowerBase.Rows.Count)
                {
                    continue; // 处理没有找到合适行的情况
                }

                Point2D T1 = new Point2D(Convert.ToDouble(DG_TowerBase.Rows[i - x].Cells[1].Value), Convert.ToDouble(DG_TowerBase.Rows[i - x].Cells[2].Value));
                Point2D T = new Point2D(Convert.ToDouble(DG_TowerBase.Rows[i].Cells[1].Value), Convert.ToDouble(DG_TowerBase.Rows[i].Cells[2].Value));
                Point2D T2 = new Point2D(Convert.ToDouble(DG_TowerBase.Rows[i + y].Cells[1].Value), Convert.ToDouble(DG_TowerBase.Rows[i + y].Cells[2].Value));
                double sideLengthA = (Convert.ToDouble(DG_TowerBase.Rows[i].Cells[3].Value) + Convert.ToDouble(DG_TowerBase.Rows[i].Cells[7].Value) / 2) * 2 / 1000 + Convert.ToDouble(DG_TowerBase.Rows[i].Cells[11].Value) / 1000;
                double sideLengthB = (Convert.ToDouble(DG_TowerBase.Rows[i].Cells[4].Value) + Convert.ToDouble(DG_TowerBase.Rows[i].Cells[8].Value) / 2) * 2 / 1000 + Convert.ToDouble(DG_TowerBase.Rows[i].Cells[11].Value) / 1000;
                double sideLengthC = (Convert.ToDouble(DG_TowerBase.Rows[i].Cells[5].Value) + Convert.ToDouble(DG_TowerBase.Rows[i].Cells[9].Value) / 2) * 2 / 1000 + Convert.ToDouble(DG_TowerBase.Rows[i].Cells[11].Value) / 1000;
                double sideLengthD = (Convert.ToDouble(DG_TowerBase.Rows[i].Cells[6].Value) + Convert.ToDouble(DG_TowerBase.Rows[i].Cells[10].Value) / 2) * 2 / 1000 + Convert.ToDouble(DG_TowerBase.Rows[i].Cells[11].Value) / 1000;

                (Point2D MPrime, Point2D NPrime)= CalculatePoints(T1, T2, T);

                Point2D A, B, C, D;
                CalculateSquareVertices(MPrime, NPrime, T, sideLengthA, out A, out B, out C, out D);
                arrcoor[i - 1, 0] = A.X;
                arrcoor[i - 1, 1] = A.Y;
                CalculateSquareVertices(MPrime, NPrime, T, sideLengthB, out A, out B, out C, out D);
                arrcoor[i - 1, 2] = B.X;
                arrcoor[i - 1, 3] = B.Y;
                CalculateSquareVertices(MPrime, NPrime, T, sideLengthC, out A, out B, out C, out D);
                arrcoor[i - 1, 4] = C.X;
                arrcoor[i - 1, 5] = C.Y;
                CalculateSquareVertices(MPrime, NPrime, T, sideLengthD, out A, out B, out C, out D);
                arrcoor[i - 1, 6] = D.X;
                arrcoor[i - 1, 7] = D.Y;
                arrcoor[i - 1, 8] = CalculateQuadrilateralArea(A,B,C,D);
            }
            Program.UpdateLoginCount("塔基坐标计算");//塔基坐标计算计数
            PutOutExcel("塔基坐标", DG_TowerBase, arrcoor);

        }
        private void TowerLegsCoordinates_FormClosing(object sender, FormClosingEventArgs e)//关闭时连接本地数据库，将界面数据导入到本地数据库中
        {
            // 弹出确认对话框
            DialogResult result = MessageBox.Show("退出前是否保存“塔基数据”表的数据？", "保存确认", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
            switch (result)
            {
                case DialogResult.Yes:
                    // 执行保存操作
                    DataGridViewHelper.BulkInsertDataGridToAccess(this.DG_TowerBase, "tower_legs_coordinates", Global.LocalConnectionString);
                    MessageBox.Show("数据已保存！", "保存成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
                case DialogResult.Cancel:
                    // 取消关闭操作
                    e.Cancel = true;
                    return;
            }
        }
        public struct Point2D
        {
            public double X { get; set; }
            public double Y { get; set; }

            public Point2D(double x, double y)
            {
                X = x;
                Y = y;
            }
        }
        /// <summary>
        /// 计算线段MK上，与K点距离为1的点MPrime的坐标；线路NK上，与K点距离为1的点NPrime的坐标，因为MPrime点和NPrime点的连线的方向就是两条腿AB的连线方向。
        /// </summary>
        /// <param name="M"></param>
        /// <param name="N"></param>
        /// <param name="K"></param>
        /// <returns></returns>

        public static (Point2D MPrime, Point2D NPrime) CalculatePoints(Point2D M, Point2D N, Point2D K)
        {
            // 计算向量 MK
            double vectorMKX = M.X - K.X;
            double vectorMKY = M.Y - K.Y;

            // 计算向量 KN
            double vectorKNX = N.X - K.X;
            double vectorKNY = N.Y - K.Y;

            // 计算向量 MK 的长度
            double lengthMK = Math.Sqrt(vectorMKX * vectorMKX + vectorMKY * vectorMKY);

            // 计算向量 KN 的长度
            double lengthKN = Math.Sqrt(vectorKNX * vectorKNX + vectorKNY * vectorKNY);

            // 计算单位向量（方向向量）
            double unitVectorMKX = vectorMKX / lengthMK;
            double unitVectorMKY = vectorMKY / lengthMK;

            double unitVectorKNX = vectorKNX / lengthKN;
            double unitVectorKNY = vectorKNY / lengthKN;

            // 计算 M' 的坐标（从 K 点向 M 方向移动 1 个单位）
            Point2D MPrime = new Point2D(K.X + unitVectorMKX * 1,K.Y + unitVectorMKY * 1);

            // 计算 N' 的坐标（从 K 点向 N 方向移动 1 个单位）
            Point2D NPrime = new Point2D(K.X + unitVectorKNX * 1,K.Y + unitVectorKNY * 1);

            return (MPrime, NPrime);
        }

        // 计算正方形四个顶点 A、B、C、D 的坐标
        public static void CalculateSquareVertices(Point2D M, Point2D N, Point2D K, double sideLength, out Point2D A, out Point2D B, out Point2D C, out Point2D D)
        {
            // 计算向量 MN
            double vectorMN_X = N.X - M.X;
            double vectorMN_Y = N.Y - M.Y;

            // 计算向量 MN 的长度
            double lengthMN = Math.Sqrt(vectorMN_X * vectorMN_X + vectorMN_Y * vectorMN_Y);

            // 计算单位向量（方向与 MN 一致，长度为 1）
            double unitVector_X = vectorMN_X / lengthMN;
            double unitVector_Y = vectorMN_Y / lengthMN;

            // 计算向量 AB（长度为边长，方向与 MN 一致）
            double vectorAB_X = unitVector_X * sideLength;
            double vectorAB_Y = unitVector_Y * sideLength;

            // 计算向量 AD（垂直于 AB，顺时针旋转 90 度，长度为边长）
            // 顺时针旋转 90 度的变换：(x, y) -> (y, -x)
            double vectorAD_X = unitVector_Y * sideLength;
            double vectorAD_Y = -unitVector_X * sideLength;

            // 计算点 A 的坐标：O 是正方形中点，A 相对于 O 的位置是 (-AB/2 - AD/2)
            A = new Point2D(Math.Round(K.X - vectorAB_X / 2 - vectorAD_X / 2, 4), Math.Round(K.Y - vectorAB_Y / 2 - vectorAD_Y / 2, 4));
            // 计算点 B 的坐标：A 加上向量 AB
            B = new Point2D(Math.Round(A.X + vectorAB_X, 4), Math.Round(A.Y + vectorAB_Y, 4));
            // 计算点 C 的坐标：B 加上向量 AD
            C = new Point2D(Math.Round(B.X + vectorAD_X, 4), Math.Round(B.Y + vectorAD_Y, 4));
            // 计算点 D 的坐标：A 加上向量 AD
            D = new Point2D(Math.Round(A.X + vectorAD_X, 4), Math.Round(A.Y + vectorAD_Y, 4));
        }
        /// <summary>
        /// 使用 shoelace 公式计算任意简单四边形的面积。
        /// 要求输入的四个点按顺时针或逆时针顺序排列。
        /// </summary>
        /// <param name="A">四边形顶点 A</param>
        /// <param name="B">四边形顶点 B</param>
        /// <param name="C">四边形顶点 C</param>
        /// <param name="D">四边形顶点 D</param>
        /// <returns>四边形的面积（double 类型）</returns>
        public static double CalculateQuadrilateralArea(Point2D A, Point2D B, Point2D C, Point2D D)
        {
            // shoelace 公式的核心计算
            // 面积 = 1/2 * | (x₁y₂ + x₂y₃ + x₃y₄ + x₄y₁) - (y₁x₂ + y₂x₃ + y₃x₄ + y₄x₁) |

            double sum1 = A.X * B.Y + B.X * C.Y + C.X * D.Y + D.X * A.Y;
            double sum2 = A.Y * B.X + B.Y * C.X + C.Y * D.X + D.Y * A.X;

            // 取绝对值后除以 2，得到最终面积
            double area = Math.Abs(sum1 - sum2) / 2.0;

            return area;
        }
        /// <summary>
        /// 将DataGridView导出到Excel,然后将放在arrcoor数组里的ABCD的坐标也导出到Excel
        /// </summary>
        /// <param name="sheetName"></param>
        /// <param name="dataGridView"></param>
        /// <param name="arrcoor"></param>
        public static void PutOutExcel(string sheetName, DataGridView dataGridView, double[,] arrcoor)
        {
            Excel.Application xlApp = null;
            Excel.Workbook xlWorkBook = null;
            Excel.Worksheet xlWorkSheet = null;

            bool keepExcelOpen = false; // ✅ 声明在try外面，默认false（异常时默认关闭Excel）
            try
            {
                xlApp = new Excel.Application();
                if (xlApp == null)
                {
                    MessageBox.Show("无法启动Excel，可能没有安装Excel或者安装不正确。");
                    return;
                }
                // 基础设置：关闭弹窗，提升导出速度
                xlApp.Visible = false;
                xlApp.DisplayAlerts = false;
                xlWorkBook = xlApp.Workbooks.Add(Type.Missing);
                xlWorkSheet = (Excel.Worksheet)xlWorkBook.Sheets["Sheet1"];
                xlWorkSheet.Name = sheetName;
                // 导出数据
                object[,] data = DataGridViewHelper.PutOutArr(dataGridView, dataGridView.Columns.Count);                
                ExcelHelper.SetCellValue(xlWorkSheet, 1, 1, Global.Config.ProInf.ProjName);// 工程名称
                ExcelHelper.SetCellValue(xlWorkSheet, 1, 8, "计算人：");// 计算人
                ExcelHelper.SetCellValue(xlWorkSheet, 1, 9, Global.Username);// 计算人
                ExcelHelper.SetCellValue(xlWorkSheet, 1, 10, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));// 计算人
                //主体数据
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 1, data.GetLength(0), data.GetLength(1), data);//从第2行第1列单元格开始，给其后方的data.GetLength(0)行、data.GetLength(1)列单元格赋值二维数组data。
                // 坐标数据
                ExcelHelper.SetRangeValue(xlWorkSheet, 4, 14, arrcoor.GetLength(0), arrcoor.GetLength(1), arrcoor);//从第2行第1列单元格开始，给其后方的data.GetLength(0)行、data.GetLength(1)列单元格赋值二维数组data。
                ExcelHelper.SetBordersLine(xlWorkSheet, "A2:V" + (data.GetLength(0)+1), Excel.XlLineStyle.xlContinuous);// 设置边框
                // 表头数据
                List<string> TowerBaseHead_01 = new List<string> {"A腿坐标X", "A腿坐标Y", "B腿坐标X", "B腿坐标Y","C腿坐标X", "C腿坐标Y", "D腿坐标X", "D腿坐标Y", "占地面积(m2)"};
                ExcelHelper.SetRangeValue(xlWorkSheet, 2, 14, 1, 9, TowerBaseHead_01.ToArray());
                // 导出完成，显示Excel
                MessageBox.Show("导出成功！", "操作成功", MessageBoxButtons.OK, MessageBoxIcon.Information);
                
                keepExcelOpen = true; // 标记保留Excel
                xlApp.Visible = true;
                xlApp.DisplayAlerts = true; // 恢复Excel默认配置
            }
            catch (Exception ex)
            {
                MessageBox.Show($"操作失败：{ex.Message}", "错误提示", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                if (xlApp != null) { try { xlApp.DisplayAlerts = true; } catch { } }

                // 2. 关闭工作簿+释放（核心）
                if (xlWorkBook != null && !keepExcelOpen) // 仅非保留场景关闭
                {
                    try { xlWorkBook.Close(false); }
                    catch { }
                    ExcelHelper.ReleaseObject(xlWorkBook);
                }
                if (xlApp != null && !keepExcelOpen) // 仅非保留场景退出
                {
                    try { xlApp.Quit(); }
                    catch { }
                    ExcelHelper.ReleaseObject(xlApp);
                }

                // 关键修改：仅在关闭Excel时，执行统一释放（避免重复释放+保留时不释放）
                if (!keepExcelOpen)
                {
                    // 4. 释放所有COM对象（按“子→父”顺序）
                    ExcelHelper.ReleaseObject(xlWorkSheet);
                    ExcelHelper.ReleaseObject(xlWorkBook);
                    ExcelHelper.ReleaseObject(xlApp);
                }

                // 5. 置空所有变量（切断托管引用）
                xlWorkSheet = null;
                xlWorkBook = null;
                xlApp = null;

                // 关键修改：仅在关闭Excel时执行GC（保留时不执行，避免干扰）
                if (!keepExcelOpen)
                {
                    // 5. 强制垃圾回收（双层回收确保COM对象彻底释放）
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            }
        }
  
        private bool CheckDataGridView()
        {
            bool jud_TowerDesignNumber = false;//杆塔编号
            bool jud_CenterX = false;//塔位中心坐标X
            bool jud_CenterY = false;//塔位中心坐标Y
            bool jud_HalfSidelengthA = false;//A腿半根开mm
            bool jud_HalfSidelengthB = false;//B腿半根开mm
            bool jud_HalfSidelengthC = false;//C腿半根开mm"
            bool jud_HalfSidelengthD = false;//D腿半根开mm
            bool jud_PillarSidelengthA = false;//A腿立柱边长mm
            bool jud_PillarSidelengthB = false;//B腿立柱边长mm
            bool jud_PillarSidelengthC = false;//A腿立柱边长mm
            bool jud_PillarSidelengthD = false;//B腿立柱边长mm
            bool jud_BaseExtendedDistance = false;//A腿立柱边长mm
            bool jud_FSuspensionTower = false;//是F塔吗

            // 禁用视觉样式以确保自定义颜色生效
            DG_TowerBase.EnableHeadersVisualStyles = false;

            for (int i = 0; i < DG_TowerBase.Rows.Count; i++)
            {
                object cellValue = DG_TowerBase.Rows[i].Cells[0].Value;
                if (MathLibrary.IsNullOrEmpty(cellValue))// 杆塔编号，如果为空
                { 
                    DG_TowerBase.Rows[i].Cells[0].Style.BackColor = Color.Red;// 设置背景色为红色
                    jud_TowerDesignNumber = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[0].Style.BackColor = Color.White; }// 如果修改好后再次检查符合要求的话，得去掉红色，所以这句是必须的

                cellValue = DG_TowerBase.Rows[i].Cells[1].Value;//塔位中心坐标X，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[1].Style.BackColor = Color.Red;
                    jud_CenterX = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[1].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[2].Value;//塔位中心坐标Y，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[2].Style.BackColor = Color.Red;
                    jud_CenterY = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[2].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[3].Value;//塔位中心坐标X，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[3].Style.BackColor = Color.Red;
                    jud_HalfSidelengthA = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[3].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[4].Value;//塔位中心坐标Y，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[4].Style.BackColor = Color.Red;
                    jud_HalfSidelengthB = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[4].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[5].Value;//塔位中心坐标X，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[5].Style.BackColor = Color.Red;
                    jud_HalfSidelengthC = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[5].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[6].Value;//塔位中心坐标Y，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[6].Style.BackColor = Color.Red;
                    jud_HalfSidelengthD = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[6].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[7].Value;//塔位中心坐标X，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[7].Style.BackColor = Color.Red;
                    jud_PillarSidelengthA = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[7].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[8].Value;//塔位中心坐标Y，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[8].Style.BackColor = Color.Red;
                    jud_PillarSidelengthB = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[8].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[9].Value;//塔位中心坐标X，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[9].Style.BackColor = Color.Red;
                    jud_PillarSidelengthC = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[9].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[10].Value;//塔位中心坐标Y，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[10].Style.BackColor = Color.Red;
                    jud_PillarSidelengthD = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[10].Style.BackColor = Color.White; }

                cellValue = DG_TowerBase.Rows[i].Cells[11].Value;//塔位中心坐标X，如果不是数字（为空已包含在内）
                if (!TowerLoad.IsNumeric(cellValue.ToString()))
                {
                    DG_TowerBase.Rows[i].Cells[11].Style.BackColor = Color.Red;
                    jud_BaseExtendedDistance = true;
                }
                else
                { DG_TowerBase.Rows[i].Cells[11].Style.BackColor = Color.White; }

            }

            if (DG_TowerBase.Rows[0].Cells[12].Value.ToString() == "是")//一头一尾不允许有F直线塔，不然不知道起点从哪算。
            {
                DG_TowerBase.Rows[0].Cells[12].Style.BackColor = Color.Red;
                jud_FSuspensionTower = true;
            }
            else
            { DG_TowerBase.Rows[0].Cells[12].Style.BackColor = Color.White; }

            if (DG_TowerBase.Rows[DG_TowerBase.Rows.Count - 1].Cells[12].Value.ToString() == "是")
            {
                DG_TowerBase.Rows[DG_TowerBase.Rows.Count - 1].Cells[12].Style.BackColor = Color.Red;
                jud_FSuspensionTower = true;
            }
            else
            { DG_TowerBase.Rows[DG_TowerBase.Rows.Count - 1].Cells[12].Style.BackColor = Color.White; }

            if (jud_TowerDesignNumber == true)
            {
                DG_TowerBase.Columns[0].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[0].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_CenterX == true)
            {
                DG_TowerBase.Columns[1].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[1].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_CenterY == true)
            {
                DG_TowerBase.Columns[2].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[2].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_HalfSidelengthA == true)
            {
                DG_TowerBase.Columns[3].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[3].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            if (jud_HalfSidelengthB == true)
            {
                DG_TowerBase.Columns[4].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[4].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            if (jud_HalfSidelengthC == true)
            {
                DG_TowerBase.Columns[5].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[5].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            if (jud_HalfSidelengthD == true)
            {
                DG_TowerBase.Columns[6].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[6].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            if (jud_PillarSidelengthA == true)
            {
                DG_TowerBase.Columns[7].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[7].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            if (jud_PillarSidelengthB == true)
            {
                DG_TowerBase.Columns[8].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[8].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_PillarSidelengthC == true)
            {
                DG_TowerBase.Columns[9].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[9].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_PillarSidelengthD == true)
            {
                DG_TowerBase.Columns[10].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[10].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            if (jud_BaseExtendedDistance == true)
            {
                DG_TowerBase.Columns[11].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[11].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色
            if (jud_FSuspensionTower == true)
            {
                DG_TowerBase.Columns[12].HeaderCell.Style.BackColor = Color.Red; // 设置背景颜色为红色
            }
            else
            { DG_TowerBase.Columns[12].HeaderCell.Style.BackColor = Color.LightGreen; }  // 设置背景颜色为绿色

            bool isAllValid =  jud_TowerDesignNumber|| jud_CenterX || jud_CenterY 
                || jud_HalfSidelengthA || jud_HalfSidelengthB || jud_HalfSidelengthC || jud_HalfSidelengthD 
                || jud_PillarSidelengthA || jud_PillarSidelengthB || jud_PillarSidelengthC || jud_PillarSidelengthD 
                || jud_BaseExtendedDistance || jud_FSuspensionTower;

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

        private void 注意事项ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string processFormName = "注意事项";
            string lblProcess =
                $"1.本程序使用坐标为平面坐标，不支持经纬度坐标计算。" +
                $"\r\n" +
                $"\r\n2.本程序无法计算第1基和最后1基杆塔的塔基数据，且第1基和最后1基杆塔不允许是F直线塔，如需计算则需补充其相邻的杆塔坐标。" +
                $"\r\n" +
                $"\r\n3.本程序支持对F直线塔进行塔基坐标的计算，需提供F直线塔的塔位中心坐标(非该塔所在位置的线路中心线坐标)。" +
                $"\r\n" +
                $"\r\n4.本程序默认F耐张塔仍位于线路中心线下，因此不用特殊考虑。" +
                $"\r\n" +
                $"\r\n5.导入的塔基数据格式必须为“.xls”“.xlsx”或“.xlsm”，其中必须有名为“塔基数据表”的工作表，且表头行内容必须与本界面中【塔基数据】表头行完全一致。";

            FormHelper.FormVis(processFormName, lblProcess);// 调用FormHelper类的方法创建新窗体并显示
        }

        private void 塔基坐标示意图ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // 固定文件名
            string targetFileName = "塔基坐标示意图1.pdf";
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
                pdfForm.Text = "塔基坐标示意图";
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
  
    }
}

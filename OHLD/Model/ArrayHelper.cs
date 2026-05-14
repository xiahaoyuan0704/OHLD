using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    class ArrayHelper
    {

        /// <summary>
        /// 获取 object 型二维数组指定列的所有不重复值
        /// 如果该列全部为空，则返回空数组
        /// </summary>
        /// <param name="columnIndex">指定列索引</param>
        /// <param name="array">object 型二维数组</param>
        /// <returns>不重复值的 object 数组</returns>
        public static object[] GetDistinctColumnFrom2DArray(object[,] array, int columnIndex)
        {
            HashSet<object> distinctValues = new HashSet<object>();
            int rowCount = array.GetLength(0);

            for (int i = 0; i < rowCount; i++)
            {
                object value = array[i, columnIndex];

                // 只保留非空值
                if (!MathLibrary.IsNullOrEmpty(value) )
                    distinctValues.Add(value);
            }

            return distinctValues.ToArray();
        }

        /// <summary>
        /// 筛选从excel导出的二维数组指定列的不重复项，返回string数组（过滤空值/空白字符串），注意二维数组必须是从1开始的。
        /// </summary>
        /// <param name="cols">目标列索引</param>
        /// <param name="dataARR">Excel读取的二维数组</param>
        /// <returns>不重复的非空字符串数组</returns>
        public static string[] GetDistinctColumnARR(int cols, object[,] dataARR)
        {
            int rows = dataARR.GetLength(0);
            int columns = dataARR.GetLength(1);

            if (rows <= 1 || columns <= 1)
            {
                return new string[0];
            }

            HashSet<string> uniqueValues = new HashSet<string>();

            for (int i = 2; i <= rows; i++)
            {
                object valueObj = dataARR[i, cols];
                string valueStr = valueObj?.ToString() ?? "";

                // 过滤空值：仅添加非空、非空白的字符串
                if (!string.IsNullOrWhiteSpace(valueStr))
                {
                    uniqueValues.Add(valueStr);
                }
            }

            string[] result = new string[uniqueValues.Count];
            uniqueValues.CopyTo(result);
            return result;
        }

    }
}

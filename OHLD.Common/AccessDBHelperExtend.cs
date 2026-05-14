using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Reflection;
using System.Text;

namespace OHLD.Common
{
    /// <summary>
    /// 拓展类
    /// </summary>
    public static class AccessDBHelperExtend
    {


        //public static T ToSingleModel<T>(this DataTable data) where T : new()
        //{
        //    if (data.Rows.Count == 0) return default(T);
        //    else
        //    {
        //        Random random = new Random();
        //        int randomIndex = random.Next(0, data.Rows.Count);
        //        DataTable tempDt = data.Clone();
        //        tempDt.ImportRow(data.Rows[randomIndex]);
        //        return tempDt.GetList<T>(null, true).Single();
        //    }
        //}
        #region------------------------datatable转对象------------------------




        /// <summary>
        /// DataTable通过反射获取单个像
        /// </summary>
        public static T ToSingleModel<T>(this DataTable data) where T : new()
        {
            if (data.Rows.Count == 0) return default(T);
            else
            {
                if (data.Rows.Count > 1)
                {

                    T t1 = data.GetList<T>(null, true).First();
                    return t1;
                }
                T t = data.GetList<T>(null, true).Single();
                return t;
            }

        }


        /// <summary>
        /// DataTable通过反射获取单个像
        /// <param name="prefix">前缀</param>
        /// <param name="ignoreCase">是否忽略大小写，默认不区分</param>
        /// </summary>
        public static T ToSingleModel<T>(this DataTable data, string prefix, bool ignoreCase = true) where T : new()
        {
            T t = data.GetList<T>(prefix, ignoreCase).Single();
            return t;
        }

        /// <summary>
        /// DataTable通过反射获取多个对像
        /// </summary>
        /// <typeparam name="type"></typeparam>
        /// <param name="type"></param>
        /// <returns></returns>
        public static List<T> ToListModel<T>(this DataTable data) where T : new()
        {
            List<T> t = data.GetList<T>(null, true);
            return t;
        }


        /// <summary>
        /// DataTable通过反射获取多个对像
        /// </summary>
        /// <param name="prefix">前缀</param>
        /// <param name="ignoreCase">是否忽略大小写，默认不区分</param>
        /// <returns></returns>
        private static List<T> ToListModel<T>(this DataTable data, string prefix, bool ignoreCase = true) where T : new()
        {
            List<T> t = data.GetList<T>(prefix, ignoreCase);
            return t;
        }






        private static List<T> GetList_first<T>(this DataTable data, string prefix, bool ignoreCase = true) where T : new()
        {
            List<T> t = new List<T>();
            int columnscount = data.Columns.Count;
            if (ignoreCase)
            {
                for (int i = 0; i < columnscount; i++)
                    data.Columns[i].ColumnName = data.Columns[i].ColumnName.ToUpper();
            }
            try
            {
                var properties = new T().GetType().GetProperties();

                var rowscount = data.Rows.Count;
                for (int i = 0; i < rowscount; i++)
                {
                    var model = new T();
                    foreach (var p in properties)
                    {
                        var keyName = prefix + p.Name + "";
                        if (ignoreCase)
                            keyName = keyName.ToUpper();
                        for (int j = 0; j < columnscount; j++)
                        {
                            var sanitizedColumnName = System.Text.RegularExpressions.Regex.Replace(data.Columns[j].ColumnName, @"\s", "");

                            if (sanitizedColumnName.Equals(keyName, StringComparison.OrdinalIgnoreCase) && data.Rows[i][j] != null)
                            {
                                string pval = data.Rows[i][j].ToString();
                                if (!string.IsNullOrEmpty(pval))
                                {
                                    try
                                    {
                                        // We need to check whether the property is NULLABLE
                                        if (p.PropertyType.IsGenericType && p.PropertyType.GetGenericTypeDefinition() == typeof(Nullable<>))
                                        {
                                            p.SetValue(model, Convert.ChangeType(data.Rows[i][j], p.PropertyType.GetGenericArguments()[0]), null);
                                        }
                                        else
                                        {
                                            p.SetValue(model, Convert.ChangeType(data.Rows[i][j], p.PropertyType), null);
                                        }
                                    }
                                    catch (Exception x)
                                    {
                                        throw x;
                                    }
                                }
                                break;
                            }
                        }
                    }
                    t.Add(model);
                }
            }
            catch (Exception ex)
            {
                throw ex;
            }


            return t;
        }
        private static List<T> GetList<T>(this DataTable data, string prefix, bool ignoreCase = true) where T : new()//夏浩源发来
        {
            List<T> t = new List<T>();
            int columnscount = data.Columns.Count;

            // 🔧 修改：清理列名时，不仅转大写，还去除所有非字母数字下划线的隐形字符（解决字段名隐形差异）
            if (ignoreCase)
            {
                for (int i = 0; i < columnscount; i++)
                {
                    // 去除空格、零宽字符、全角符号等非关键字符，只保留字母、数字、下划线
                    string cleanColName = System.Text.RegularExpressions.Regex.Replace(data.Columns[i].ColumnName, @"[^\w_]", "");
                    data.Columns[i].ColumnName = cleanColName.ToUpper();
                }
            }

            try
            {
                var properties = new T().GetType().GetProperties();
                var rowscount = data.Rows.Count;

                for (int i = 0; i < rowscount; i++)
                {
                    var model = new T();
                    foreach (var p in properties)
                    {
                        // 🔧 修改：清理属性名（和列名清理规则一致），避免属性名含隐形字符
                        string cleanPropName = System.Text.RegularExpressions.Regex.Replace(p.Name, @"[^\w_]", "");
                        var keyName = prefix + cleanPropName; // 拼接前缀（保留原有逻辑，仅清理属性名）

                        if (ignoreCase)
                            keyName = keyName.ToUpper();

                        for (int j = 0; j < columnscount; j++)
                        {
                            var sanitizedColumnName = data.Columns[j].ColumnName; // 列名已提前清理，无需重复处理

                            // 🔧 修改：1. 简化匹配逻辑（已提前统一大小写和清理字符）；2. 优先判断DBNull（避免null判断遗漏）
                            if (sanitizedColumnName.Equals(keyName) && data.Rows[i][j] != DBNull.Value)
                            {
                                var cellValue = data.Rows[i][j]; // 直接用原始值，不转字符串（避免0/0.0被误判为空）

                                try
                                {
                                    object valueToSet;
                                    Type targetType = p.PropertyType;

                                    // 🔧 新增：增强类型转换容错（支持 decimal/double ↔ int/double 互转）
                                    if (targetType.IsGenericType && targetType.GetGenericTypeDefinition() == typeof(Nullable<>))
                                    {
                                        targetType = targetType.GetGenericArguments()[0]; // 拿到可空类型的基础类型

                                        // 可空类型转换：处理数据库 decimal/double → 可空int/double
                                        valueToSet = ConvertToTargetType(cellValue, targetType);
                                    }
                                    else
                                    {
                                        // 非可空类型转换：同上
                                        valueToSet = ConvertToTargetType(cellValue, targetType);
                                    }

                                    p.SetValue(model, valueToSet, null);

                                    // 🔧 新增：调试日志（可选，方便排查问题，后续可删除）
                                    System.Diagnostics.Debug.WriteLine($"属性[{p.Name}]赋值成功：值={cellValue} → 目标类型={targetType} → 结果={valueToSet}");
                                }
                                catch (Exception x)
                                {
                                    // 🔧 修改：输出详细错误日志（方便定位问题），不直接throw（避免整体映射失败）
                                    System.Diagnostics.Debug.WriteLine($"属性[{p.Name}]赋值失败：字段名={sanitizedColumnName}，值={cellValue}，目标类型={p.PropertyType}，错误={x.Message}");
                                }
                                break;
                            }
                        }
                    }
                    t.Add(model);
                }
            }
            catch (Exception ex)
            {
                throw ex;
            }
            return t;
        }

        // 🔧 新增：独立的类型转换方法（增强容错，统一处理常见类型互转）
        private static object ConvertToTargetType(object sourceValue, Type targetType)
        {
            // 处理 decimal ↔ double/int
            if (sourceValue is decimal decimalVal)
            {
                if (targetType == typeof(double))
                    return Convert.ToDouble(decimalVal);
                if (targetType == typeof(int))
                    return Convert.ToInt32(decimalVal);
            }
            // 处理 double ↔ int
            else if (sourceValue is double doubleVal)
            {
                if (targetType == typeof(int))
                    return Convert.ToInt32(doubleVal);
            }
            // 处理 int ↔ double
            else if (sourceValue is int intVal)
            {
                if (targetType == typeof(double))
                    return Convert.ToDouble(intVal);
            }

            // 其他类型按原有逻辑转换
            return Convert.ChangeType(sourceValue, targetType);
        }
        private static List<T> GetList_third<T>(this DataTable data, string prefix, bool ignoreCase = true) where T : new()
        {
            List<T> t = new List<T>();
            if (data.Rows.Count == 0) return t;

            // 优化1：用字典存储“清理后的列名→列对象”，避免循环匹配（同时清理所有隐形字符）
            Dictionary<string, DataColumn> columnDict = new Dictionary<string, DataColumn>();
            foreach (DataColumn col in data.Columns)
            {
                // 清理：去除所有非字母数字下划线的字符（包括零宽字符、全角空格）
                string cleanColName = System.Text.RegularExpressions.Regex.Replace(col.ColumnName, @"[^\w_]", "");
                if (ignoreCase) cleanColName = cleanColName.ToUpperInvariant();
                if (!columnDict.ContainsKey(cleanColName))
                    columnDict[cleanColName] = col;
            }

            var properties = typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance); // 明确获取公共实例属性

            foreach (DataRow row in data.Rows)
            {
                var model = new T();
                foreach (var prop in properties)
                {
                    // 优化2：同样清理属性名的隐形字符，确保和列名一致
                    string cleanPropName = System.Text.RegularExpressions.Regex.Replace(prop.Name, @"[^\w_]", "");
                    if (ignoreCase) cleanPropName = cleanPropName.ToUpperInvariant();

                    // 匹配列名
                    if (columnDict.TryGetValue(cleanPropName, out DataColumn col))
                    {
                        var cellValue = row[col];
                        if (cellValue == DBNull.Value) continue; // 只跳过数据库空值

                        try
                        {
                            // 优化3：增强数据转换容错（支持Decimal→double、int→double等）
                            object valueToSet;
                            Type targetType = prop.PropertyType.IsNullableType()
                                ? prop.PropertyType.GetGenericArguments()[0]
                                : prop.PropertyType;

                            // 处理常见类型转换（比如数据库Decimal转double）
                            if (cellValue is decimal decimalVal)
                            {
                                valueToSet = Convert.ToDouble(decimalVal);
                            }
                            else if (cellValue is int intVal)
                            {
                                valueToSet = Convert.ToDouble(intVal);
                            }
                            else
                            {
                                valueToSet = Convert.ChangeType(cellValue, targetType);
                            }

                            prop.SetValue(model, valueToSet, null);
                            // 调试：打印赋值成功的日志
                            System.Diagnostics.Debug.WriteLine($"属性[{prop.Name}]赋值成功，值：{valueToSet}");
                        }
                        catch (Exception ex)
                        {
                            // 详细错误日志（方便排查）
                            System.Diagnostics.Debug.WriteLine($"属性[{prop.Name}]赋值失败：数据库值={cellValue}，值类型={cellValue.GetType()}，目标类型={prop.PropertyType}，错误={ex.Message}");
                        }
                    }
                    else
                    {
                        // 调试：打印未匹配到列的属性（如果两个weight字段出现在这里，说明字段名还是不匹配）
                        System.Diagnostics.Debug.WriteLine($"属性[{prop.Name}]未找到匹配的数据库列（清理后属性名：{cleanPropName}）");
                    }
                }
                t.Add(model);
            }
            return t;
        }

        // 辅助扩展方法：判断是否为可空类型
        public static bool IsNullableType(this Type type)
        {
            return type.IsGenericType && type.GetGenericTypeDefinition() == typeof(Nullable<>);
        }


        #endregion
    }
}

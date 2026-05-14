using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD.Model.Structure
{ 
    /// <summary>
    /// 导地线参数表
    /// </summary>
    public class Conductor
    {
        /// <summary>
        /// 电线型号
        /// </summary>
        public string name { get; set; }
        /// <summary>
        /// 截面积(mm^2)
        /// </summary>
        public double area { get; set; }
        /// <summary>
        ///  直径(mm)
        /// </summary>
        public double diameter { get; set; }
        /// <summary>
        /// 额定拉断力(N) 
        /// </summary>
        public double RTS { get; set; }
        /// <summary>
        /// 单位重量(kg/m)
        /// </summary>
        public double weight { get; set; }
        /// <summary>
        /// 弹性系数(N/mm^2)
        /// </summary>
        public double elas { get; set; }
        /// <summary>
        /// 线膨胀系数(1/℃)
        /// </summary>
        public double alpha { get; set; }
        /// <summary>
        /// 降温值(℃）
        /// </summary>
        public double coolvalue { get; set; }
        /// <summary>
        /// 新线系数
        /// </summary>
        public double linef { get; set; }
        /// <summary>
        /// 防舞增重系数
        /// </summary>
        public double dancingCoff { get; set; }
        /// <summary>
        /// 电线类别
        /// </summary>
        public string category { get; set; }


        //无参构造函数
        public Conductor()
        {
        }

        //构造函数
        public Conductor(string name, double area, double diameter, double RTS, double weight, double elas, double alpha, double coolvalue, double linef, double dancingCoff, string category)
        {
            this.name = name;
            this.area = area;
            this.diameter = diameter;
            this.RTS = RTS;
            this.weight = weight;
            this.elas = elas;
            this.alpha = alpha;
            this.coolvalue = coolvalue;
            this.linef = linef;
            this.dancingCoff = dancingCoff;
            this.category = category;
        }

        public static string ColumnCHName(string fieldName)
        {
            switch (fieldName)
            {
                case "name": return "型号";
                case "area": return "截面积(mm^2)";
                case "diameter": return "直径(mm)";
                case "RTS": return "额定拉断力(N)";
                case "weight": return "单位质量(kg/m)";
                case "elas": return "弹性系数(N/mm^2)";
                case "alpha": return "温度膨胀系数(1/℃)";
                case "coolvalue": return "新线降温值(℃)";
                case "linef": return "新线系数";
                case "dancingCoff": return "防舞增重系数";
                case "category": return "电线类别";
            }
            return null;
        }
        public static string ColumnReAS(string[] columns)
        {
            if (columns == null)
            {
                columns = new string[] { "name", "area", "diameter", "RTS", "weight", "elas", "alpha", "coolvalue", "linef", "dancingCoff", "category" };
            }
            List<string> asArr = new List<string>();
            foreach (string c in columns)
            {
                string reName = ColumnCHName(c);
                if (reName != null)
                {
                    asArr.Add("[" + c + "] AS [" + reName + "]");
                }
            }
            return string.Join(",", asArr);
        }
    }
}

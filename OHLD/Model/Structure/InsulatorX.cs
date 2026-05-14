using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// 绝缘子参数，周贺增补
    /// </summary>
    public class InsulatorX
    {
        /// <summary>
        /// 类型
        /// </summary>
        public string Type { get; set; }

        /// <summary>
        /// 材质
        /// </summary>
        public string Material { get; set; }

        /// <summary>
        /// 型号
        /// </summary>
        public string Model { get; set; }

        /// <summary>
        /// 名称
        /// </summary>
        public string Name { get; set; }

        /// <summary>
        /// 直流or交流
        /// </summary>
        public string ACorDC { get; set; }
        /// <summary>
        /// 电压等级
        /// </summary>
        public string voltage { get; set; }
        /// <summary>
        /// 破坏负荷kN
        /// </summary>
        public double DestroyLoad { get; set; }

        /// <summary>
        /// 单片质量kg
        /// </summary>
        public double Weight { get; set; }

        /// <summary>
        /// 直径mm
        /// </summary>
        public string Diameter { get; set; }

        /// <summary>
        /// 结构高度mm
        /// </summary>
        public double StructuralHeight { get; set; }

        /// <summary>
        /// 爬电距离mm/kV
        /// </summary>
        public double CreepDistance { get; set; }

        /// <summary>
        /// 连接标记
        /// </summary>
        public string CouplingSize { get; set; }
        /// <summary>
        /// 均压环外径，低压端
        /// </summary>
        public double EqualizingRingDiameter_L { get; set; }
        /// <summary>
        /// 均压环外径，高压端
        /// </summary>
        public double EqualizingRingDiameter_H { get; set; }
        /// <summary>
        /// 单片受风面积m2
        /// </summary>
        public double WindReceivedArea { get; set; }

        public InsulatorX()
        { 
        }

        public InsulatorX(string _Type, string _Material, string _Model, string _Name, string _ACorDC,
            string _voltage, double _DestroyLoad, double _Weight, string _Diameter, double _StructuralHeight,
            double _CreepDistance, string _CouplingSize, double _EqualizingRingDiameter_L, double _EqualizingRingDiameter_H, double _WindReceivedArea)
        {
            this.Type = _Type;
            this.Material = _Material;
            this.Model = _Model;
            this.Name = _Name;
            this.ACorDC = _ACorDC;
            this.voltage = _voltage;
            this.DestroyLoad = _DestroyLoad;
            this.Weight = _Weight;
            this.Diameter = _Diameter;
            this.StructuralHeight = _StructuralHeight;
            this.CreepDistance = _CreepDistance;
            this.CouplingSize = _CouplingSize;
            this.EqualizingRingDiameter_L = _EqualizingRingDiameter_L;
            this.EqualizingRingDiameter_H = _EqualizingRingDiameter_H;
            this.WindReceivedArea = _WindReceivedArea;
        }

        public static string ColumnCHName(string columnName)
        {
            switch (columnName)
            {
                case "Type": return "类型";
                case "Material": return "材质";
                case "Model": return "型号";
                case "Name": return "名称";
                case "ACorDC": return "交流或直流";
                case "voltage": return "电压等级";
                case "DestroyLoad": return "破坏负荷(kN)";
                case "Weight": return "质量(kg)";
                case "Diameter": return "盘径(mm)";
                case "StructuralHeight": return "结构高度(mm)";
                case "CreepDistance": return "爬距(mm/kV)";
                case "CouplingSize": return "连接标记";
                case "EqualizingRingDiameter_L": return "低压侧均压环外径(mm)";
                case "EqualizingRingDiameter_H": return "高压侧均压环外径(mm)";
                case "WindReceivedArea": return "受风面积(m2)";

            }
            return null;
        }
        public static string ColumnReAS(string[] columns)
        {
            if (columns == null)
            {
                columns = new string[] { "Type", "Material", "Model", "Name", "ACorDC",
                "DestroyLoad", "Weight", "Diameter", "StructuralHeight", "CreepDistance",
                "CouplingSize", "EqualizingRingDiameter_L", "EqualizingRingDiameter_H", "WindReceivedArea"};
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


using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// 杆塔尺寸参数
    /// </summary>
    public class TowerParameter
    {
        /// <summary>
        /// 电压等级
        /// </summary>
        public string Voltage { get; set; }
        /// <summary>
        /// 杆塔模块
        /// </summary>
        public string TowerModule { get; set; }
        /// <summary>
        /// 杆塔名称
        /// </summary>
        public string TowerName { get; set; }
        /// <summary>
        /// 杆塔型号
        /// </summary>
        public string TowerNameID { get; set; }
        /// <summary>
        /// 杆塔类型：直线1、耐张2、门架3
        /// </summary>
        public int TowerType { get; set; }
        /// <summary>
        /// 呼高(m)
        /// </summary>
        public double H { get; set; }
        /// <summary>
        /// 水平档距(m)
        /// </summary>
        public double Lh { get; set; }
        /// <summary>
        /// 垂直档距(m) 
        /// </summary>
        public double Lv { get; set; }
        /// <summary>
        /// 最大档距(m)
        /// </summary>
        public double MaxSpan { get; set; }
        /// <summary>
        /// 最小转角(°) 
        /// </summary>
        public double MinAngleDegree { get; set; }
        /// <summary>
        /// 最大转角(°) 
        /// </summary>
        public double MaxAngleDegree { get; set; }

        /// <summary>
        /// 塔重(kg)
        /// </summary>
        public double Weight { get; set; }

        /// <summary>
        /// Kv值 
        /// </summary>
        public double Kv { get; set; }

        /// <summary>
        /// 允许摇摆角(°) 
        /// </summary>
        public double RockAngleofDesignPowerFrequency { get; set; }

        /// <summary>
        /// 内过摇摆角(°)
        /// </summary>
        public double RockAngleofDesignSwitching { get; set; }

        /// <summary>
        /// 外过摇摆角(°)  
        /// </summary>
        public double RockAngleofDesignLighting { get; set; }

        /// <summary>
        /// 下横担长度(m) 
        /// </summary>
        public double LengthofLowerCrossArm { get; set; }

        /// <summary>
        /// 导地水平距(m)
        /// </summary>
        public double Ds { get; set; }

        /// <summary>
        /// 地线支架高(m)    
        /// </summary>
        public double Dh { get; set; }

        /// <summary>
        /// 上下导线距(m)    
        /// </summary>
        public double Duppertolower { get; set; }

        /// <summary>
        /// 中下导线距(m)
        /// </summary>
        public double Dmidtolower { get; set; }

        /// <summary>
        /// 导平1垂2v3
        /// </summary>
        public string TowerHeadForm { get; set; }

        /// <summary>
        /// 导平投影dp(m)
        /// </summary>
        public double Dp { get; set; }

        /// <summary>
        /// 导垂投影dz(m)
        /// </summary>
        public double Dz { get; set; }

        /// <summary>
        /// 正面根开米(m) 
        /// </summary>
        public double FrontRootOpening { get; set; }

        /// <summary>
        /// 侧面根开米(m)
        /// </summary>
        public double SideRootOpening { get; set; }

        /// <summary>
        /// 杆塔种类 
        /// </summary>
        public string Texture { get; set; }

        /// <summary>
        /// V串YN 
        /// </summary>
        public string IsVString { get; set; }

        /// <summary>
        /// V串夹角 
        /// </summary>
        public double AngleofVString { get; set; }

        /// <summary>
        /// 导线串
        /// </summary>
        public string ConductorInsulator { get; set; }

        /// <summary>
        /// 地线串
        /// </summary>
        public string GroundWireInsulator { get; set; }

        /// <summary>
        /// 跳线串
        /// </summary>
        public string JumpingInsulator { get; set; }

        public TowerParameter(string voltage, string towerModule, string towerName, string towerNameID, int towerType, double h, double lh, double lv, double maxSpan, double minAngleDegree, double maxAngleDegree, double weight, double kv, double rockAngleofDesignPowerFrequency, double rockAngleofDesignSwitching, double rockAngleofDesignLighting, double lengthofLowerCrossArm, double ds, double dh, double duppertolower, double dmidtolower, string towerHeadForm, double dp, double dz, double frontRootOpening, double sideRootOpening, string texture, string isVString, double angleofVString, string conductorInsulator, string groundWireInsulator, string jumpingInsulator)
        {
            Voltage = voltage;
            TowerModule = towerModule;
            TowerName = towerName;
            TowerNameID = towerNameID;
            TowerType = towerType;
            H = h;
            Lh = lh;
            Lv = lv;
            MaxSpan = maxSpan;
            MinAngleDegree = minAngleDegree;
            MaxAngleDegree = maxAngleDegree;
            Weight = weight;
            Kv = kv;
            RockAngleofDesignPowerFrequency = rockAngleofDesignPowerFrequency;
            RockAngleofDesignSwitching = rockAngleofDesignSwitching;
            RockAngleofDesignLighting = rockAngleofDesignLighting;
            LengthofLowerCrossArm = lengthofLowerCrossArm;
            Ds = ds;
            Dh = dh;
            Duppertolower = duppertolower;
            Dmidtolower = dmidtolower;
            TowerHeadForm = towerHeadForm;
            Dp = dp;
            Dz = dz;
            FrontRootOpening = frontRootOpening;
            SideRootOpening = sideRootOpening;
            Texture = texture;
            IsVString = isVString;
            AngleofVString = angleofVString;
            ConductorInsulator = conductorInsulator;
            GroundWireInsulator = groundWireInsulator;
            JumpingInsulator = jumpingInsulator;
        }

        public static string ColumnCHName(string fieldName)
        {
            switch (fieldName)
            {
                case "Voltage": return "电压等级";
                case "TowerModule": return "杆塔模块";
                case "TowerName": return "杆塔名称";
                case "TowerNameID": return "杆塔型号";
                case "TowerType": return "杆塔类型";
                case "H": return "呼高(m)";
                case "Lh": return "水平档距(m)";
                case "Lv": return "垂直档距(m)";
                case "MaxSpan": return "最大档距(m)";
                case "MinAngleDegree": return "最小转角(°)";
                case "MaxAngleDegree": return "最大转角(°)";
                case "Weight": return "塔重(kg)";
                case "Kv": return "Kv值";
                case "RockAngleofDesignPowerFrequency": return "允许摇摆角(°)";
                case "RockAngleofDesignSwitching": return "内过摇摆角(°) ";
                case "RockAngleofDesignLighting": return "外过摇摆角(°)";
                case "LengthofLowerCrossArm": return "下横担长度(m)";
                case "Ds": return "导地水平距(m)";
                case "Dh": return "地线支架高(m)";
                case "Duppertolower": return "上下导线距(m)";
                case "Dmidtolower": return "中下导线距(m)";
                case "TowerHeadForm": return "导平1垂2v3";
                case "Dp": return "导平投影dp(m)";
                case "Dz": return "导垂投影dz(m)";
                case "FrontRootOpening": return "正面根开米(m)";
                case "SideRootOpening": return "侧面根开米(m)";
                case "Texture": return "杆塔种类";
                case "IsVString": return "V串YN ";
                case "AngleofVString": return "V串夹角";
                case "ConductorInsulator": return "导线串";
                case "GroundWireInsulator": return "地线串";
                case "JumpingInsulator": return "跳线串";

            }
            return null;
        }
        public static string ColumnReAS(string[] columns)
        {
            if (columns == null)
            {
                columns = new[] { "ID", "Voltage", "TowerModule", "TowerName", "TowerNameID", "TowerType", "H", "Lh", "Lv", "MaxSpan", "MinAngleDegree", "MaxAngleDegree", "Weight", "Kv", "RockAngleofDesignPowerFrequency", "RockAngleofDesignSwitching", "RockAngleofDesignLighting", "LengthofLowerCrossArm", "Ds", "Dh", "Duppertolower", "Dmidtolower", "TowerHeadForm", "Dp", "Dz", "FrontRootOpening", "SideRootOpening", "Texture", "IsVString", "AngleofVString", "ConductorInsulator", "GroundWireInsulator", "JumpingInsulator" };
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

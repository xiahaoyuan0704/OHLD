using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model.Structure
{
    public class GroundDevice
    {
        /// <summary>
        /// 类别
        /// </summary>
        public string Type { get; set; }
        /// <summary>
        /// 型号
        /// </summary>
        public string Model { get; set; }
        /// <summary>
        ///  电压等级kV
        /// </summary>
        public string Voltage { get; set; }
        /// <summary>
        /// 土壤电阻率(Ωm)
        /// </summary>
        public double SoilResistivity { get; set; }
        /// <summary>
        /// 工频电阻(Ω)
        /// </summary>
        public double Resistance { get; set; }
        /// <summary>
        /// 图文件名
        /// </summary>
        public string PictureName { get; set; }
        /// <summary>
        /// 塔基地形
        /// </summary>
        public string Terrain { get; set; }
        /// <summary>
        /// 主要尺寸H(m)
        /// </summary>
        public double Dimension_H { get; set; }
        /// <summary>
        /// 主要尺寸L(m)
        /// </summary>
        public double Dimension_L { get; set; }
        /// <summary>
        /// 主要尺寸S(m)
        /// </summary>
        public double Dimension_S { get; set; }
        /// <summary>
        /// 圆钢接地体长度(m)
        /// </summary>
        public double RoundSteelGroundingLength { get; set; }
        /// <summary>
        /// 圆钢接地体质量(kg)
        /// </summary>
        public double RoundSteelGroundingWeight { get; set; }
        /// <summary>
        /// 接地角钢长度(m)
        /// </summary>
        public double AngleSteelGroundingLength { get; set; }
        /// <summary>
        /// 接地角钢质量(kg)
        /// </summary>
        public double AngleSteelGroundingWeight { get; set; }
        /// <summary>
        /// 石墨围框与射线长度(m)
        /// </summary>
        public double GraphiteGroundingLength { get; set; }
        /// <summary>
        /// 石墨围框与射线质量(kg)
        /// </summary>
        public double GraphiteGroundingWeight { get; set; }
        /// <summary>
        /// 石墨布质量(kg)
        /// </summary>
        public double GraphiteClothWeight { get; set; }
        /// <summary>
        /// 石墨布长度(m)
        /// </summary>
        public double GraphiteClothLength { get; set; }
        /// <summary>
        /// 引下线连接件(套)
        /// </summary>
        public int DownleadConnectorNum { get; set; }
        /// <summary>
        /// 水平接地连接件(套)
        /// </summary>
        public int HorizConnectorNum { get; set; }
        /// <summary>
        /// 水平接地连接件质量(kg)
        /// </summary>
        public double HorizConnectorWeight { get; set; }
        /// <summary>
        /// 引下线长度(m)
        /// </summary>
        public double LeadLineLength { get; set; }
        /// <summary>
        /// 引下线质量(kg)
        /// </summary>
        public double LeadLineWeight { get; set; }
        /// <summary>
        /// 引下装置个数
        /// </summary>
        public int LeadDeviceNum { get; set; }
        /// <summary>
        /// 引下镀锌扁钢质量(kg)
        /// </summary>
        public double FlatSteelWeight { get; set; }
        /// <summary>
        /// 石墨接地引下线连接件质量(kg)
        /// </summary>
        public double GraphiteDownleadConnectorWeight { get; set; }

        /// <summary>
        /// 紧固件质量(kg)
        /// </summary>
        public double FastenerWeight { get; set; }
        /// <summary>
        /// 接地材料总质量(kg)
        /// </summary>
        public double TotalWeight { get; set; }
        /// <summary>
        /// 接地模块数(个)
        /// </summary>
        public double GroundingModule‌Num { get; set; }
        /// <summary>
        /// 土石方(m³)
        /// </summary>
        public double Earthwork { get; set; }
        
        //无参构造函数
        public GroundDevice()
        {
        }

        //构造函数
        public GroundDevice(string Type, string Model, string Voltage, double SoilResistivity, double Resistance, string PictureName, string Terrain, double Dimension_H, double Dimension_L, double Dimension_S,
            double RoundSteelGroundingLength, double RoundSteelGroundingWeight, double AngleSteelGroundingLength, double AngleSteelGroundingWeight, double GraphiteGroundingLength, double GraphiteGroundingWeight, double GraphiteClothWeight, double GraphiteClothLength, int DownleadConnectorNum, int HorizConnectorNum,
            double HorizConnectorWeight, double LeadLineLength, double LeadLineWeight, int LeadDeviceNum, double FlatSteelWeight, double GraphiteDownleadConnectorWeight, double FastenerWeight, double TotalWeight,int GroundingModule‌Num, double Earthwork)
        {
            this.Type = Type;
            this.Model = Model;
            this.Voltage = Voltage;
            this.SoilResistivity = SoilResistivity;
            this.Resistance = Resistance;
            this.PictureName = PictureName;
            this.Terrain = Terrain;
            this.Dimension_H = Dimension_H;
            this.Dimension_L = Dimension_L;
            this.Dimension_S = Dimension_S;
            this.RoundSteelGroundingLength = RoundSteelGroundingLength;
            this.RoundSteelGroundingWeight = RoundSteelGroundingWeight;
            this.AngleSteelGroundingLength = AngleSteelGroundingLength;
            this.AngleSteelGroundingWeight = AngleSteelGroundingWeight;
            this.GraphiteGroundingLength = GraphiteGroundingLength;
            this.GraphiteGroundingWeight = GraphiteGroundingWeight;
            this.GraphiteClothWeight = GraphiteClothWeight;
            this.GraphiteClothLength = GraphiteClothLength;
            this.DownleadConnectorNum = DownleadConnectorNum;
            this.HorizConnectorNum = HorizConnectorNum;
            this.HorizConnectorWeight = HorizConnectorWeight;
            this.LeadLineLength = LeadLineLength;
            this.LeadLineWeight = LeadLineWeight;
            this.LeadDeviceNum = LeadDeviceNum;
            this.FlatSteelWeight = FlatSteelWeight;
            this.GraphiteDownleadConnectorWeight = GraphiteDownleadConnectorWeight;
            this.FastenerWeight = FastenerWeight;
            this.TotalWeight = TotalWeight;
            this.GroundingModule‌Num = GroundingModule‌Num;
            this.Earthwork = Earthwork;
        }


    }
}


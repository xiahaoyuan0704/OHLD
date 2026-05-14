using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model.Structure
{
    public class Voltageid
   {
        /// <summary>
        /// 电压等级
        /// </summary>
        public string Voltage { get; set; }

        /// <summary>
        /// 回路数，用于杆塔荷载计算和光缆长度计算
        /// </summary>
        public int Circuit { get; set; }

        /// <summary>
        /// 每回相极数
        /// </summary>
        public int PhaseOfCircuit { get; set; }

        /// <summary>
        /// 工程中对应电压等级，最常用的导线分裂数
        /// </summary>
        public int WireSplitsNumber { get; set; }

        /// <summary>
        /// 跳线长度m
        /// </summary>
        public int TxLength { get; set; }

        /// <summary>
        /// 杆塔最高点至最下层导线横担的垂直距离
        /// </summary>
        public double TowerHead { get; set; }
        /// <summary>
        /// 取较长一侧横担长度单位m，仅用于计算光缆长度
        /// </summary>
        public double GroundArmLeng { get; set; }

        /// <summary>
        /// 线路重要等级
        /// </summary>
        public string LineType { get; set; }

        /// <summary>
        /// 常用的耐张塔 每相需要跳线金具串数
        /// </summary>
        public int Txstr { get; set; }
        /// <summary>
        /// 每串跳线重锤片重量kg
        /// </summary>
        public int TxHammerWeight { get; set; }

        /// <summary>
        /// 中导线与下导线垂直距离m，开荷载用
        /// </summary>
        public double DistanceMidToLow { get; set; }

        /// <summary>
        /// 常用的直线塔 每相需要悬垂金具串数
        /// </summary>
        public int Xcstr { get; set; }

        public Voltageid()
        {

        }

        public Voltageid(string _Voltage, int _Circuit, int _PhaseOfCircuit, int _WireSplitsNumber, int _TxLength,
            double _TowerHead, double _GroundArmLeng, string _LineType, int _Txstr, int _TxHammerWeight,
            double _DistanceMidToLow, int _Xcstr)
        {
            this.Voltage = _Voltage;
            this.Circuit = _Circuit;
            this.PhaseOfCircuit = _PhaseOfCircuit;
            this.WireSplitsNumber = _WireSplitsNumber;
            this.TxLength = _TxLength;
            this.TowerHead = _TowerHead;
            this.GroundArmLeng = _GroundArmLeng;
            this.LineType = _LineType;
            this.Txstr = _Txstr;
            this.TxHammerWeight = _TxHammerWeight;
            this.DistanceMidToLow = _DistanceMidToLow;
            this.Xcstr = _Xcstr;
        }

    }

}

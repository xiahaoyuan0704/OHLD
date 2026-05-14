using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// 张力计算返回结果
    /// </summary>
    public class ResultOfCalTension
    {
        /// <summary>
        /// 计算工况名称
        /// </summary>
        public string CondName { get; set; }
        /// <summary>
        /// 水平张力
        /// </summary>
        public double T0 { get; set; }

        /// <summary>
        /// 线各类荷载
        /// </summary>
        public UnitLoad ArrayG { get; set; }

        /// <summary>
        /// 孤立档返回最大弧垂，连续档返回无效值0
        /// </summary>
        public double fmax { get; set; }

        /// <summary>
        /// 孤立档导地线弧垂点，里程和高程构成的系列，以5米为间隔
        /// </summary>
        public List<double[]> lstPoint { get; set; }

    }
}

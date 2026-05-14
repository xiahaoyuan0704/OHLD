using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD.Model.Structure
{
    /// <summary>
     /// 计算工况
     /// </summary>
    public class CalCondition
    {
        /// <summary>
        /// 工况名称 
        /// </summary>
        public string name { get; set; }
        /// <summary>
        /// 气温(℃)  
        /// </summary>
        public double Temperature { get; set; }
        /// <summary>
        /// 风速(m/s) 
        /// </summary>
        public double WindSpeed { get; set; }
        /// <summary>
        /// 覆冰(mm) 
        /// </summary>
        public double IceValue { get; set; }


        public CalCondition(string name, double Temperature, double WindSpeed, double IceValue)
        {
            this.name = name;
            this.Temperature = Temperature;
            this.WindSpeed = WindSpeed;
            this.IceValue = IceValue;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// 导地线覆冰不平衡张力，周贺增补
    /// </summary>
    public class IceTens
    {
        /// <summary>
        /// 覆冰厚度mm
        /// </summary>
        public double IceThickness { get; set; }

        /// <summary>
        /// 冰区：轻冰区L，中冰区M，重冰区H
        /// </summary>
        public string IceArea { get; set; }

        /// <summary>
        /// 杆塔类型
        /// </summary>
        public string TowerTypeName { get; set; }

        /// <summary>
        /// 塔型编号，1代表直线塔，2代表耐张塔
        /// </summary>
        public int TowerType { get; set; }

        /// <summary>
        /// 地线断线张力百分比
        /// </summary>
        public double BWireTensionPerc { get; set; }

        /// <summary>
        /// 单导线断线张力百分比
        /// </summary>
        public double WireTensionPerc { get; set; }


        public IceTens()
        {

        }

        public IceTens(double _IceThickness, string _IceArea, string _TowerTypeName, int _TowerType,
            double _BWireTensionPerc, double _WireTensionPerc)
        {
            this.IceThickness = _IceThickness;
            this.IceArea = _IceArea;
            this.TowerTypeName = _TowerTypeName;
            this.TowerType = _TowerType;
            this.BWireTensionPerc = _BWireTensionPerc;
            this.WireTensionPerc = _WireTensionPerc;

        }

    }

}
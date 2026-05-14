using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// 导地线断线张力，周贺增补
    /// </summary>
    public class DisTens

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
        /// 地形
        /// </summary>
        public string Terrain { get; set; }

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
        public double Wire_1TensionPerc { get; set; }

        /// <summary>
        /// 双分裂导线断线张力百分比
        /// </summary>
        public double Wire_2TensionPerc { get; set; }

        /// <summary>
        /// 三分裂及以上导线断线张力百分比
        /// </summary>
        public double Wire_3MoreTensionPerc { get; set; }

        public DisTens()
        {

        }
        public DisTens(double _IceThickness, string _IceArea, string _Terrain,
                string _TowerTypeName, int _TowerType, double _BWireTensionPerc,
                double _Wire_1TensionPerc, double _Wire_2TensionPerc, double _Wire_3MoreTensionPerc)
        {
            this.IceThickness = _IceThickness;
            this.IceArea = _IceArea;
            this.Terrain = _Terrain;
            this.TowerTypeName = _TowerTypeName;
            this.TowerType = _TowerType;
            this.BWireTensionPerc = _BWireTensionPerc;
            this.Wire_1TensionPerc = _Wire_1TensionPerc;
            this.Wire_2TensionPerc = _Wire_2TensionPerc;
            this.Wire_3MoreTensionPerc = _Wire_3MoreTensionPerc;

        }

    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class TowerLegsCoor
    {
        /// <summary>
        /// 杆塔编号
        /// </summary>
        public string TowerDesignNumber { get; set; }
        /// <summary>
        /// X坐标
        /// </summary>
        public double CenterX { get; set; }
        /// <summary>
        /// Y坐标
        /// </summary>
        public double CenterY { get; set; }
        /// <summary>
        /// A腿半根开mm
        /// </summary>
        public double HalfSidelengthA { get; set; }
        /// <summary>
        /// B腿半根开mm
        /// </summary>
        public double HalfSidelengthB { get; set; }
        /// <summary>
        /// C腿半根开mm
        /// </summary>
        public double HalfSidelengthC { get; set; }
        /// <summary>
        /// D腿半根开mm
        /// </summary>
        public double HalfSidelengthD { get; set; }
        /// <summary>
        /// A腿立柱边长mm
        /// </summary>
        public double PillarSidelengthA { get; set; }
        /// <summary>
        /// B腿立柱边长mm
        /// </summary>
        public double PillarSidelengthB { get; set; }
        /// <summary>
        /// C腿立柱边长mm
        /// </summary>
        public double PillarSidelengthC { get; set; }
        /// <summary>
        /// D腿立柱边长mm
        /// </summary>
        public double PillarSidelengthD { get; set; }
        /// <summary>
        /// 塔基外缘外扩距离m
        /// </summary>
        public double BaseExtendedDistance { get; set; }
        /// <summary>
        /// 是否F直线塔
        /// </summary>
        public string FSuspensionTower { get; set; }



        public TowerLegsCoor()
        { }
        public TowerLegsCoor(string _TowerDesignNumber, double _CenterX, double _CenterY, double _HalfSidelengthA, double _HalfSidelengthB, double _HalfSidelengthC, double _HalfSidelengthD, double _PillarSidelengthA, double _PillarSidelengthB, double _PillarSidelengthC, double _PillarSidelengthD, double _BaseExtendedDistance, string _FSuspensionTower)
        {
            this.TowerDesignNumber = _TowerDesignNumber;
            this.CenterX = _CenterX;
            this.CenterY = _CenterY;
            this.HalfSidelengthA = _HalfSidelengthA;
            this.HalfSidelengthB = _HalfSidelengthB;
            this.HalfSidelengthC = _HalfSidelengthC;
            this.HalfSidelengthD = _HalfSidelengthD;
            this.PillarSidelengthA = _PillarSidelengthA;
            this.PillarSidelengthB = _PillarSidelengthB;
            this.PillarSidelengthC = _PillarSidelengthC;
            this.PillarSidelengthD = _PillarSidelengthD;
            this.BaseExtendedDistance = _BaseExtendedDistance;
            this.FSuspensionTower = _FSuspensionTower;

        }
    }
}

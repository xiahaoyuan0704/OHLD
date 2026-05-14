using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class TowerLoadTower
    {
        /// <summary>
        /// 杆塔模块
        /// </summary>
        public string TowerModule { get; set; }
        /// <summary>
        /// 杆塔模块类别
        /// </summary>
        public string TowerModuleType { get; set; }
        /// <summary>
        /// 杆塔型式
        /// </summary>
        public string TowerDesignModel { get; set; }
        /// <summary>
        /// 杆塔类型1、2
        /// </summary>
        public int? TowerType { get; set; }

        /// <summary>
        /// 呼高
        /// </summary>
        public double? PracticalH { get; set; }

        /// <summary>
        /// 规划水平档距m
        /// </summary>
        public double? PlanHs { get; set; }

        /// <summary>
        /// 规划垂直档距m
        /// </summary>
        public double? PlanVs { get; set; }

        /// <summary>
        /// 中下导线距m
        /// </summary>
        public double? WiresDisMid_Low { get; set; }

        /// <summary>
        /// 上下导线距m
        /// </summary>
        public double? WiresDisUp_Low { get; set; }

        /// <summary>
        /// 地线挂点对最上一层导线挂点的垂直距离m/即地线支架高
        /// </summary>
        public double? WiresDisGroung_Up { get; set; }

        /// <summary>
        /// 下导线相数
        /// </summary>
        public int? PhaseLowWire { get; set; }
        /// <summary>
        /// 中导线相数
        /// </summary>
        public int? PhaseMidWire { get; set; }
        /// <summary>
        /// 上导线相数
        /// </summary>
        public int? PhaseUpWire { get; set; }
        /// <summary>
        /// 地线根数
        /// </summary>
        public int? GroungWire { get; set; }


        public TowerLoadTower()
        {
        }
        public TowerLoadTower(string _TowerModule, string _TowerModuleType, string _TowerDesignModel, int _TowerType, double _PracticalH, 
            double _PlanHs, double _PlanVs, double _WiresDisMid_Low, double _WiresDisUp_Low, double _WiresDisGroung_Up,
            int _PhaseLowWire, int _PhaseMidWire, int _PhaseUpWire, int _GroungWire)//类的构造方法，在创建这个类的时候首先调用这个方法
        {
            this.TowerModule = _TowerModule;
            this.TowerModuleType = _TowerModuleType;
            this.TowerDesignModel = _TowerDesignModel;
            this.TowerType = _TowerType;
            this.PracticalH = _PracticalH;
            this.PlanHs = _PlanHs;
            this.PlanVs = _PlanVs;
            this.WiresDisMid_Low = _WiresDisMid_Low;
            this.WiresDisUp_Low = _WiresDisUp_Low;
            this.WiresDisGroung_Up = _WiresDisGroung_Up;
            this.PhaseLowWire = _PhaseLowWire;
            this.PhaseMidWire = _PhaseMidWire;
            this.PhaseUpWire = _PhaseUpWire;
            this.GroungWire = _GroungWire;
        }
    }
}

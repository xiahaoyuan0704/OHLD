using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    class TowerLoadUnbalance
    {
        /// <summary>
        /// 杆塔编号
        /// </summary>
        public string TowerDesignNumber { get; set; }

        /// <summary>
        /// 导线_不均匀冰(N/根)
        /// </summary>
        public double WireUnbalance { get; set; }
        /// <summary>
        /// 导线_三跨验冰(N/根)
        /// </summary>
        public double WireThreeCrossOver { get; set; }
        /// <summary>
        /// 导线_稀有覆冰(N/根)
        /// </summary>
        public double WireRareIce { get; set; }
        /// <summary>
        /// 地线_不均匀冰(N/根)
        /// </summary>
        public double BWireUnbalance { get; set; }
        /// <summary>
        /// 地线_三跨验冰(N/根)
        /// </summary>
        public double BWireThreeCrossOver { get; set; }
        /// <summary>
        /// 地线_稀有覆冰(N/根)
        /// </summary>
        public double BWireRareIce { get; set; }
        public TowerLoadUnbalance()
        {
        }
        public TowerLoadUnbalance(string _TowerDesignNumber, double _WireUnbalance, double _WireThreeCrossOver, double _WireRareIce, double _BWireUnbalance, double _BWireThreeCrossOver, double _BWireRareIce)//类的构造方法，在创建这个类的时候首先调用这个方法
        {
            this.TowerDesignNumber = _TowerDesignNumber;
            this.WireUnbalance = _WireUnbalance;
            this.WireThreeCrossOver = _WireThreeCrossOver;
            this.WireRareIce = _WireRareIce;
            this.BWireUnbalance = _BWireUnbalance;
            this.BWireThreeCrossOver = _BWireThreeCrossOver;
            this.BWireRareIce = _BWireRareIce;
        }
    }
}

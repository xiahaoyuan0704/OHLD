using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class Opgw
    {
        /// <summary>
        /// 最大耐张段长度m
        /// </summary>
        public int OpgwStrainsection { get; set; }

        /// <summary>
        /// 单侧地线横担长度m
        /// </summary>
        public double OpgwGroundarm { get; set; }


        /// <summary>
        /// 引下夹具间距m
        /// </summary>
        public double OpgwClamp { get; set; }

        /// <summary>
        /// 光缆线长裕度
        /// </summary>
        public double OpgwMargin { get; set; }


        /// <summary>
        /// 光缆盘号前缀
        /// </summary>
        public string OpgwName { get; set; }


        public Opgw()
        {

        }

        public Opgw(int _OpgwStrainsection, double _OpgwTowerhead, double _OpgwGroundarm,
                        double _OpgwClamp, double _OpgwMargin, string _OpgwName)
        {
            this.OpgwStrainsection = _OpgwStrainsection;
            this.OpgwGroundarm = _OpgwGroundarm;
            this.OpgwClamp = _OpgwClamp;
            this.OpgwMargin = _OpgwMargin;
            this.OpgwName = _OpgwName;
        }

    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class AntiVibrationHammer
    {
        /// <summary>
        /// 数据类型
        /// </summary>
        public string DataType { get; set; }


        /// <summary>
        /// 导线档距1
        /// </summary>
        public int WireSpan01 { get; set; }
        /// <summary>
        /// 导线档距2
        /// </summary>
        public int WireSpan02 { get; set; }
        /// <summary>
        /// 导线档距3
        /// </summary>
        public int WireSpan03 { get; set; }
        /// <summary>
        /// 导线档距4
        /// </summary>
        public int WireSpan04 { get; set; }
        /// <summary>
        /// 导线档距5
        /// </summary>
        public int WireSpan05 { get; set; }

        /// <summary>
        /// 地线档距1
        /// </summary>
        public int BWireSpan01 { get; set; }
        /// <summary>
        /// 地线档距2
        /// </summary>
        public int BWireSpan02 { get; set; }
        /// <summary>
        /// 地线档距3
        /// </summary>
        public int BWireSpan03 { get; set; }
        /// <summary>
        /// 地线档距4
        /// </summary>
        public int BWireSpan04 { get; set; }
        /// <summary>
        /// 地线档距5
        /// </summary>
        public int BWireSpan05 { get; set; }
        /// <summary>
        /// O缆档距1
        /// </summary>
        public int OWireSpan01 { get; set; }
        /// <summary>
        /// O缆档距2
        /// </summary>
        public int OWireSpan02 { get; set; }
        /// <summary>
        /// O缆档距3
        /// </summary>
        public int OWireSpan03 { get; set; }
        /// <summary>
        /// O缆档距4
        /// </summary>
        public int OWireSpan04 { get; set; }
        /// <summary>
        /// O缆档距5
        /// </summary>
        public int OWireSpan05 { get; set; }
        /// <summary>
        ///平均次档距
        /// </summary>
        public int SpacerAvgSpan { get; set; }

        public AntiVibrationHammer()
            {

            }

        public AntiVibrationHammer(int _WireSpan01, int _WireSpan02, int _WireSpan03, int _WireSpan04, int _WireSpan05,
            int _BWireSpan01, int _BWireSpan02, int _BWireSpan03, int _BWireSpan04, int _BWireSpan05,
            int _OWireSpan01, int _OWireSpan02, int _OWireSpan03, int _OWireSpan04, int _OWireSpan05,
            int _SpacerAvgSpan)

        {

            this.WireSpan01 = _WireSpan01;
            this.WireSpan02 = _WireSpan02;
            this.WireSpan03 = _WireSpan03;
            this.WireSpan04 = _WireSpan04;
            this.WireSpan05 = _WireSpan05;

            this.BWireSpan01 = _BWireSpan01;
            this.BWireSpan02 = _BWireSpan02;
            this.BWireSpan03 = _BWireSpan03;
            this.BWireSpan04 = _BWireSpan04;
            this.BWireSpan05 = _BWireSpan05;

            this.OWireSpan01 = _OWireSpan01;
            this.OWireSpan02 = _OWireSpan02;
            this.OWireSpan03 = _OWireSpan03;
            this.OWireSpan04 = _OWireSpan04;
            this.OWireSpan05 = _OWireSpan05;

            this.SpacerAvgSpan = _SpacerAvgSpan;

        }

    }
}

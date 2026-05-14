using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model.Structure
{
    public class HardwProtect
    {
        /// <summary>
        /// 类别
        /// </summary>
        public string Type { get; set; }

        /// <summary>
        /// 型号名称
        /// </summary>
        public string Model { get; set; }

        /// <summary>
        /// 适用导线
        /// </summary>
        public string ApplicableWire { get; set; }

        /// <summary>
        /// 导线分裂数
        /// </summary>
        public int WireBundle { get; set; }
        /// <summary>
        /// 导线分裂间距
        /// </summary>
        public int WireSpacing { get; set; }

        /// <summary>
        /// 质量kg
        /// </summary>
        public double Weight { get; set; }



        public HardwProtect()
        {

        }

        public HardwProtect(string _Type, string _Model, string _ApplicableWire, int _WireBundle, int _WireSpacing, double _Weight)
        {
            this.Type = _Type;
            this.Model = _Model;
            this.ApplicableWire = _ApplicableWire;
            this.WireBundle = _WireBundle;
            this.WireSpacing = _WireSpacing;
            this.Weight = _Weight;
        }
    }
}
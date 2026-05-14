using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model.Structure
{
    class HardwAdj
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
        /// 结构强度kN
        /// </summary>
        public int StructuralStrength { get; set; }

        /// <summary>
        /// 质量kg
        /// </summary>
        public double Weight { get; set; }

        /// <summary>
        /// 几档调节
        /// </summary>
        public int AdjustmentsNum { get; set; }

        /// <summary>
        /// 调长1
        /// </summary>
        public int adj1 { get; set; }

        /// <summary>
        /// 调长2
        /// </summary>
        public int adj2 { get; set; }

        /// <summary>
        /// 调长3
        /// </summary>
        public int adj3 { get; set; }

        /// <summary>
        /// 调长4
        /// </summary>
        public int adj4 { get; set; }

        /// <summary>
        /// 调长5
        /// </summary>
        public int adj5 { get; set; }

        /// <summary>
        /// 调长6
        /// </summary>
        public int adj6 { get; set; }

        /// <summary>
        /// 调长7
        /// </summary>
        public int adj7 { get; set; }

        /// <summary>
        /// 调长8
        /// </summary>
        public int adj8 { get; set; }

        /// <summary>
        /// 调长9
        /// </summary>
        public int adj9 { get; set; }

        /// <summary>
        /// 调长10
        /// </summary>
        public int adj10 { get; set; }

        /// <summary>
        /// 调长11
        /// </summary>
        public int adj11 { get; set; }

        /// <summary>
        /// 调长12
        /// </summary>
        public int adj12 { get; set; }

        /// <summary>
        /// 调长13
        /// </summary>
        public int adj13 { get; set; }

        public HardwAdj()
        {

        }

        public HardwAdj(string _Type, string _Model, int _StructuralStrength, double _Weight, int _AdjustmentsNum, 
            int _adj1,int _adj2, int _adj3, int _adj4, int _adj5, int _adj6, int _adj7, int _adj8, int _adj9, int _adj10, 
            int _adj11, int _adj12, int _adj13)
        {
            this.Type = _Type;
            this.Model = _Model;
            this.StructuralStrength = _StructuralStrength;
            this.Weight = _Weight;
            this.AdjustmentsNum = _AdjustmentsNum;
            this.adj1 = _adj1;
            this.adj2 = _adj2;
            this.adj3 = _adj3;
            this.adj4 = _adj4;
            this.adj5 = _adj5;
            this.adj6 = _adj6;
            this.adj7 = _adj7;
            this.adj8 = _adj8;
            this.adj9 = _adj9;
            this.adj10 = _adj10;
            this.adj11 = _adj11;
            this.adj12 = _adj12;
            this.adj12 = _adj13;
        }
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    class Xcstrselection_str_ins
    {
        /// <summary>
        /// 金具串型号
        /// </summary>
        public string strModel { get; set; }

        /// <summary>
        /// 金具串绝缘子材质
        /// </summary>
        public string insMaterial { get; set; }
        /// <summary>
        /// 绝缘子型号
        /// </summary>
        public string insModel { get; set; }
        /// <summary>
        /// 绝缘子数量(片/肢)
        /// </summary>
        public int insNum { get; set; }
        /// <summary>
        /// V串夹角(°)
        /// </summary>
        public double strAngle { get; set; }
        /// <summary>
        /// V串单联/I串整联强度(kN)
        /// </summary>
        public double singleStrStrength { get; set; }

        public Xcstrselection_str_ins()
        {
        }
        public Xcstrselection_str_ins(string _strModel, string _insMaterial, string _insModel, int _insNum, double _strAngle, double _singleStrStrength)//类的构造方法，在创建这个类的时候首先调用这个方法
        {
            this.strModel = _strModel;
            this.insMaterial = _insMaterial;
            this.insModel = _insModel;
            this.insNum = _insNum;
            this.strAngle = _strAngle;
            this.singleStrStrength = _singleStrStrength;
        }
    }
}

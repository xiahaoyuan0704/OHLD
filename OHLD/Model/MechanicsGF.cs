using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class MechanicsGF
    {
        /// <summary>
        /// 导线型号
        /// </summary>
        public string wirename { get; set; }

        /// <summary>
        /// 线对地平均高度
        /// </summary>
        public double Hjz0 { get; set; }

        /// <summary>
        /// 线设计安全系数
        /// </summary>
        public double fsafety { get; set; }

        /// <summary>
        /// 线平均运行张力
        /// </summary>
        public double everydaytension { get; set; }

        /// <summary>
        /// 最小代表档距
        /// </summary>
        public double ds1 { get; set; }

        /// <summary>
        /// 最大代表档距
        /// </summary>
        public double ds2 { get; set; }

        /// <summary>
        /// 计算步长
        /// </summary>
        public double dsstep { get; set; }

        /// <summary>
        /// 地线型号
        /// </summary>
        public string Bwirename { get; set; }

        /// <summary>
        /// 地线对地平均高度
        /// </summary>
        public double BHjz0 { get; set; }

        /// <summary>
        /// 导地线水平距离
        /// </summary>
        public double ls { get; set; }

        /// <summary>
        ///导地线垂直距离
        /// </summary>
        public double lh { get; set; }

        /// <summary>
        /// 导地线配合公式
        /// </summary>
        public double defines { get; set; }

        /// <summary>
        /// 线路类型
        /// </summary>
        public string LineType { get; set; }

        /// <summary>
        /// 上相导线对地平均高度
        /// </summary>
        public double Hjza { get; set; }

        /// <summary>
        /// 中相导线对地平均高度
        /// </summary>
        public double Hjzb { get; set; }

        /// <summary>
        /// 下相导线对地平均高度
        /// </summary>
        public double Hjzc { get; set; }

        /// <summary>
        /// 气象区名称
        /// </summary>
        public string Weathername { get; set; }

        /// <summary>
        /// 地面粗糙度
        /// </summary>
        public string Grh0 { get; set; }

        /// <summary>
        /// 最低架线温度
        /// </summary>
        public double T01 { get; set; }

        /// <summary>
        /// 最高架线温度
        /// </summary>
        public double T02 { get; set; }

        /// <summary>
        /// 架线温度步长
        /// </summary>
        public double Tstep { get; set; }

        /// <summary>
        /// 最大张力百分数
        /// </summary>
        public double Fbpercent { get; set; }

        /// <summary>
        /// 覆冰验算温度
        /// </summary>
        public double Fbtemp { get; set; }

        /// <summary>
        /// 覆冰验算风速
        /// </summary>
        public double Fbwind { get; set; }

        public MechanicsGF()
        {
        }

        public MechanicsGF(string _wirename, double _Hjz0, double _fsafety,double _everydaytension, double _ds1, 
                            double _ds2, double _dsstep, string _Bwirename, double _BHjz0, double _ls, 
                            double _lh, double _defines,string _LineType, double _Hjza, double _Hjzb, 
                            double _Hjzc, string _Weathername, string _Grh0,double _T01, double _T02, 
                            double _Tstep, double _Fbpercent, double _Fbtemp, double _Fbwind)//类的构造方法，在创建这个类的时候首先调用这个方法
        {
            this.wirename = _wirename;
            this.Hjz0 = _Hjz0;
            this.fsafety = _fsafety;
            this.everydaytension = _everydaytension;
            this.ds1 = _ds1;
            this.ds2 = _ds2;
            this.dsstep = _dsstep;
            this.Bwirename = _Bwirename;
            this.BHjz0 = _BHjz0;
            this.ls = _ls;
            this.lh = _lh;
            this.defines = _defines;
            this.LineType = _LineType;
            this.Hjza = _Hjza;
            this.Hjzb = _Hjzb;
            this.Hjzc = _Hjzc;
            this.Weathername = _Weathername;
            this.Grh0 = _Grh0;
            this.T01 = _T01;
            this.T02 = _T02;
            this.Tstep = _Tstep;
            this.Fbpercent = _Fbpercent;
            this.Fbtemp = _Fbtemp;
            this.Fbwind = _Fbwind;
        }






    }
}

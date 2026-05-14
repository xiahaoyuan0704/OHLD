using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class OPGWmxb
    {
        /// <summary>
        /// 杆塔编号
        /// </summary>
        public string TowerDesignNumber { get; set; }
        /// <summary>
        /// 塔型(直线1，耐张2)
        /// </summary>
        public int TowerType { get; set; }
        /// <summary>
        /// 是否设为光缆开断塔
        /// </summary>
        public string OWireSplice { get; set; }

        /// <summary>
        /// 光缆根数
        /// </summary>
        public int OWireNum { get; set; }

        /// <summary>
        /// 塔位里程(m)
        /// </summary>
        public string TowerMileage { get; set; }

        /// <summary>
        /// 杆位高程m
        /// </summary>
        public double TowerElevation { get; set; }

        /// <summary>
        /// 杆塔型式
        /// </summary>
        public string TowerModel { get; set; }
        /// <summary>
        /// 杆塔呼高m
        /// </summary>
        public double PracticalH { get; set; }

        /// <summary>
        /// 塔全高(m)
        /// </summary>
        public double TotalHeight { get; set; }

        /// <summary>
        /// 档距(m)
        /// </summary>
        public double Span { get; set; }

        /// <summary>
        /// 档内线长(m)
        /// </summary>
        public double WireLength { get; set; }
        /// <summary>
        /// 光缆型号
        /// </summary>
        public string OWireName { get; set; }

        /// <summary>
        /// 气象区名称
        /// </summary>
        public string WeatherName { get; set; }

        /// <summary>
        /// 光缆安全系数
        /// </summary>
        public double OWirefsafety { get; set; }

        /// <summary>
        /// 平均运行张力系数
        /// </summary>
        public double EverydayTension { get; set; }

        /// <summary>
        /// 光缆计算平均对地高度(m)
        /// </summary>
        public double Hjz { get; set; }

        /// <summary>
        /// 转角度数
        /// </summary>
        public string Angle { get; set; }
    /// <summary>
    /// 后金具串型
    /// </summary>
        public string OWireStr01_Type { get; set; }
        /// <summary>
        /// 后金具串数量
        /// </summary>
        public string OWireStr01_Num { get; set; }
        /// <summary>
        /// 后金具串绝缘子材质
        /// </summary>
        public string OWireStr01_insMaterial { get; set; }

        /// <summary>
        /// 后金具串绝缘子型号
        /// </summary>
        public string OWireStr01_insType { get; set; }

        /// <summary>
        /// 后金具串绝缘子每肢片数
        /// </summary>
        public int OWireStr01_insNum { get; set; }

        /// <summary>
        /// 前金具串型
        /// </summary>
        public string OWireStr02_Type { get; set; }

        /// <summary>
        /// 后金具串数量
        /// </summary>
        public string OWireStr02_Num { get; set; }

        /// <summary>
        /// 前金具串绝缘子材质
        /// </summary>
        public string OWireStr02_insMaterial { get; set; }

        /// <summary>
        /// 前金具串绝缘子型号
        /// </summary>
        public string OWireStr02_insType { get; set; }

        /// <summary>
        /// 前金具串绝缘子每肢片数
        /// </summary>
        public int OWireStr02_insNum { get; set; }


        /// <summary>
        /// 防振金具型号
        /// </summary>
        public string VibrationDamper_Type { get; set; }

        /// <summary>
        /// 塔前侧档代表档距m
        /// </summary>
        public double RulingSpan { get; set; }


        public OPGWmxb()
        {

        }

        public OPGWmxb(string _TowerDesignNumber, int _TowerType, string _OWireSplice, int _OWireNum, string _TowerMileage,
            double _TowerElevation, string _TowerModel,double _PracticalH, double _TotalHeight, double _Span,
            double _WireLength, string _OWireName, string _WeatherName, double _OWirefsafety, double _EverydayTension, 
            double _Hjz, string _Angle,
            string _OWireStr01_Type, string _OWireStr01_Num,string _OWireStr01_insMaterial, string _OWireStr01_insType, int _OWireStr01_insNum,
            string _OWireStr02_Type, string _OWireStr02_Num, string _OWireStr02_insMaterial, string _OWireStr02_insType, int _OWireStr02_insNum,
            string _VibrationDamper_Type, double _RulingSpan)
        {
            this.TowerDesignNumber = _TowerDesignNumber;
            this.TowerType = _TowerType;
            this.OWireSplice = _OWireSplice;
            this.OWireNum = _OWireNum;
            this.TowerMileage = _TowerMileage;

            this.TowerElevation = _TowerElevation;
            this.TowerModel = _TowerModel;
            this.PracticalH = _PracticalH;
            this.TotalHeight = _TotalHeight;
            this.Span = _Span;

            this.WireLength = _WireLength;
            this.OWireName = _OWireName;
            this.WeatherName = _WeatherName;
            this.OWirefsafety = _OWirefsafety;
            this.EverydayTension = _EverydayTension;

            this.Hjz = _Hjz;
            this.Angle = _Angle;
            this.OWireStr01_Type = _OWireStr01_Type;
            this.OWireStr01_Num = _OWireStr01_Num;
            this.OWireStr01_insMaterial = _OWireStr01_insMaterial;
            this.OWireStr01_insType = _OWireStr01_insType;
            this.OWireStr01_insNum = _OWireStr01_insNum;

            this.OWireStr02_Type = _OWireStr01_Type;
            this.OWireStr02_Num = _OWireStr02_Num;
            this.OWireStr02_insMaterial = _OWireStr01_insMaterial;
            this.OWireStr02_insType = _OWireStr01_insType;
            this.OWireStr02_insNum = _OWireStr01_insNum;
            this.VibrationDamper_Type = _VibrationDamper_Type;

            this.RulingSpan = _RulingSpan;
        }




    }
}

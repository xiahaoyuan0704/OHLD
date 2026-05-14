using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class TowerLoadProj
    {
        /// <summary>
        /// 杆塔编号
        /// </summary>
        public string TowerDesignNumber { get; set; }

        /// <summary>
        /// 塔型编号，1代表直线塔，2代表耐张塔
        /// </summary>
        public int TowerType { get; set; }

        /// <summary>
        /// 杆塔型式
        /// </summary>
        public string TowerDesignModel { get; set; }
        /// <summary>
        /// 杆塔呼高，单位m
        /// </summary>
        public double PracticalH { get; set; }

        /// <summary>
        /// 塔前侧档距，单位m
        /// </summary>
        public double Span { get; set; }

        /// <summary>
        /// 水平档距m
        /// </summary>
        public double Hs { get; set; }
        /// <summary>
        /// 垂直档距m
        /// </summary>
        public double Vs { get; set; }
        /// <summary>
        /// 代表档距m
        /// </summary>
        public double RulingSpan { get; set; }
        /// <summary>
        /// 气象区名称
        /// </summary>
        public string WeatherName { get; set; }
        /// <summary>
        /// 地形
        /// </summary>
        public string Terrain { get; set; }
        /// <summary>
        /// 是否为3级舞动区
        /// </summary>
        public string ThreeDance { get; set; }

        /// <summary>
        /// 是否为三跨区
        /// </summary>
        public string ThreeCrossOver { get; set; }

        /// <summary>
        /// 是否为稀有覆冰区
        /// </summary>
        public string RareIceArea { get; set; }

        /// <summary>
        /// 稀有覆冰气温
        /// </summary>
        public double RareIceArea_Temp { get; set; }

        /// <summary>
        /// 稀有覆冰风速
        /// </summary>
        public double RareIceArea_Wind { get; set; }

        /// <summary>
        /// 稀有覆冰导线冰厚mm
        /// </summary>
        public double RareIceArea_WireIceThickness { get; set; }

        /// <summary>
        /// 稀有覆冰地线冰厚mm
        /// </summary>
        public double RareIceArea_BWireIceThickness { get; set; }
        /// <summary>
        /// 导线计算平均对地高度m
        /// </summary>
        public double WireHjz { get; set; }

        /// <summary>
        /// 地线计算平均对地高度m
        /// </summary>
        public double BWireHjz { get; set; }

        /// <summary>
        /// 导线型号
        /// </summary>
        public string WireName { get; set; }

        /// <summary>
        /// 导线挂点高差m
        /// </summary>
        public double WireHeightDifference { get; set; }

        /// <summary>
        /// 导线分裂数
        /// </summary>
        public int WireBundle { get; set; }

        /// <summary>
        /// 导线安全系数
        /// </summary>
        public double Wirefsafety { get; set; }

        /// <summary>
        /// 导线平均运行张力系数
        /// </summary>
        public double WireEverydayTension { get; set; }

        /// <summary>
        /// 导线绝缘子串1型号
        /// </summary>
        public string WireStr01_Type { get; set; }

        /// <summary>
        /// 导线串1V串夹角
        /// </summary>
        public double WireStr01_Vangle { get; set; }

        /// <summary>
        /// 导线串1绝缘子材质
        /// </summary>
        public string WireStr01_insMaterial { get; set; }

        /// <summary>
        /// 导线串1绝缘子型号
        /// </summary>
        public string WireStr01_insType { get; set; }

        /// <summary>
        /// 导线串1每肢绝缘子片数
        /// </summary>
        public int WireStr01_insNum { get; set; }

        /// <summary>
        /// 导线绝缘子串2型号
        /// </summary>
        public string WireStr02_Type { get; set; }

        /// <summary>
        /// 导线串2V串夹角
        /// </summary>
        public double WireStr02_VAngle { get; set; }

        /// <summary>
        /// 导线串2绝缘子材质
        /// </summary>
        public string WireStr02_insMaterial { get; set; }

        /// <summary>
        /// 导线串2绝缘子型号
        /// </summary>
        public string WireStr02_insType { get; set; }

        /// <summary>
        /// 导线串2每肢绝缘子片数
        /// </summary>
        public int WireStr02_insNum { get; set; }

        /// <summary>
        /// 地线型号
        /// </summary>
        public string BWireName { get; set; }

        /// <summary>
        /// 地线挂点高差m
        /// </summary>
        public double BWireHeightDifference { get; set; }

        /// <summary>
        /// 地线分裂数
        /// </summary>
        public int BWireBundle { get; set; }

        /// <summary>
        /// 地线安全系数
        /// </summary>
        public double BWirefsafety { get; set; }

        /// <summary>
        /// 地线平均运行张力系数
        /// </summary>
        public double BWireEverydayTension { get; set; }

        /// <summary>
        /// 地线绝缘子串1型号
        /// </summary>
        public string BWireStr01_Type { get; set; }

        /// <summary>
        /// 地线串1绝缘子材质
        /// </summary>
        public string BWireStr01_insMaterial { get; set; }

        /// <summary>
        /// 地线串1绝缘子型号
        /// </summary>
        public string BWireStr01_insType { get; set; }

        /// <summary>
        /// 地线串1每肢绝缘子片数
        /// </summary>
        public int BWireStr01_insNum { get; set; }

        /// <summary>
        /// 地线绝缘子串2型号
        /// </summary>
        public string BWireStr02_Type { get; set; }

        /// <summary>
        /// 地线串2绝缘子类型
        /// </summary>
        public string BWireStr02_insMaterial { get; set; }

        /// <summary>
        /// 地线串2绝缘子型号
        /// </summary>
        public string BWireStr02_insType { get; set; }

        /// <summary>
        /// 地线串2每肢绝缘子片数
        /// </summary>
        public int BWireStr02_insNum { get; set; }

        /// <summary>
        /// 跳线串型号
        /// </summary>
        public string TxStr_Type { get; set; }

        /// <summary>
        /// V型跳线串夹角
        /// </summary>
        public double TxStr_VAngle { get; set; }

        /// <summary>
        /// 跳线串绝缘子材质
        /// </summary>
        public string TxStr_insMaterial { get; set; }

        /// <summary>
        /// 跳线绝缘子型号
        /// </summary>
        public string TxStr_insType  { get; set; }

        /// <summary>
        /// 跳线串绝缘子每肢片数
        /// </summary>
        public int TxStr_insNum { get; set; }

        /// <summary>
        /// 悬垂串重锤片数量
        /// </summary>
        public int XcWeightPlateNum { get; set; }

        /// <summary>
        /// 导线间隔棒数
        /// </summary>
        public int WireSpacerNum { get; set; }

        /// <summary>
        /// 后导线防振锤数
        /// </summary>
        public int WireHammerNum_Rear { get; set; }

        /// <summary>
        /// 前导线防振锤数
        /// </summary>
        public int WireHammerNum_Front { get; set; }

        /// <summary>
        /// 后地线防振锤数
        /// </summary>
        public int BwireHammerNum_Rear { get; set; }

        /// <summary>
        /// 前地线防振锤数
        /// </summary>
        public int BWireHammerNum_Front { get; set; }

        /// <summary>
        /// 转角度数
        /// </summary>
        public double LineAngle { get; set; }

        /// <summary>
        /// 后侧垂直档距m
        /// </summary>
        public double Vs_Rear { get; set; }

        /// <summary>
        /// 前侧垂直档距m
        /// </summary>
        public double Vs_Front { get; set; }

        /// <summary>
        /// 防舞增重系数%
        /// </summary>
        public double Galloping_weight { get; set; }
        public TowerLoadProj()
        {
        }

        public TowerLoadProj(string _TowerDesignNumber, int _TowerType, string _TowerDesignModel, double _PracticalH, double _Span,
                        double _Hs, double _Vs, double _RulingSpan, string _WeatherName, string _Terrain,
                        string _ThreeDance, string _ThreeCrossOver, string _RareIceArea, double _RareIceArea_Temp, double _RareIceArea_Wind,
                        double _RareIceArea_WireIceThickness, double _RareIceArea_BWireIceThickness, double _WireHjz, double _BWireHjz, string _WireName,
                        double _WireHeightDifference, int _WireBundle, double _Wirefsafety, double _WireEverydayTension, string _WireStr01_Type,
                        double _WireStr01_Vangle, string _WireStr01_insMaterial, string _WireStr01_insType, int _WireStr01_insNum, string _WireStr02_Type,
                        double _WireStr02_VAngle, string _WireStr02_insMaterial, string _WireStr02_insType, int _WireStr02_insNum, string _BWireName,
                        double _BWireHeightDifference, int _BWireBundle, double _BWirefsafety, double _BWireEverydayTension, string _BWireStr01_Type,
                        string _BWireStr01_insMaterial, string _BWireStr01_insType, int _BWireStr01_insNum, string _BWireStr02_Type, string _BWireStr02_insMaterial,
                        string _BWireStr02_insType, int _BWireStr02_insNum, string _TxStr_Type, double _TxStr_VAngle, string _TxStr_insMaterial,
                        string _TxStr_insType, int _TxStr_insNum, int _XcWeightPlateNum, int _WireSpacerNum, int _WireHammerNum_Rear,
                        int _WireHammerNum_Front, int _BwireHammerNum_Rear, int _BWireHammerNum_Front, double _LineAngle, double _Vs_Rear,
                        double _Vs_Front, double _Galloping_weight)//类的构造方法，在创建这个类的时候首先调用这个方法
        {
            this.TowerDesignNumber = _TowerDesignNumber;
            this.TowerType = _TowerType;
            this.TowerDesignModel = _TowerDesignModel;
            this.PracticalH = _PracticalH;
            this.Span = _Span;
            this.Hs = _Hs;
            this.Vs = _Vs;
            this.RulingSpan = _RulingSpan;
            this.WeatherName = _WeatherName;
            this.Terrain = _Terrain;
            this.ThreeDance = _ThreeDance;
            this.ThreeCrossOver = _ThreeCrossOver;
            this.RareIceArea = _RareIceArea;
            this.RareIceArea_Temp = _RareIceArea_Temp;
            this.RareIceArea_Wind = _RareIceArea_Wind;
            this.RareIceArea_WireIceThickness = _RareIceArea_WireIceThickness;
            this.RareIceArea_BWireIceThickness = _RareIceArea_BWireIceThickness;
            this.WireHjz = _WireHjz;
            this.BWireHjz = _BWireHjz;
            this.WireName = _WireName;
            this.WireHeightDifference = _WireHeightDifference;
            this.WireBundle = _WireBundle;
            this.Wirefsafety = _Wirefsafety;
            this.WireEverydayTension = _WireEverydayTension;
            this.WireStr01_Type = _WireStr01_Type;
            this.WireStr01_Vangle = _WireStr01_Vangle;
            this.WireStr01_insMaterial = _WireStr01_insMaterial;
            this.WireStr01_insType = _WireStr01_insType;
            this.WireStr01_insNum = _WireStr01_insNum;
            this.WireStr02_Type = _WireStr02_Type;
            this.WireStr02_VAngle = _WireStr02_VAngle;
            this.WireStr02_insMaterial = _WireStr02_insMaterial;
            this.WireStr02_insType = _WireStr02_insType;
            this.WireStr02_insNum = _WireStr02_insNum;
            this.BWireName = _BWireName;
            this.BWireHeightDifference = _BWireHeightDifference;
            this.BWireBundle = _BWireBundle;
            this.BWirefsafety = _BWirefsafety;
            this.BWireEverydayTension = _BWireEverydayTension;
            this.BWireStr01_Type = _BWireStr01_Type;
            this.BWireStr01_insMaterial = _BWireStr01_insMaterial;
            this.BWireStr01_insType = _BWireStr01_insType;
            this.BWireStr01_insNum = _BWireStr01_insNum;
            this.BWireStr02_Type = _BWireStr02_Type;
            this.BWireStr02_insMaterial = _BWireStr02_insMaterial;
            this.BWireStr02_insType = _BWireStr02_insType;
            this.BWireStr02_insNum = _BWireStr02_insNum;
            this.TxStr_Type = _TxStr_Type;
            this.TxStr_VAngle = _TxStr_VAngle;
            this.TxStr_insMaterial = _TxStr_insMaterial;
            this.TxStr_insType = _TxStr_insType;
            this.TxStr_insNum = _TxStr_insNum;
            this.XcWeightPlateNum = _XcWeightPlateNum;
            this.WireSpacerNum = _WireSpacerNum;
            this.WireHammerNum_Rear = _WireHammerNum_Rear;
            this.WireHammerNum_Front = _WireHammerNum_Front;
            this.BwireHammerNum_Rear = _BwireHammerNum_Rear;
            this.BWireHammerNum_Front = _BWireHammerNum_Front;
            this.LineAngle = _LineAngle;
            this.Vs_Rear = _Vs_Rear;
            this.Vs_Front = _Vs_Front;
            this.Galloping_weight = _Galloping_weight;
        }
    }
}

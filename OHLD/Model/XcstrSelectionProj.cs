using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class XcstrSelectionProj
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
        /// 导线计算平均对地高度m
        /// </summary>
        public double WireHjz { get; set; }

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
        /// 防舞增重系数%
        /// </summary>
        public double Galloping_weight { get; set; }
        public XcstrSelectionProj()
        {
        }

        public XcstrSelectionProj(string _TowerDesignNumber, int _TowerType, string _TowerDesignModel, double _PracticalH, double _Span,
                        double _Hs, double _Vs, double _RulingSpan, string _WeatherName, string _Terrain,
                        string _RareIceArea, double _RareIceArea_Temp, double _RareIceArea_Wind,double _RareIceArea_WireIceThickness,  double _WireHjz, 
                        string _WireName,double _WireHeightDifference, int _WireBundle, double _Wirefsafety, double _WireEverydayTension, 
                        double _Galloping_weight)//类的构造方法，在创建这个类的时候首先调用这个方法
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
            this.RareIceArea = _RareIceArea;
            this.RareIceArea_Temp = _RareIceArea_Temp;
            this.RareIceArea_Wind = _RareIceArea_Wind;
            this.RareIceArea_WireIceThickness = _RareIceArea_WireIceThickness;

            this.WireHjz = _WireHjz;
            this.WireName = _WireName;
            this.WireHeightDifference = _WireHeightDifference;
            this.WireBundle = _WireBundle;
            this.Wirefsafety = _Wirefsafety;
            this.WireEverydayTension = _WireEverydayTension;
            this.Galloping_weight = _Galloping_weight;
        }
    }
}

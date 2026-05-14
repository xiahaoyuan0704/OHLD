using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model.Structure
{
    public class InsulatorString
    {
        /// <summary>
        /// 金具串具体名称
        /// </summary>
        public string Model { get; set; }

        /// <summary>
        /// 电压等级
        /// </summary>
        public string voltage { get; set; }

        /// <summary>
        /// 适用导线型号
        /// </summary>
        public string wire { get; set; }

        /// <summary>
        /// 串型，例如耐张串、V型悬垂串、I型跳线串
        /// </summary>
        public string Type { get; set; }

        /// <summary>
        /// 图文件名
        /// </summary>
        public string PictureName { get; set; }

        /// <summary>
        /// 结构强度kN
        /// </summary>
        public double Structuralstrength { get; set; }

        /// <summary>
        /// 绝缘子材质，例如例如玻璃、合成、瓷
        /// </summary>
        public string Instype { get; set; }
        /// <summary>
        /// 联数
        /// </summary>
        public int Unitnum { get; set; }

        /// <summary>
        /// 挂点数，例如单联I串就是1个挂点，单联V串就是2个挂点
        /// </summary>
        public int Mounting_pointnum { get; set; }

        /// <summary>
        /// 导线分裂间距
        /// </summary>
        public int Wirespacing { get; set; }

        /// <summary>
        /// 联间距mm，这里指连塔端的联间距，如果是两联，指两联之间间距离，如果是平行的三联，指相邻的两联之间的距离。
        /// </summary>
        public string Unitspacing { get; set; }
        /// <summary>
        /// 国网金具串型号
        /// </summary>
        public string Stategrid_model { get; set; }
        /// <summary>
        /// 国网金具串名称
        /// </summary>
        public string Stategrid_name { get; set; }
        /// <summary>
        /// 除去均压环后质量kg
        /// </summary>
        public double Weight_nogradingring​​ { get; set; }
        /// <summary>
        /// 均压环质量kg
        /// </summary>
        public double Weight_gradingring​​ { get; set; }
        /// <summary>
        /// 总质量kg
        /// </summary>
        public double Weight { get; set; }
        /// <summary>
        /// 不含调长金具的串长或V串肢长mm
        /// </summary>
        public double Strlength_or_vstrleglength_no_adjustable { get; set; }
        /// <summary>
        /// 适用导线或地线，如果为多分裂则应写作：n*导线型号（n为分裂数）
        /// </summary>
        public string Wireorbwire { get; set; }
        /// <summary>
        /// 分裂数
        /// </summary>
        public int Splitnum { get; set; }
        /// <summary>
        /// 导线布置方式，正方形、水平双分裂、垂直双分裂等
        /// </summary>
        public string Wire_arrangement { get; set; }
        /// <summary>
        /// 每根子导线线夹数
        /// </summary>
        public int Clamp_eachwire { get; set; }
        /// <summary>
        /// 连塔金具型号，如果双联或者V串等虽为双挂点，但连塔金具相同则填写，如果V串，内外侧联塔金具不同，则填写内侧联塔金具型号
        /// </summary>
        public string Hardware_to_tower01 { get; set; }
        /// <summary>
        /// 连塔金具型号，如果V串，内外侧联塔金具不同，则填写外侧联塔金具型号
        /// </summary>
        public string Hardware_to_toweroutsidearm { get; set; }
        /// <summary>
        /// 受风面积m2
        /// </summary>
        public double Windarea { get; set; }
        /// <summary>
        /// 绝缘子上端连接金具
        /// </summary>
        public string Ins_tophardware { get; set; }
        /// <summary>
        /// 绝缘子下端连接金具
        /// </summary>
        public string Ins_lowerhardware { get; set; }
        /// <summary>
        /// 耐张串连塔端DB板型号
        /// </summary>
        public string TensionStrDB { get; set; }
        /// <summary>
        /// 耐张串调长用P板型号
        /// </summary>
        public string TensionStrP { get; set; }
        /// <summary>
        /// 耐张串PT板型号
        /// </summary>
        public string TensionStrPT { get; set; }
        /// <summary>
        /// I串DB板型号
        /// </summary>
        public string IstrDB { get; set; }
        /// <summary>
        /// I串PT板1型号
        /// </summary>
        public string IstrPT01 { get; set; }
        /// <summary>
        /// I串PT板2型号
        /// </summary>
        public string IstrPT02 { get; set; }
        /// <summary>
        /// V串内肢DB板型号
        /// </summary>
        public string VstrInsideLeg_DB { get; set; }
        /// <summary>
        /// V串外肢DB板型号
        /// </summary>
        public string VstrOutsideLeg_DB { get; set; }
        /// <summary>
        /// V串内肢PT板1型号
        /// </summary>
        public string VstrInsideLeg_PT01 { get; set; }
        /// <summary>
        /// V串内肢PT板2型号
        /// </summary>
        public string VstrInsideLeg_PT02 { get; set; }
        /// <summary>
        /// V串内肢PT板3型号
        /// </summary>
        public string VstrInsideLeg_PT03 { get; set; }
        /// <summary>
        /// V串外肢PT板1型号
        /// </summary>
        public string VstrOutsideLeg_PT01 { get; set; }
        /// <summary>
        /// V串外肢PT板2型号
        /// </summary>
        public string VstrOutsideLeg_PT02 { get; set; }
        /// <summary>
        /// V串外肢PT板3型号
        /// </summary>
        public string VstrOutsideLeg_PT03 { get; set; }
        /// <summary>
        /// V串联板挂孔间距mm
        /// </summary>
        public double VstrLinkPlateHoleSpacing { get; set; }
        /// <summary>
        /// V串联板挂孔以下至最下端子导线长度mm
        /// </summary>
        public double VstrLinkPlateHoleToWireLength { get; set; }
        /// <summary>
        /// 跳线支撑管型号
        /// </summary>
        public string TxSupportTube { get; set; }
        /// <summary>
        /// 跳线支撑管质量kg
        /// </summary>
        public double TxSupportTubeWeight { get; set; }
        /// <summary>
        /// 跳线支撑管长度m
        /// </summary>
        public double TxSupportTubeLength { get; set; }
        /// <summary>
        /// 跳线支撑管受风面积m2，不包含跳线间隔棒
        /// </summary>
        public double TxSupportTubeWindarea { get; set; }

        /// <summary>
        /// 备注
        /// </summary>
        public string remark { get; set; }
        /// <summary>
        /// 累计下载次数
        /// </summary>
        public int DownloadCount { get; set; }
        /// <summary>
        /// 型号和参数来源
        /// </summary>
        public string parasource { get; set; }

        public InsulatorString()
        {
        }

        // 修正构造函数参数类型：_Structuralstrength改为double，清理特殊字符参数
        public InsulatorString(string _Model, string _voltage, string _wire, string _Type, string _PictureName,
            double _Structuralstrength, string _Instype, int _Unitnum, int _Mounting_pointnum, int _Wirespacing,
            string _Unitspacing, string _Stategrid_model, string _Stategrid_name, double _Weight_nogradingring​​, double _Weight_gradingring​​,
            double _Weight, double _Strlength_or_vstrleglength_no_adjustable, string _Wireorbwire, int _Splitnum, string _Wire_arrangement,
            int _Clamp_eachwire, string _Hardware_to_tower01, string _Hardware_to_toweroutsidearm, double _Windarea, string _Ins_tophardware,
            string _Ins_lowerhardware, string _TensionStrDB, string _TensionStrP, string _TensionStrPT, string _IstrDB,
            string _IstrPT01, string _IstrPT02, string _VstrInsideLeg_DB, string _VstrOutsideLeg_DB, string _VstrInsideLeg_PT01,
            string _VstrInsideLeg_PT02, string _VstrInsideLeg_PT03, string _VstrOutsideLeg_PT01, string _VstrOutsideLeg_PT02, string _VstrOutsideLeg_PT03,
            double _VstrLinkPlateHoleSpacing, double _VstrLinkPlateHoleToWireLength, string _TxSupportTube, double _TxSupportTubeWeight, double _TxSupportTubeLength,
            double _TxSupportTubeWindarea, string _remark, int _DownloadCount, string _parasource)
        {
            this.Model = _Model;
            this.voltage = _voltage;
            this.wire = _wire;
            this.Type = _Type;
            this.PictureName = _PictureName;
            this.Structuralstrength = _Structuralstrength;
            this.Instype = _Instype;
            this.Unitnum = _Unitnum;
            this.Mounting_pointnum = _Mounting_pointnum;
            this.Wirespacing = _Wirespacing;
            this.Unitspacing = _Unitspacing;
            this.Stategrid_model = _Stategrid_model;
            this.Stategrid_name = _Stategrid_name;
            this.Weight_nogradingring​​ = _Weight_nogradingring​​;
            this.Weight_gradingring​​ = _Weight_gradingring​​;
            this.Weight = _Weight;
            this.Strlength_or_vstrleglength_no_adjustable = _Strlength_or_vstrleglength_no_adjustable;
            this.Wireorbwire = _Wireorbwire;
            this.Splitnum = _Splitnum;
            this.Wire_arrangement = _Wire_arrangement;
            this.Clamp_eachwire = _Clamp_eachwire;
            this.Hardware_to_tower01 = _Hardware_to_tower01;
            this.Hardware_to_toweroutsidearm = _Hardware_to_toweroutsidearm;
            this.Windarea = _Windarea;
            this.Ins_tophardware = _Ins_tophardware;
            this.Ins_lowerhardware = _Ins_lowerhardware;
            this.TensionStrDB = _TensionStrDB;
            this.TensionStrP = _TensionStrP;
            this.TensionStrPT = _TensionStrPT;
            this.IstrDB = _IstrDB;
            this.IstrPT01 = _IstrPT01;
            this.IstrPT02 = _IstrPT02;
            this.VstrInsideLeg_DB = _VstrInsideLeg_DB;
            this.VstrOutsideLeg_DB = _VstrOutsideLeg_DB;
            this.VstrInsideLeg_PT01 = _VstrInsideLeg_PT01;
            this.VstrInsideLeg_PT02 = _VstrInsideLeg_PT02;
            this.VstrInsideLeg_PT03 = _VstrInsideLeg_PT03;
            this.VstrOutsideLeg_PT01 = _VstrOutsideLeg_PT01;
            this.VstrOutsideLeg_PT02 = _VstrOutsideLeg_PT02;
            this.VstrOutsideLeg_PT03 = _VstrOutsideLeg_PT03;
            this.VstrLinkPlateHoleSpacing = _VstrLinkPlateHoleSpacing;
            this.VstrLinkPlateHoleToWireLength = _VstrLinkPlateHoleToWireLength;
            this.TxSupportTube = _TxSupportTube;
            this.TxSupportTubeWeight = _TxSupportTubeWeight;
            this.TxSupportTubeLength = _TxSupportTubeLength;
            this.TxSupportTubeWindarea = _TxSupportTubeWindarea;            
            this.remark = _remark;
            this.DownloadCount = _DownloadCount;
            this.parasource = _parasource;
        }
    }

}




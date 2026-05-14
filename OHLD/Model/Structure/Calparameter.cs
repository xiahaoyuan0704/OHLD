using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using OHLD.Common;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// 全局变量，计算公式设置中所需所有设计参数
    /// </summary>
    public class Calparameter
    {

        #region 常用配置
        private double _TxG=9.80665;
        /// <summary>
        /// 重力加速度(m/s2)
        /// </summary>
        public double TxG
        {
            get { return _TxG; }
            set { _TxG = value; INIUtils.INIWrite("常用配置", "TxG", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _TxIcedensity=0.9;
        /// <summary>
        /// 冰密度 (g/cm3)
        /// </summary>
        public double TxIcedensity
        {
            get { return _TxIcedensity; }
            set { _TxIcedensity = value; INIUtils.INIWrite("常用配置", "TxIcedensity", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private string _Grh="B";
        /// <summary>
        /// 地面粗糙度类别，默认为B
        /// </summary>
        public string Grh
        {
            get { return _Grh; }
            set { _Grh = value; INIUtils.INIWrite("常用配置", "Grh", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion


        #region 规程规范选择
        private string _CodeVersion;
        /// <summary>
        /// 规程规范版本
        /// </summary>
        public string CodeVersion
        {
            get { return _CodeVersion; }
            set { _CodeVersion = value; INIUtils.INIWrite("规程选择", "CodeVersion", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion


        #region 过牵引设置
        private double _DRlen=0.15;
        /// <summary>
        /// 导线过牵引长度(m),0.15
        /// </summary>
        public double DRlen
        {
            get { return _DRlen; }
            set { _DRlen = value; INIUtils.INIWrite("过牵引设置", "DRlen", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _BRlen=0.1;
        /// <summary>
        /// 地线过牵引长度(m),0.1
        /// </summary>
        public double BRlen
        {
            get { return _BRlen; }
            set { _BRlen = value; INIUtils.INIWrite("过牵引设置", "BRlen", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Rtemp=-10;
        /// <summary>
        /// 过牵引温度(℃),-10
        /// </summary>
        public double Rtemp
        {
            get { return _Rtemp; }
            set { _Rtemp = value; INIUtils.INIWrite("过牵引设置", "Rtemp", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion


        #region 架线起始温度
        private double _Jxt01;
        /// <summary>
        /// 架线起始温度(℃)
        /// </summary>
        public double Jxt01
        {
            get { return _Jxt01; }
            set { _Jxt01 = value; INIUtils.INIWrite("架线起始温度", "Jxt01", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Jxt02;
        /// <summary>
        /// 架线终止温度(℃)
        /// </summary>
        public double Jxt02
        {
            get { return _Jxt02; }
            set { _Jxt02 = value; INIUtils.INIWrite("架线起始温度", "Jxt02", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Jxdt0;
        /// <summary>
        /// 架线步长(℃)
        /// </summary>
        public double Jxdt0
        {
            get { return _Jxdt0; }
            set { _Jxdt0 = value; INIUtils.INIWrite("架线起始温度", "Jxdt0", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
#endregion


        #region 覆冰增大系数
        private double _Bf1;
        /// <summary>
        ///0＜覆冰≤5 覆冰增大系数
        /// </summary>
        public double Bf1
        {
            get { return _Bf1; }
            set { _Bf1 = value; INIUtils.INIWrite("覆冰增大系数", "Bf1", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Bf2;
        /// <summary>
        /// 5＜覆冰≤10覆冰增大系数
        /// </summary>
        public double Bf2
        {
            get { return _Bf2; }
            set { _Bf2 = value; INIUtils.INIWrite("覆冰增大系数", "Bf2", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Bf3;
        /// <summary>
        /// 10＜覆冰≤15覆冰增大系数
        /// </summary>
        public double Bf3
        {
            get { return _Bf3; }
            set { _Bf3 = value; INIUtils.INIWrite("覆冰增大系数", "Bf3", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Bf4;
        /// <summary>
        /// 15＜覆冰≤20覆冰增大系数
        /// </summary>
        public double Bf4
        {
            get { return _Bf4; }
            set { _Bf4 = value; INIUtils.INIWrite("覆冰增大系数", "Bf4", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Bf5;
        /// <summary>
        /// 20＜覆冰≤25覆冰增大系数
        /// </summary>
        public double Bf5
        {
            get { return _Bf5; }
            set { _Bf5 = value; INIUtils.INIWrite("覆冰增大系数", "Bf5", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Bf6;
        /// <summary>
        /// 25＜覆冰≤30覆冰增大系数
        /// </summary>
        public double Bf6
        {
            get { return _Bf6; }
            set { _Bf6 = value; INIUtils.INIWrite("覆冰增大系数", "Bf6", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Bf7;
        /// <summary>
        /// 30＜覆冰≤40覆冰增大系数
        /// </summary>
        public double Bf7
        {
            get { return _Bf7; }
            set { _Bf7 = value; INIUtils.INIWrite("覆冰增大系数", "Bf7", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Bf8;
        /// <summary>
        ///40＜覆冰≤50 覆冰增大系数
        /// </summary>
        public double Bf8
        {
            get { return _Bf8; }
            set { _Bf8 = value; INIUtils.INIWrite("覆冰增大系数", "Bf8", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }


        private double _Bf9;
        /// <summary>
        ///覆冰＞50 覆冰增大系数
        /// </summary>
        public double Bf9
        {
            get { return _Bf9; }
            set { _Bf9 = value; INIUtils.INIWrite("覆冰增大系数", "Bf9", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion


        #region 单片绝缘子覆冰重量kg
        private double _Wg1;
        /// <summary>
        ///0＜覆冰≤5 单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg1
        {
            get { return _Wg1; }
            set { _Wg1 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg1", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Wg2;
        /// <summary>
        /// 5＜覆冰≤10单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg2
        {
            get { return _Wg2; }
            set { _Wg2 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg2", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Wg3;
        /// <summary>
        /// 10＜覆冰≤15单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg3
        {
            get { return _Wg3; }
            set { _Wg3 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg3", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Wg4;
        /// <summary>
        /// 15＜覆冰≤20单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg4
        {
            get { return _Wg4; }
            set { _Wg4 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg4", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Wg5;
        /// <summary>
        /// 20＜覆冰≤25 单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg5
        {
            get { return _Wg5; }
            set { _Wg5 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg5", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Wg6;
        /// <summary>
        /// 25＜覆冰≤30 单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg6
        {
            get { return _Wg6; }
            set { _Wg6 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg6", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Wg7;
        /// <summary>
        /// 30＜覆冰≤40 单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg7
        {
            get { return _Wg7; }
            set { _Wg7 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg7", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Wg8;
        /// <summary>
        ///40＜覆冰≤50 单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg8
        {
            get { return _Wg8; }
            set { _Wg8 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg8", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }


        private double _Wg9;
        /// <summary>
        ///覆冰＞50 单片绝缘子覆冰重量kg
        /// </summary>
        public double Wg9
        {
            get { return _Wg9; }
            set { _Wg9 = value; INIUtils.INIWrite("单片绝缘子覆冰重量kg", "Wg9", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion


        #region 定位检查计算工况
        private string _SuspensionStressCalcondition;
        /// <summary>
        /// 悬挂点应力计算工况
        /// </summary>
        public string SuspensionStressCalcondition
        {
            get { return _SuspensionStressCalcondition; }
            set { _SuspensionStressCalcondition = value; INIUtils.INIWrite("定位检查计算工况", "SuspensionStressCalcondition", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private string _OverhangAngleCalcondition;
        /// <summary>
        /// 悬垂角校验计算工况
        /// </summary>
        public string OverhangAngleCalcondition
        {
            get { return _OverhangAngleCalcondition; }
            set { _OverhangAngleCalcondition = value; INIUtils.INIWrite("定位检查计算工况", "OverhangAngleCalcondition", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private string _TStringAngleCalcondition;
        /// <summary>
        /// 耐张串倒挂计算工况
        /// </summary>
        public string TStringAngleCalcondition
        {
            get { return _TStringAngleCalcondition; }
            set { _TStringAngleCalcondition = value; INIUtils.INIWrite("定位检查计算工况", "TStringAngleCalcondition", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private string _StrengthofTStringCalcondition;
        /// <summary>
        /// 耐张绝缘子串强度计算工况
        /// </summary>
        public string StrengthofTStringCalcondition
        {
            get { return _StrengthofTStringCalcondition; }
            set { _StrengthofTStringCalcondition = value; INIUtils.INIWrite("定位检查计算工况", "StrengthofTStringCalcondition", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private string _StrengthofClampCalcondition;
        /// <summary>
        /// 套壳强度校验计算工况
        /// </summary>
        public string StrengthofClampCalcondition
        {
            get { return _StrengthofClampCalcondition; }
            set { _StrengthofClampCalcondition = value; INIUtils.INIWrite("定位检查计算工况", "StrengthofClampCalcondition", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion


        #region 不均匀覆冰不平衡张力计算
        private string _Transmissionlinelevel;
        /// <summary>
        /// 线路重要性类别，关联不均匀覆冰计算、断线张力计算中覆冰率取值
        /// </summary>
        public string Transmissionlinelevel
        {
            get { return _Transmissionlinelevel; }
            set { _Transmissionlinelevel = value; INIUtils.INIWrite("不均匀覆冰不平衡张力计算", "Transmissionlinelevel", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _zlbc;
        /// <summary>
        /// 张力计算步长，各类不平衡张力计算中的一个步长值，建议取值范围为1000~2000之间的无理数，默认为1333，
        /// </summary>
        public double zlbc
        {
            get { return _zlbc; }
            set { _zlbc = value; INIUtils.INIWrite("不均匀覆冰不平衡张力计算", "zlbc", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }


        private double _Unicecoff1;
        /// <summary>
        /// 直线塔不均匀覆冰率
        /// </summary>
        public double Unicecoff1
        {
            get { return _Unicecoff1; }
            set { _Unicecoff1 = value; INIUtils.INIWrite("不均匀覆冰不平衡张力计算", "Unicecoff1", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Unicecoff2;
        /// <summary>
        /// 耐张塔不均匀覆冰率
        /// </summary>
        public double Unicecoff2
        {
            get { return _Unicecoff2; }
            set { _Unicecoff2 = value; INIUtils.INIWrite("不均匀覆冰不平衡张力计算", "Unicecoff2", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private string _UnevenTensionCalCondition;
        /// <summary>
        /// 不均匀覆冰不平衡张力计算计算工况，可以设置覆冰或无冰任意工况
        /// </summary>
        public string UnevenTensionCalCondition
        {
            get { return _UnevenTensionCalCondition; }
            set { _UnevenTensionCalCondition = value; INIUtils.INIWrite("不均匀覆冰不平衡张力计算", "UnevenTensionCalCondition", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Unicevalue;
        /// <summary>
        /// 地线覆冰增加值
        /// </summary>
        public double Unicevalue
        {
            get { return _Unicevalue; }
            set { _Unicevalue = value; INIUtils.INIWrite("不均匀覆冰不平衡张力计算", "Unicevalue", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion


        #region 脱冰间隙校验
        private string _TbCalCondition;
        /// <summary>
        /// 脱冰间隙校验覆冰温度
        /// </summary>
        public string TbCalCondition
        {
            get { return _TbCalCondition; }
            set { _TbCalCondition = value; INIUtils.INIWrite("脱冰间隙校验", "TbCalCondition", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Tbicevalue;
        /// <summary>
        /// 脱冰间隙校验地线覆冰增加值
        /// </summary>
        public double Tbicevalue
        {
            get { return _Tbicevalue; }
            set { _Tbicevalue = value; INIUtils.INIWrite("脱冰间隙校验", "Tbicevalue", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Tbicecoff1;
        /// <summary>
        /// 脱冰档覆冰率
        /// </summary>
        public double Tbicecoff1
        {
            get { return _Tbicecoff1; }
            set { _Tbicecoff1 = value; INIUtils.INIWrite("脱冰间隙校验", "Tbicecoff1", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Tbicecoff2;
        /// <summary>
        /// 未脱冰档覆冰率
        /// </summary>
        public double Tbicecoff2
        {
            get { return _Tbicecoff2; }
            set { _Tbicecoff2 = value; INIUtils.INIWrite("脱冰间隙校验", "Tbicecoff2", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion


        #region 断线不平衡张力
        private string _BreakingTensionCalcondition;
        /// <summary>
        /// '断线计算工况
        /// </summary>
        public string BreakingTensionCalcondition
        {
            get { return _BreakingTensionCalcondition; }
            set { _BreakingTensionCalcondition = value; INIUtils.INIWrite("断线不平衡张力", "BreakingTensionCalcondition", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _Dxicecoff10;
        public double Dxicecoff10
        {
            get { return _Dxicecoff10; }
            set { _Dxicecoff10 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff10", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff11;
        public double Dxicecoff11
        {
            get { return _Dxicecoff11; }
            set { _Dxicecoff11 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff11", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff12;
        public double Dxicecoff12
        {
            get { return _Dxicecoff12; }
            set { _Dxicecoff12 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff12", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff13;
        public double Dxicecoff13
        {
            get { return _Dxicecoff13; }
            set { _Dxicecoff13 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff13", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff14;
        public double Dxicecoff14
        {
            get { return _Dxicecoff14; }
            set { _Dxicecoff14 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff14", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff15;
        public double Dxicecoff15
        {
            get { return _Dxicecoff15; }
            set { _Dxicecoff15 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff15", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff16;
        public double Dxicecoff16
        {
            get { return _Dxicecoff16; }
            set { _Dxicecoff16 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff16", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff17;
        public double Dxicecoff17
        {
            get { return _Dxicecoff17; }
            set { _Dxicecoff17 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff17", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff18;
        public double Dxicecoff18
        {
            get { return _Dxicecoff18; }
            set { _Dxicecoff18 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff18", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff20;
        public double Dxicecoff20
        {
            get { return _Dxicecoff20; }
            set { _Dxicecoff20 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff20", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff21;
        public double Dxicecoff21
        {
            get { return _Dxicecoff21; }
            set { _Dxicecoff21 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff21", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }


        private double _Dxicecoff22;
        public double Dxicecoff22
        {
            get { return _Dxicecoff22; }
            set { _Dxicecoff22 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff22", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff23;
        public double Dxicecoff23
        {
            get { return _Dxicecoff23; }
            set { _Dxicecoff23 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff23", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff24;
        public double Dxicecoff24
        {
            get { return _Dxicecoff24; }
            set { _Dxicecoff24 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff24", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff25;
        public double Dxicecoff25
        {
            get { return _Dxicecoff25; }
            set { _Dxicecoff25 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff25", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff26;
        public double Dxicecoff26
        {
            get { return _Dxicecoff26; }
            set { _Dxicecoff26 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff26", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff27;
        public double Dxicecoff27
        {
            get { return _Dxicecoff27; }
            set { _Dxicecoff27 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff27", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _Dxicecoff28;
        public double Dxicecoff28
        {
            get { return _Dxicecoff28; }
            set { _Dxicecoff28 = value; INIUtils.INIWrite("断线不平衡张力", "Dxicecoff28", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion

        #region 线路类型
        private string _LineType;
        /// <summary>
        /// 线路类型
        /// </summary>
        public string LineType
        {
            get { return _LineType; }
            set { _LineType = value; INIUtils.INIWrite("线路类型", "LineType", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        #endregion

        #region 金具和绝缘子安全系数
        /// <summary>
        /// 最大使用荷载，盘形绝缘子
        /// </summary>
        private double _coffMaxload_PIns;
        /// <summary>
        /// 最大使用荷载，盘形绝缘子
        /// </summary>
        public double coffMaxload_PIns
        {
            get { return _coffMaxload_PIns; }
            set { _coffMaxload_PIns = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffMaxload_PIns", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }

        private double _coffMaxload_RIns;
        /// <summary>
        /// 最大使用荷载，棒形绝缘子，本荷载将复合绝缘子统统定义为棒型绝缘子
        /// </summary>
        public double coffMaxload_RIns
        {
            get { return _coffMaxload_RIns; }
            set { _coffMaxload_RIns = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffMaxload_RIns", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffEverydayload_Ins;
        /// <summary>
        /// 常年荷载，绝缘子
        /// </summary>
        public double coffEverydayload_Ins
        {
            get { return _coffEverydayload_Ins; }
            set { _coffEverydayload_Ins = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffEverydayload_Ins", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffLinebreakage_Ins;
        /// <summary>
        /// 断线荷载，绝缘子
        /// </summary>
        public double coffLinebreakage_Ins
        {
            get { return _coffLinebreakage_Ins; }
            set { _coffLinebreakage_Ins = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffLinebreakage_Ins", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffStrbreakage_Ins;
        /// <summary>
        /// 断联荷载，绝缘子
        /// </summary>
        public double coffStrbreakage_Ins
        {
            get { return _coffStrbreakage_Ins; }
            set { _coffStrbreakage_Ins = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffStrbreakage_Ins", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffRare_Ins;
        /// <summary>
        /// 稀有荷载，绝缘子
        /// </summary>
        public double coffRare_Ins
        {
            get { return _coffRare_Ins; }
            set { _coffRare_Ins = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffRare_Ins", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffMaxload_Hardw;
        /// <summary>
        /// 最大使用荷载，金具
        /// </summary>
        public double coffMaxload_Hardw
        {
            get { return _coffMaxload_Hardw; }
            set { _coffMaxload_Hardw = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffMaxload_Hardw", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffEverydayload_Hardw;
        /// <summary>
        /// 常年荷载，金具
        /// </summary>
        public double coffEverydayload_Hardw
        {
            get { return _coffEverydayload_Hardw; }
            set { _coffEverydayload_Hardw = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffEverydayload_Hardw", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffLinebreakage_Hardw;
        /// <summary>
        /// 断线荷载，金具
        /// </summary>
        public double coffLinebreakage_Hardw
        {
            get { return _coffLinebreakage_Hardw; }
            set { _coffLinebreakage_Hardw = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffLinebreakage_Hardw", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffStrbreakage_Hardw;
        /// <summary>
        /// 最大使用荷载，金具
        /// </summary>
        public double coffStrbreakage_Hardw
        {
            get { return _coffStrbreakage_Hardw; }
            set { _coffStrbreakage_Hardw = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffStrbreakage_Hardw", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }
        private double _coffRare_Hardw;
        public double coffRare_Hardw
        {
            get { return _coffRare_Hardw; }
            set { _coffRare_Hardw = value; INIUtils.INIWrite("金具和绝缘子安全系数", "coffRare_Hardw", value.ToString(), Path.Combine(System.Environment.CurrentDirectory, "CalParameters.ini")); }
        }



        #endregion

        public Calparameter()
        {
            Init(Path.Combine(System.IO.Directory.GetCurrentDirectory(), "CalParameters.ini"));           
        }
        public void Init(string iniFilePath)
        {
            //常用配置
            double.TryParse(INIUtils.INIRead("常用配置", "TxG", iniFilePath), out _TxG);
            double.TryParse(INIUtils.INIRead("常用配置", "TxIcedensity", iniFilePath), out _TxIcedensity);
            _Grh=INIUtils.INIRead("常用配置", "Grh", iniFilePath);

            //规程选择
            _CodeVersion= INIUtils.INIRead("规程选择", "CodeVersion", iniFilePath);

            //过牵引设置
            double.TryParse(INIUtils.INIRead("过牵引设置", "DRlen", iniFilePath), out _DRlen);
            double.TryParse(INIUtils.INIRead("过牵引设置", "BRlen", iniFilePath), out _BRlen);
            double.TryParse(INIUtils.INIRead("过牵引设置", "Rtemp", iniFilePath), out _Rtemp);

            //架线起始温度
            double.TryParse(INIUtils.INIRead("架线起始温度", "Jxt01", iniFilePath), out _Jxt01);
            double.TryParse(INIUtils.INIRead("架线起始温度", "Jxt02", iniFilePath), out _Jxt02);
            double.TryParse(INIUtils.INIRead("架线起始温度", "Jxdt0", iniFilePath), out _Jxdt0);

            //覆冰增大系数
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf1", iniFilePath), out _Bf1);
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf2", iniFilePath), out _Bf2);
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf3", iniFilePath), out _Bf3);
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf4", iniFilePath), out _Bf4);
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf5", iniFilePath), out _Bf5);
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf6", iniFilePath), out _Bf6);
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf7", iniFilePath), out _Bf7);
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf8", iniFilePath), out _Bf8);
            double.TryParse(INIUtils.INIRead("覆冰增大系数", "Bf9", iniFilePath), out _Bf9);

            //单片绝缘子覆冰重量kg
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg1", iniFilePath), out _Wg1);
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg2", iniFilePath), out _Wg2);
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg3", iniFilePath), out _Wg3);
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg4", iniFilePath), out _Wg4);
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg5", iniFilePath), out _Wg5);
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg6", iniFilePath), out _Wg6);
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg7", iniFilePath), out _Wg7);
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg8", iniFilePath), out _Wg8);
            double.TryParse(INIUtils.INIRead("单片绝缘子覆冰重量kg", "Wg9", iniFilePath), out _Wg9);

            //定位检查计算工况
            _SuspensionStressCalcondition = INIUtils.INIRead("定位检查计算工况", "SuspensionStressCalcondition", iniFilePath);
            _OverhangAngleCalcondition = INIUtils.INIRead("定位检查计算工况", "OverhangAngleCalcondition", iniFilePath);
            _TStringAngleCalcondition = INIUtils.INIRead("定位检查计算工况", "TStringAngleCalcondition", iniFilePath);
            _StrengthofTStringCalcondition = INIUtils.INIRead("定位检查计算工况", "StrengthofTStringCalcondition", iniFilePath);
            _StrengthofClampCalcondition = INIUtils.INIRead("定位检查计算工况", "StrengthofClampCalcondition", iniFilePath);

            //不均匀覆冰不平衡张力计算
            _Transmissionlinelevel = INIUtils.INIRead("不均匀覆冰不平衡张力计算", "Transmissionlinelevel", iniFilePath);
            double.TryParse(INIUtils.INIRead("不均匀覆冰不平衡张力计算", "Txzlbc", iniFilePath), out _zlbc);
            double.TryParse(INIUtils.INIRead("不均匀覆冰不平衡张力计算", "Unicecoff1", iniFilePath), out _Unicecoff1);
            double.TryParse(INIUtils.INIRead("不均匀覆冰不平衡张力计算", "Unicecoff2", iniFilePath), out _Unicecoff2);
            _UnevenTensionCalCondition = INIUtils.INIRead("不均匀覆冰不平衡张力计算", "UnevenTensionCalCondition", iniFilePath);
            double.TryParse(INIUtils.INIRead("不均匀覆冰不平衡张力计算", "Unicevalue", iniFilePath), out _Unicevalue);

            //脱冰间隙校验
            _TbCalCondition= INIUtils.INIRead("脱冰间隙校验", "TbCalCondition", iniFilePath);
            double.TryParse(INIUtils.INIRead("脱冰间隙校验", "Tbicevalue", iniFilePath), out _Tbicevalue);
            double.TryParse(INIUtils.INIRead("脱冰间隙校验", "Tbicecoff1", iniFilePath), out _Tbicecoff1);
            double.TryParse(INIUtils.INIRead("脱冰间隙校验", "Tbicecoff2", iniFilePath), out _Tbicecoff2);

            //断线不平衡张力
            _BreakingTensionCalcondition = INIUtils.INIRead("断线不平衡张力", "BreakingTensionCalcondition", iniFilePath);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff10", iniFilePath), out _Dxicecoff10);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff11", iniFilePath), out _Dxicecoff11);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff12", iniFilePath), out _Dxicecoff12);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff13", iniFilePath), out _Dxicecoff13);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff14", iniFilePath), out _Dxicecoff14); 
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff15", iniFilePath), out _Dxicecoff15);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff16", iniFilePath), out _Dxicecoff16);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff17", iniFilePath), out _Dxicecoff17);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff18", iniFilePath), out _Dxicecoff18);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff20", iniFilePath), out _Dxicecoff20);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff21", iniFilePath), out _Dxicecoff21);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff22", iniFilePath), out _Dxicecoff22);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff23", iniFilePath), out _Dxicecoff23);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff24", iniFilePath), out _Dxicecoff24);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff25", iniFilePath), out _Dxicecoff25);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff26", iniFilePath), out _Dxicecoff26);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff27", iniFilePath), out _Dxicecoff27);
            double.TryParse(INIUtils.INIRead("断线不平衡张力", "Dxicecoff28", iniFilePath), out _Dxicecoff28);
            //线路类型
            _LineType = INIUtils.INIRead("线路类型", "LineType", iniFilePath);
            //金具和绝缘子安全系数
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffMaxload_PIns", iniFilePath), out _coffMaxload_PIns);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffMaxload_RIns", iniFilePath), out _coffMaxload_RIns);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffEverydayload_Ins", iniFilePath), out _coffEverydayload_Ins);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffLinebreakage_Ins", iniFilePath), out _coffLinebreakage_Ins);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffStrbreakage_Ins", iniFilePath), out _coffStrbreakage_Ins);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffRare_Ins", iniFilePath), out _coffRare_Ins);

            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffMaxload_Hardw", iniFilePath), out _coffMaxload_Hardw);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffEverydayload_Hardw", iniFilePath), out _coffEverydayload_Hardw);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffLinebreakage_Hardw", iniFilePath), out _coffLinebreakage_Hardw);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffStrbreakage_Hardw", iniFilePath), out _coffStrbreakage_Hardw);
            double.TryParse(INIUtils.INIRead("金具和绝缘子安全系数", "coffRare_Hardw", iniFilePath), out _coffRare_Hardw);
        }
    }
}

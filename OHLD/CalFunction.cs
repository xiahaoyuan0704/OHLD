using System;
using Structure = OHLD.Model.Structure;

namespace OHLD
{
    /// <summary>
    /// 导地线力学特性计算公共方法
    /// </summary>
    class CalFunction
    {
        /// <summary>
        /// 连续档张力和荷载计算函数，返回待求工况张力值T0和对应荷载hz0
        /// </summary>
        /// <param name="wire">导线、结构体</param>
        /// <param name="weatherdbf">气象条件、结构体</param>
        /// <param name="fsafety">安全系数</param>
        /// <param name="everydaytension">年平均系数</param>
        /// <param name="lr">代表档距</param>
        /// <param name="calcond">计算工况、结构体</param>
        /// <returns>张力和单位荷载、结构体</returns>
        /// bl static Structure.ResultOfCalTension Tcalculate(Structure.Conductor wire, Structure.WeatherCondition weatherdbf, double fsafety, double everydaytension, double lr, Structure.CalCondition calcond, double Hjz02=10)
        public static Structure.ResultOfCalTension Tcalculate(Structure.Conductor wire, Structure.WeatherCondition weatherdbf, double fsafety, double everydaytension, double lr, Structure.CalCondition calcond)

        {
            Structure.ResultOfCalTension result = new Structure.ResultOfCalTension();
            double Tmax = wire.RTS * wire.linef / fsafety; //'档间安全系数下最大允许使用张力，判断控制条件
            double Tpj = wire.RTS * wire.linef * everydaytension; //'平均运行最大允许使用张力，判断控制条件
            double Hjz = weatherdbf.Hz; //'计算高度            

            double[] F = new double[4];//4种控制工况的线长系数F
            double[] hz = new double[4];//4种控制工况的单位荷载
            string[] arraykzgkname = new string[] { "最低气温", "平均气温", "最大风", "覆冰" };//  '0-3控制工况名称
            Structure.CalCondition cond;//  '定义一种气象工况变量，含工况名称、气温、风速、覆冰
            double Fmax = 0;
            int mm = 0;//控制工况序号
            for (int i = 0; i <= 3; i++)
            {
                cond = weatherdbf.getCalcond(arraykzgkname[i]);
                hz[i] = CalWireUnitLoad(wire, Hjz, cond).g0;// '求计算工况下，电线单位荷载
                if (cond.name.Equals("平均气温"))
                {
                    F[i] = lr * lr * hz[i] * hz[i] * wire.elas / 24 / Tpj / Tpj - Tpj / wire.area - wire.elas * wire.alpha * 0.000001 * cond.Temperature;
                }
                else
                {
                    F[i] = lr * lr * hz[i] * hz[i] * wire.elas / 24 / Tmax / Tmax - Tmax / wire.area - wire.elas * wire.alpha * 0.000001 * cond.Temperature;
                }
                if (i == 0)
                    Fmax = F[i];
                if (Fmax < F[i])//'求F最大值，获取控制工况
                {
                    Fmax = F[i];
                    mm = i; // '控制工况序号
                }
            }

            string kzgkname = arraykzgkname[mm];//控制工况名称
            double kzgktemperature = weatherdbf.getCalcond(kzgkname).Temperature;//控制工况温度
            result.ArrayG = CalWireUnitLoad(wire, Hjz, calcond);// '返回待求工况单位荷载值
            double hz0 = result.ArrayG.g0;// '获取待求工况的单位荷载值

            double azhi; double bzhi;
            double OC1; double OC2; double OC3; double OC4 = 0; double oc;

            if (kzgkname == "平均气温")//
            {
                oc = Tpj / wire.area;
                OC3 = Tpj / wire.area;
            }
            else
            {
                oc = Tmax / wire.area;
                OC3 = Tmax / wire.area;
            }
            OC1 = Tmax / wire.area;
            OC2 = Tmax / wire.area;

            if (calcond.name != kzgkname)
            {
                while (Math.Abs(OC1 - OC4) > 0.01)
                {
                    OC1 = OC2;
                    azhi = lr * lr * hz[mm] * hz[mm] * wire.elas / 24 / oc / oc / wire.area / wire.area - oc + wire.elas * wire.alpha * 0.000001 * (calcond.Temperature - kzgktemperature);//  '工况张力计算
                    bzhi = lr * lr * hz0 * hz0 * wire.elas / 24 / wire.area / wire.area;
                    OC2 = OC1 - (OC1 * OC1 * OC1 + azhi * OC1 * OC1 - bzhi) / (3 * OC1 * OC1 + 2 * azhi * OC1);
                    OC4 = OC2;
                }
                result.T0 = Math.Round(OC4 * wire.area, 0);
            }
            else
            {
                result.T0 = Math.Round(OC3 * wire.area, 0);
            }
            return result;
        }
        /// <summary>
        /// 连续档张力和荷载计算函数，用于荷载计算，返回待求工况张力值T0和对应荷载hz0，周贺修改
        /// </summary>
        /// <param name="wire">导线型号</param>
        /// <param name="weatherdbf">各种计算条件的数据表</param>
        /// <param name="fsafety">安全系数</param>
        /// <param name="everydaytension">平均运行张力百分比</param>
        /// <param name="lr">代表档距</param>
        /// <param name="calcond"></param>
        /// <returns></returns>
        public static Structure.ResultOfCalTension TcalculateHZ(Structure.Conductor wire, Structure.WeatherCondition weatherdbf, double fsafety, double everydaytension, double lr, Structure.CalCondition calcond, double Hjz02=10)//这里意思是：如果输入的Hjz02为其他数值则使用输入数值，如果不输入Hjz02，则默认为10。
        {
            Structure.ResultOfCalTension result = new Structure.ResultOfCalTension();
            double Tmax = wire.RTS * wire.linef / fsafety; //'档间安全系数下最大允许使用张力，判断控制条件
            double Tpj = wire.RTS * wire.linef * everydaytension; //'平均运行最大允许使用张力，判断控制条件
            double Hjz = weatherdbf.Hz; //'计算高度            

            double[] F = new double[4];//4种控制工况的线长系数F
            double[] hz = new double[4];//4种控制工况的单位荷载
            string[] arraykzgkname = new string[] { "最低气温", "平均气温", "最大风", "覆冰" };//  '0-3控制工况名称
            Structure.CalCondition cond;//  '定义一种气象工况变量，含工况名称、气温、风速、覆冰
            double Fmax = 0;
            int mm = 0;//控制工况序号
            double Calh;
            for (int i = 0; i <= 3; i++)
            {
                cond = weatherdbf.getCalcond(arraykzgkname[i]);                
                if(cond.name.Equals("最大风"))//根据安徽院对荷载规范等的理解，最大风工况折算高度，其他工况不折算，周贺修改
                {Calh = Hjz;}
                else
                { Calh = 10; }

                hz[i] = CalWireUnitLoadHZ(wire, Calh, cond).g0;// '求计算工况下，电线单位荷载，这个方法因为大风工况做了修改，周贺

                if (cond.name.Equals("平均气温"))
                {
                    F[i] = lr * lr * hz[i] * hz[i] * wire.elas / 24 / Tpj / Tpj - Tpj / wire.area - wire.elas * wire.alpha * 0.000001 * cond.Temperature;
                }
                else
                {
                    F[i] = lr * lr * hz[i] * hz[i] * wire.elas / 24 / Tmax / Tmax - Tmax / wire.area - wire.elas * wire.alpha * 0.000001 * cond.Temperature;
                }
                if (i == 0) Fmax = F[i];
                if (Fmax < F[i])//'求F最大值，获取控制工况
                {
                    Fmax = F[i];
                    mm = i; // '控制工况序号
                }
            }

            string kzgkname = arraykzgkname[mm];//控制工况名称
            double kzgktemperature = weatherdbf.getCalcond(kzgkname).Temperature;//控制工况温度

            if (calcond.name.Equals("最大风"))//根据安徽院对荷载规范等的理解，最大风工况折算高度，其他工况不折算，周贺修改
            { Calh = Hjz; }
            else
            { Calh = Hjz02; }

            result.ArrayG = CalWireUnitLoadHZ(wire, Calh, calcond);// '返回待求工况单位荷载值
            double hz0 = result.ArrayG.g0;// '获取待求工况的单位荷载值

            double azhi; double bzhi;
            double OC1; double OC2; double OC3; double OC4 = 0; double oc;

            if (kzgkname == "平均气温")//
            {
                oc = Tpj / wire.area;
                OC3 = Tpj / wire.area;
            }
            else
            {
                oc = Tmax / wire.area;
                OC3 = Tmax / wire.area;
            }
            OC1 = Tmax / wire.area;
            OC2 = Tmax / wire.area;

            if (calcond.name != kzgkname)
            {
                while (Math.Abs(OC1 - OC4) > 0.01)
                {
                    OC1 = OC2;
                    azhi = lr * lr * hz[mm] * hz[mm] * wire.elas / 24 / oc / oc / wire.area / wire.area - oc + wire.elas * wire.alpha * 0.000001 * (calcond.Temperature - kzgktemperature);//  '工况张力计算
                    bzhi = lr * lr * hz0 * hz0 * wire.elas / 24 / wire.area / wire.area;
                    OC2 = OC1 - (OC1 * OC1 * OC1 + azhi * OC1 * OC1 - bzhi) / (3 * OC1 * OC1 + 2 * azhi * OC1);
                    OC4 = OC2;
                }
                result.T0 = Math.Round(OC4 * wire.area, 0);
            }
            else
            {
                result.T0 = Math.Round(OC3 * wire.area, 0);
            }
            return result;
        }
        /// <summary>
        /// 孤立档张力计算函数，返回张力值T0，单位荷载g0
        /// </summary>
        /// <param name="span">代表档距</param>
        /// <param name="h">孤立档高差</param>
        /// <param name="weatherdbf">气象条件，结构体</param>
        /// <param name="wire">导线型号，结构体</param>
        /// <param name="subnum">导线分裂数</param>
        /// <param name="fsafety">导线安全系数</param>
        /// <param name="everydaytension">导线平均运行张力</param>
        /// <param name="Str1">绝缘子串1，结构体</param>
        /// <param name="Str2">绝缘子串2，结构体</param>
        /// <param name="calcond">计算工况，结构体</param>
        /// <param name="Rlen">过牵引长度</param>
        /// <param name="Rtemp">过牵引温度</param>
        /// <returns></returns>
        public static Structure.ResultOfCalTension TgldCalculate(double span, double h, Structure.WeatherCondition weatherdbf, Structure.Conductor wire, double subnum, double fsafety, double everydaytension, Structure.Insulator Str1, Structure.Insulator Str2, Structure.CalCondition calcond, double Rlen, double Rtemp)
        {
            Structure.ResultOfCalTension result = new Structure.ResultOfCalTension();
            double Tmj = wire.RTS * wire.linef / fsafety;// '构架允许张力，在此处等于最大使用张力Tmax
            double Tmax = wire.RTS * wire.linef / fsafety;// '导线最大允许使用张力
            double Tpj = wire.RTS * wire.linef * everydaytension; //'平均运行最大允许使用张力，判断控制条件

            double cosB = span / Math.Sqrt(span * span + h * h);// '计算高差角
            double jyzLength1 = Str1.len * cosB;// '定义绝缘子串投影下等效的串长
            double jyzLength2 = Str2.len * cosB;// '将串长投影到水平面长度            
            double Hjz = weatherdbf.Hz;//  '标准计算高度

            // 定义控制条件判断低温、平均温、大风、覆冰、过牵引五种工况下的线长系数K、张力T、温度t和Fx值
            double[] Kf = new double[5];//5种控制工况线长系数K
            double[] Tf = new double[5];//5种控制工况张力T
            double[] tempf = new double[5];//5种控制工况温度temp
            double[] Fx = new double[5];// 5种控制工况的Fx值
            string[] Arraykzgkname = new string[] { "最低气温", "平均气温", "最大风", "覆冰", "安装" };//  '0-4控制工况名称
            double Fxmax = 0; //'最大F值控制工况Fx
            int kzgk = 0;// '控制工况排序

            for (var i = 0; i <= 4; i++)
            {
                Structure.CalCondition cond;
                cond = weatherdbf.getCalcond(Arraykzgkname[i]);//  '获取计算工况:"最低气温", "平均气温", "最大风", "覆冰","安装";过牵引取安装工况线长系数
                if (i < 4)
                {
                    tempf[i] = cond.Temperature;//  '读取气象条件中的温度
                }
                else
                {
                    tempf[i] = Rtemp;// '过牵引的温度值
                }
                double dxLoad = CalWireUnitLoad(wire, Hjz, cond).g0;    //计算线荷载、串荷载、求取各工况下的长度系数Kzhi
                double str1load = CalStrUnitLoad(Str1, cond).StrG0 / subnum / jyzLength1;
                double str2load = CalStrUnitLoad(Str2, cond).StrG0 / subnum / jyzLength2;
                Kf[i] = kzhi(span, cosB, wire.area, wire.elas, dxLoad / cosB, jyzLength1, jyzLength2, str1load, str2load);
                if (cond.name.Equals("平均气温"))// Then   '年平均温
                {
                    if (Tmj > Tpj)  //Then '年平均温的最大使用张力判断
                        Tf[i] = Tpj;
                    else
                        Tf[i] = Tmj;
                }
                else
                {
                    if (Tmj > Tmax)// Then '低温、大风、覆冰、过牵引张力使用张力判断
                        Tf[i] = Tmax;
                    else
                        Tf[i] = Tmj;
                }
                if (cond.name.Equals("安装"))// '过牵引
                {
                    Fx[i] = Kf[i] / Tf[i] / Tf[i] - (Tf[i] + wire.alpha * 0.000001 * wire.elas * wire.area * tempf[i]) + wire.area * Rlen * wire.elas * cosB / (span - jyzLength1 - jyzLength2);
                }
                else
                {
                    Fx[i] = Kf[i] / Tf[i] / Tf[i] - (Tf[i] + wire.alpha * 0.000001 * wire.elas * wire.area * tempf[i]);
                }
                if (i == 0) Fxmax = Fx[i];
                if (Fxmax < Fx[i])   // '比较Fx中的最大值，获取控制工况
                {
                    Fxmax = Fx[i];
                    kzgk = i;
                }
            }

            double kzgkT = Tf[kzgk];// '控制工况张力
            double kzgkK = Kf[kzgk];// '控制工况长度系数
            double kzgktemp = tempf[kzgk];// '控制工况温度
            string kzgkname = Arraykzgkname[kzgk];// '控制工况名称

            result.ArrayG = CalWireUnitLoad(wire, Hjz, calcond); // '待求工况荷载,并返回传递参数
            double hz0 = result.ArrayG.g0;
            double ys1 = CalStrUnitLoad(Str1, calcond).StrG0 / subnum / jyzLength1;//串单位荷载的投影值
            double ys2 = CalStrUnitLoad(Str2, calcond).StrG0 / subnum / jyzLength2;
            double Kdq = kzhi(span, cosB, wire.area, wire.elas, hz0 / cosB, jyzLength1, jyzLength2, ys1, ys2);// ''待求工况K值
            // '计算待求工况的张力值
            double T0 = Math.Round(zhangli(span, cosB, wire.area, wire.elas, wire.alpha, Rlen, jyzLength1, jyzLength2, kzgkT, kzgkK, kzgktemp, Kdq, calcond.Temperature, kzgkname), 1);// '依次输入控制工况张力、控制工况K值、控制工况温度、待求工况K值、待求工况温度、控制工况
            double X0 = xzhi(span, hz0 / cosB, jyzLength1, jyzLength2, ys1, ys2);  // '求最大弧垂处距离
            double M0 = mzhi(span, hz0 / cosB, jyzLength1, jyzLength2, ys1, ys2, X0); //  '求最大弧垂处弯矩
            result.T0 = T0;
            result.fmax = M0 / T0;//孤立档最大弧垂
            return result;
        }
        /// <summary>
        /// 孤立档张力计算函数，返回张力值T0，单位荷载g0
        /// </summary>
        /// <param name="span">代表档距</param>
        /// <param name="h">孤立档高差</param>
        /// <param name="weatherdbf">气象条件，结构体</param>
        /// <param name="wire">导线型号，结构体</param>
        /// <param name="subnum">导线分裂数</param>
        /// <param name="fsafety">导线安全系数</param>
        /// <param name="everydaytension">导线平均运行张力</param>
        /// <param name="Str1">绝缘子串1，结构体</param>
        /// <param name="Str2">绝缘子串2，结构体</param>
        /// <param name="calcond">计算工况，结构体</param>
        /// <param name="Rlen">过牵引长度</param>
        /// <param name="Rtemp">过牵引温度</param>
        /// <returns></returns>
        public static Structure.ResultOfCalTension TgldCalculateHZ(double span, double h, Structure.WeatherCondition weatherdbf, Structure.Conductor wire, double subnum, double fsafety, double everydaytension, Structure.Insulator Str1, Structure.Insulator Str2, Structure.CalCondition calcond, double Rlen, double Rtemp, double Hjz02 = 10)//这里意思是：如果输入的Hjz02为其他数值则使用输入数值，如果不输入Hjz02，则默认为10。
        {
            Structure.ResultOfCalTension result = new Structure.ResultOfCalTension();
            double Tmj = wire.RTS * wire.linef / fsafety;// '构架允许张力，在此处等于最大使用张力Tmax
            double Tmax = wire.RTS * wire.linef / fsafety;// '导线最大允许使用张力
            double Tpj = wire.RTS * wire.linef * everydaytension; //'平均运行最大允许使用张力，判断控制条件

            double cosB = span / Math.Sqrt(span * span + h * h);// '计算高差角
            double jyzLength1 = Str1.len * cosB;// '定义绝缘子串投影下等效的串长
            double jyzLength2 = Str2.len * cosB;// '将串长投影到水平面长度
            double Hjz = weatherdbf.Hz;//  '标准计算高度

            // 定义控制条件判断低温、平均温、大风、覆冰、过牵引五种工况下的线长系数K、张力T、温度t和Fx值
            double[] Kf = new double[5];//5种控制工况线长系数K
            double[] Tf = new double[5];//5种控制工况张力T
            double[] tempf = new double[5];//5种控制工况温度temp
            double[] Fx = new double[5];// 5种控制工况的Fx值
            string[] Arraykzgkname = new string[] { "最低气温", "平均气温", "最大风", "覆冰", "安装" };//  '0-4控制工况名称
            double Fxmax = 0; //'最大F值控制工况Fx
            int kzgk = 0;// '控制工况排序

            double Calh;// 折算高度，周贺修改////////////////////////
            for (var i = 0; i <= 4; i++)
            {
                Structure.CalCondition cond;
                cond = weatherdbf.getCalcond(Arraykzgkname[i]);//  '获取计算工况:"最低气温", "平均气温", "最大风", "覆冰","安装";过牵引取安装工况线长系数
                if (i < 4)
                {
                    tempf[i] = cond.Temperature;//  '读取气象条件中的温度
                }
                else
                {
                    tempf[i] = Rtemp;// '过牵引的温度值
                }
                if (cond.name.Equals("最大风"))//根据安徽院对荷载规范等的理解，最大风工况折算高度，其他工况不折算，周贺修改////////////////////////
                { Calh = Hjz; }////////////////////////
                else
                { Calh = 10; }//折算高度，周贺修改////////////////////////

                double dxLoad = CalWireUnitLoadHZ(wire, Calh, cond).g0;    //计算线荷载、串荷载、求取各工况下的长度系数Kzhi，这个方法因为大风工况做了修改，周贺////////////////////////
                double str1load = CalStrUnitLoad(Str1, cond).StrG0 / subnum / jyzLength1;
                double str2load = CalStrUnitLoad(Str2, cond).StrG0 / subnum / jyzLength2;
                Kf[i] = kzhi(span, cosB, wire.area, wire.elas, dxLoad / cosB, jyzLength1, jyzLength2, str1load, str2load);
                if (cond.name.Equals("平均气温"))// Then   '年平均温
                {
                    if (Tmj > Tpj)  //Then '年平均温的最大使用张力判断
                        Tf[i] = Tpj;
                    else
                        Tf[i] = Tmj;
                }
                else
                {
                    if (Tmj > Tmax)// Then '低温、大风、覆冰、过牵引张力使用张力判断
                        Tf[i] = Tmax;
                    else
                        Tf[i] = Tmj;
                }
                if (cond.name.Equals("安装"))// '过牵引
                {
                    Fx[i] = Kf[i] / Tf[i] / Tf[i] - (Tf[i] + (wire.alpha * 0.000001 * wire.elas * wire.area * tempf[i])) + wire.area * Rlen * wire.elas * cosB / (span - jyzLength1 - jyzLength2);
                }
                else
                {
                    Fx[i] = Kf[i] / Tf[i] / Tf[i] - (Tf[i] + wire.alpha * 0.000001 * wire.elas * wire.area * tempf[i]);
                }
                if (i == 0) Fxmax = Fx[i];
                if (Fxmax < Fx[i])   // '比较Fx中的最大值，获取控制工况
                {
                    Fxmax = Fx[i];
                    kzgk = i;
                }
            }

            double kzgkT = Tf[kzgk];// '控制工况张力
            double kzgkK = Kf[kzgk];// '控制工况长度系数
            double kzgktemp = tempf[kzgk];// '控制工况温度
            string kzgkname = Arraykzgkname[kzgk];// '控制工况名称

            if (calcond.name.Equals("最大风"))//根据安徽院对荷载规范等的理解，最大风工况折算高度，其他工况不折算，周贺修改////////////////////////
            { Calh = Hjz; }////////////////////////
            else////////////////////////
            { Calh = Hjz02; }////////////////////////
            result.ArrayG = CalWireUnitLoadHZ(wire, Calh, calcond); // '待求工况荷载,并返回传递参数
            double hz0 = result.ArrayG.g0;
            double ys1 = CalStrUnitLoad(Str1, calcond).StrG0 / subnum / jyzLength1;//串单位荷载的投影值
            double ys2 = CalStrUnitLoad(Str2, calcond).StrG0 / subnum / jyzLength2;
            double Kdq = kzhi(span, cosB, wire.area, wire.elas, hz0 / cosB, jyzLength1, jyzLength2, ys1, ys2);// ''待求工况K值
            // '计算待求工况的张力值
            double T0 = Math.Round(zhangli(span, cosB, wire.area, wire.elas, wire.alpha, Rlen, jyzLength1, jyzLength2, kzgkT, kzgkK, kzgktemp, Kdq, calcond.Temperature, kzgkname), 1);// '依次输入控制工况张力、控制工况K值、控制工况温度、待求工况K值、待求工况温度、控制工况
            double X0 = xzhi(span, hz0 / cosB, jyzLength1, jyzLength2, ys1, ys2);  // '求最大弧垂处距离
            double M0 = mzhi(span, hz0 / cosB, jyzLength1, jyzLength2, ys1, ys2, X0); //  '求最大弧垂处弯矩
            result.T0 = T0;
            result.fmax = M0 / T0;//孤立档最大弧垂
            return result;
        }
        #region 孤立档简支梁计算子函数
        /// <summary>
        /// 孤立档最大弧垂处的距离函数
        /// </summary>
        /// <param name="span">档距</param>
        /// <param name="dxLoad">电线单位荷载</param>
        /// <param name="jyzLength1">绝缘子串1投影长度</param>
        /// <param name="jyzLength2">绝缘子串2投影长度</param>
        /// <param name="jyzLoad1">绝缘子串1单位荷载</param>
        /// <param name="jyzLoad2">绝缘子串2单位荷载</param>
        /// <returns></returns>
        public static double xzhi(double span, double dxLoad, double jyzLength1, double jyzLength2, double jyzLoad1, double jyzLoad2)
        {   //'依次输入档距、电线单位荷载、绝缘子串1长度、绝缘子串2长度、绝缘子串1单位荷载、绝缘子串2单位荷载
            double xzhi = 0;
            double[] b = new double[3];
            double[] dl = new double[3];
            double[] q = new double[3];
            double[] Q1 = new double[3];
            double[] P = new double[3];

            double l1 = span - jyzLength1 - jyzLength2;
            b[0] = span;
            b[1] = span - jyzLength1;
            b[2] = jyzLength2;
            P[0] = jyzLoad1;
            P[1] = dxLoad;
            P[2] = jyzLoad2;
            dl[0] = jyzLength1;
            dl[1] = l1;
            dl[2] = jyzLength2;
            q[0] = 1 / b[0] * (dl[0] * P[0] * (b[0] - dl[0] / 2) + dl[1] * P[1] * (b[1] - dl[1] / 2) + dl[2] * P[2] * (b[2] - dl[2] / 2));//第一段首端荷载剪力
            Q1[0] = q[0] - dl[0] * P[0];//第一段末端荷载剪力
            q[1] = Q1[0];//第二段首端荷载剪力
            Q1[1] = q[1] - dl[1] * P[1];//第二段末端荷载剪力
            q[2] = Q1[1];//第三段首端荷载剪力
            Q1[2] = q[2] - dl[2] * P[2];//第三段末端荷载剪力
            int i = 0;
            while (i <= 2)
            {
                if (q[i] >= 0 && Q1[i] <= 0)
                {
                    xzhi = q[i] / P[i] + span - b[i];
                    break;
                }
                else if (Q1[i] >= 0 && q[i + 1] <= 0)
                {
                    xzhi = span - b[i];
                    break;
                }
                i++;
            }
            return xzhi;
        }

        /// <summary>
        /// 求架线观测弧垂时孤立档最大弧垂处的距离函数
        /// </summary>
        /// <param name="span">档距</param>
        /// <param name="dxLoad">电线单位荷载</param>
        /// <param name="jyzLength1">绝缘子串1长度</param>
        /// <param name="jyzLoad1">绝缘子串1单位荷载</param>
        /// <returns></returns>
        /// <remarks></remarks>
        public static double xjiaxian(double span, double dxLoad, double jyzLength1, double jyzLoad1)
        {   //依次输入档距、电线单位荷载、绝缘子串1长度、绝缘子串1单位荷载
            double result = 0;
            double[] b = new double[2];
            double[] dl = new double[2];
            double[] q = new double[2];
            double[] Q1 = new double[2];
            double[] P = new double[2];
            double l1 = span - jyzLength1;
            b[0] = span;
            b[1] = span - jyzLength1;
            P[0] = jyzLoad1;
            P[1] = dxLoad;
            dl[0] = jyzLength1;
            dl[1] = l1;
            q[0] = 1 / b[0] * (dl[0] * P[0] * (b[0] - dl[0] / 2) + dl[1] * P[1] * (b[1] - dl[1] / 2));
            Q1[0] = q[0] - dl[0] * P[0];
            q[1] = Q1[0];
            Q1[1] = q[1] - dl[1] * P[1];
            int i = 0;
            while (i <= 1)
            {
                if (q[i] >= 0 && Q1[i] <= 0)
                {
                    result = q[i] / P[i] + span - b[i];
                    break;
                }
                i++;
            }
            return result;
        }

        /// <summary>
        /// 求其它工况时距后侧任一距离处的剪支梁弯矩函数
        /// </summary>
        /// <param name="span">代表档距</param>
        /// <param name="cosB">高差角余弦值</param>
        /// <param name="Area">电线截面积</param>
        /// <param name="elas">弹性模量</param>
        /// <param name="dxLoad">电线单位荷载</param>
        /// <param name="jyzLength1">绝缘子串1投影长度</param>
        /// <param name="jyzLength2">绝缘子串2投影长度</param>
        /// <param name="jyzLoad1">绝缘子串1单位荷载</param>
        /// <param name="jyzLoad2">绝缘子串2单位荷载</param>
        /// <param name="Dist">距后侧距离</param>
        /// <returns></returns>
        public static double mzhi(double span, double dxLoad, double jyzLength1, double jyzLength2, double jyzLoad1, double jyzLoad2, double Dist)
        {   // '依次输入档距、电线单位荷载、绝缘子串1投影长度、绝缘子串2投影长度、绝缘子串1单位荷载、绝缘子串2单位荷载、距后侧距离
            double mzhi = 0;
            double[] b = new double[3];
            double[] dl = new double[3];
            double[] q = new double[3];
            double[] Q1 = new double[3];
            double[] P = new double[3];
            double l1 = span - jyzLength1 - jyzLength2;
            b[0] = span;
            b[1] = span - jyzLength1;
            b[2] = jyzLength2;
            P[0] = jyzLoad1;
            P[1] = dxLoad;
            P[2] = jyzLoad2;
            dl[0] = jyzLength1;
            dl[1] = l1;
            dl[2] = jyzLength2;
            q[0] = 1 / b[0] * (dl[0] * P[0] * (b[0] - dl[0] / 2) + dl[1] * P[1] * (b[1] - dl[1] / 2) + dl[2] * P[2] * (b[2] - dl[2] / 2));
            Q1[0] = q[0] - dl[0] * P[0];
            q[1] = Q1[0];
            Q1[1] = q[1] - dl[1] * P[1];
            q[2] = Q1[1];
            Q1[2] = q[2] - dl[2] * P[2];
            int i = 0;
            double sum = 0;
            double sum1 = 0;
            while (i <= 2)
            {
                sum = sum + dl[i];
                if (sum >= Dist)    //弯矩（N*m）相当于求面积
                {
                    dl[i] = dl[i] - sum + Dist;
                    Q1[i] = q[i] - P[i] * dl[i];
                    for (int k = 0; k <= i; k++)
                    {
                        sum1 = sum1 + dl[k] * (q[k] + Q1[k]) / 2;
                    }
                    mzhi = sum1;
                    break;  //退出循环
                }
                i++;
            }
            return mzhi;
        }

        /// <summary>
        /// 求观测弧垂时距后侧任一距离处的剪支梁弯矩函数
        /// </summary>
        /// <param name="span">档距</param>
        /// <param name="dxLoad">电线单位荷载</param>
        /// <param name="jyzLength1">绝缘子串长度</param>
        /// <param name="jyzLoad1">绝缘子串单位荷载</param>
        /// <param name="Dist">距后侧距离</param>
        /// <returns></returns>
        /// <remarks></remarks>
        public static double mjiaxian(double span, double dxLoad, double jyzLength1, double jyzLoad1, double Dist)
        {   //依次输入档距、电线单位荷载、绝缘子串1长度、绝缘子串1单位荷载、距后侧距离
            double result = 0;
            double[] b = new double[2];
            double[] dl = new double[2];
            double[] q = new double[2];
            double[] Q1 = new double[2];
            double[] P = new double[2];

            double l1 = span - jyzLength1;
            b[0] = span;
            b[1] = span - jyzLength1;
            P[0] = jyzLoad1;
            P[1] = dxLoad;
            dl[0] = jyzLength1;
            dl[1] = l1;
            q[0] = 1 / b[0] * (dl[0] * P[0] * (b[0] - dl[0] / 2) + dl[1] * P[1] * (b[1] - dl[1] / 2));
            Q1[0] = q[0] - dl[0] * P[0];
            q[1] = Q1[0];
            Q1[1] = q[1] - dl[1] * P[1];

            int i = 0;
            double sum = 0;
            double sum1 = 0;
            while (i <= 1)
            {
                sum = sum + dl[i];
                if (sum >= Dist)
                {
                    dl[i] = dl[i] - sum + Dist;
                    Q1[i] = q[i] - P[i] * dl[i];
                    for (int k = 0; k <= i; k++)
                    {
                        sum1 = sum1 + dl[k] * (q[k] + Q1[k]) / 2;
                    }
                    result = sum1;
                    break;
                }
                i++;
            }
            return result;
        }

        /// <summary>
        /// 求其它工况孤立档的线长参数函数
        /// </summary>
        /// <param name="span">档距</param>
        /// <param name="cosB">余弦值</param>
        /// <param name="Area">电线截面积</param>
        /// <param name="elas">弹性模量</param>
        /// <param name="dxLoad">电线单位荷载</param>
        /// <param name="jyzLength1">绝缘子串1长度</param>
        /// <param name="jyzLength2">绝缘子串2长度</param>
        /// <param name="jyzLoad1">绝缘子串1单位荷载</param>
        /// <param name="jyzLoad2">绝缘子串2单位荷载</param>
        /// <returns></returns>
        public static double kzhi(double span, double cosB, double Area, double elas, double dxLoad, double jyzLength1, double jyzLength2, double jyzLoad1, double jyzLoad2)
        {   //'依次输入档距、余弦值、电线截面积、弹性模量、电线单位荷载、绝缘子串1长度、绝缘子串2长度、绝缘子串1单位荷载、绝缘子串2单位荷载
            double kzhi;
            double[] b = new double[3];
            double[] dl = new double[3];
            double[] q = new double[3];
            double[] Q1 = new double[3];
            double[] P = new double[3];
            double l1 = span - jyzLength1 - jyzLength2;
            b[0] = span;
            b[1] = span - jyzLength1;
            b[2] = jyzLength2;
            P[0] = jyzLoad1;
            P[1] = dxLoad;
            P[2] = jyzLoad2;
            dl[0] = jyzLength1;
            dl[1] = l1;
            dl[2] = jyzLength2;
            q[0] = 1 / b[0] * (dl[0] * P[0] * (b[0] - dl[0] / 2) + dl[1] * P[1] * (b[1] - dl[1] / 2) + dl[2] * P[2] * (b[2] - dl[2] / 2));
            Q1[0] = q[0] - dl[0] * P[0];
            q[1] = Q1[0];
            Q1[1] = q[1] - dl[1] * P[1];
            q[2] = Q1[1];
            Q1[2] = q[2] - dl[2] * P[2];
            double sum = 0;
            double sum1;
            for (int i = 0; i <= 2; i++)
            {
                sum1 = (Math.Pow(q[i], 3) - Math.Pow(Q1[i], 3)) / P[i];
                sum = sum + sum1;
            }
            kzhi = Area * elas * Math.Pow(cosB, 5) / 6 / l1 * sum;
            return kzhi;
        }

        /// <summary>
        /// 求架线观测弧垂时孤立档的线长参数函数
        /// </summary>
        /// <param name="span">档距</param>
        /// <param name="cosB">余弦值</param>
        /// <param name="Area">电线截面积</param>
        /// <param name="elas">弹性模量</param>
        /// <param name="dxLoad">电线单位荷载</param>
        /// <param name="jyzLength1">绝缘子串1长度</param>
        /// <param name="jyzLoad1">绝缘子串1单位荷载</param>
        /// <returns></returns>
        /// <remarks></remarks>
        public static double kjiaxian(double span, double cosB, double Area, double elas, double dxLoad, double jyzLength1, double jyzLoad1)
        {   //依次输入档距、余弦值、电线截面积、弹性模量、电线单位荷载、绝缘子串1长度、绝缘子串1单位荷载
            double[] b = new double[2];
            double[] dl = new double[2];
            double[] q = new double[2];
            double[] Q1 = new double[2];
            double[] P = new double[2];
            double l1 = span - jyzLength1;
            b[0] = span;
            b[1] = span - jyzLength1;
            P[0] = jyzLoad1;
            P[1] = dxLoad;
            dl[0] = jyzLength1;
            dl[1] = l1;
            q[0] = 1 / b[0] * (dl[0] * P[0] * (b[0] - dl[0] / 2) + dl[1] * P[1] * (b[1] - dl[1] / 2));
            Q1[0] = q[0] - dl[0] * P[0];
            q[1] = Q1[0];
            Q1[1] = q[1] - dl[1] * P[1];
            double sum = 0;
            double sum1;
            for (int i = 0; i <= 1; i++)
            {
                sum1 = (Math.Pow(q[i], 3) - Math.Pow(Q1[i], 3)) / P[i];
                sum = sum + sum1;
            }
            return Area * elas * Math.Pow(cosB, 5) / 6 / l1 * sum;
        }

        /// <summary>
        /// 求各工况孤立档的张力函数
        /// </summary>
        /// <param name="span"> 档距</param>
        /// <param name="cosB">余弦值</param>
        /// <param name="Area">电线截面积</param>
        /// <param name="elas">弹性模量</param>
        /// <param name="alpha">线膨胀系数</param>
        /// <param name="Rlen">过牵引长度</param>
        /// <param name="jyzLength1">绝缘子串1长度</param>
        /// <param name="jyzLength2">绝缘子串2长度</param>
        /// <param name="TOCm">控制工况张力</param>
        /// <param name="km">控制工况K值</param>
        /// <param name="tm">控制工况温度</param>
        /// <param name="kn">待求工况K值</param>
        /// <param name="tn">待求工况温度</param>
        /// <param name="gongkuang">控制工况名称</param>
        /// <returns>待求工况张力(N)</returns>
        public static double zhangli(double span, double cosB, double Area, double elas, double alpha, double Rlen, double jyzLength1, double jyzLength2, double TOCm, double km, double tm, double kn, double tn, string gongkuang)
        {// '依次输入公共变量档距span、余弦值cosB、电线截面积Area、弹性模量Elas、线膨胀系数alpha、过牵引长度Rlen、绝缘子串1长度、绝缘子串2长度,   控制工况张力、控制工况K值、控制工况温度、待求工况K值、待求工况温度、控制工况
            double zhangli = 0;
            double a; double b; double c; double d; double e;
            if (gongkuang != "过牵引")
            {
                a = km / (TOCm * TOCm) - TOCm + alpha * 0.000001 * elas * cosB * Area * (tn - tm);
                b = kn;
            }
            else
            {
                a = km / (TOCm * TOCm) - TOCm + alpha * 0.000001 * elas * cosB * Area * (tn - tm) + elas * Area * Rlen * cosB * cosB / (span - jyzLength1 - jyzLength2);
                b = kn;
            }
            c = Math.Sign(a);
            d = 13.5 * b / Math.Pow(Math.Abs(a), 3) - c;

            if (d >= 1)
            {
                e = Math.Log(d + Math.Sqrt(d * d - 1));
                zhangli = Math.Abs(a) * (Math.Exp(e / 3) + Math.Exp(-e / 3) - c) / 3;
            }
            if (d <= 1)
            {
                e = Math.Atan(-d / Math.Sqrt(1 - d * d)) + 2 * Math.Atan(1);
                zhangli = Math.Abs(a) * (2 * Math.Cos(e / 3) - c) / 3;
            }
            if (d == 0)
            {
                zhangli = Math.Pow(b, (1 / 3));
            }
            return zhangli;
        }

        /// <summary>
        /// 已知a、b,求（过牵引验算的）张力函数
        /// </summary>
        /// <param name="a"></param>
        /// <param name="b"></param>
        /// <returns>返回过牵引验算时张力值(N)</returns>
        /// <remarks></remarks>
        private static double zhangli1(double a, double b)
        {
            double zhangli = 0;
            double e;
            double c = Math.Sign(a);
            double d = 13.5 * b / Math.Pow(Math.Abs(a), 3) - c;
            if (d >= 1)
            {
                e = Math.Log(d + Math.Sqrt(d * d - 1));
                zhangli = Math.Abs(a) * (Math.Exp(e / 3) + Math.Exp(-e / 3) - c) / 3;
            }
            else if (d <= 1)
            {
                e = Math.Atan(-d / Math.Sqrt(1 - d * d)) + 2 * Math.Atan(1);
                zhangli = Math.Abs(a) * (2 * Math.Cos(e / 3) - c) / 3;
            }
            else if (d == 0)
            {
                zhangli = Math.Pow(b, 1 / 3);
            }
            return zhangli;
        }

        /// <summary>
        /// 求架线观测弧垂时孤立档的张力函数
        /// </summary>
        /// <param name="span">档距</param>
        /// <param name="cosB">余弦角</param>
        /// <param name="Area">电线截面积</param>
        /// <param name="elas">弹性模量</param>
        /// <param name="alpha">线膨胀系数</param>
        /// <param name="TOCm">已知工况张力</param>
        /// <param name="km">已知工况K值</param>
        /// <param name="tm">已知工况温度</param>
        /// <param name="kn">待求工况K值</param>
        /// <param name="tn">待求工况温度</param>
        /// <returns>待求工况张力(N)</returns>
        /// <remarks></remarks>
        public static double zhljiaxian(double span, double cosB, double Area, double elas, double alpha, double TOCm, double km, double tm, double kn, double tn)
        { //依次输入档距、高差、导线截面、弹性模量、线膨胀系数、已知工况张力、已知工况K值、已知工况温度、待求工况K值、待求工况温度
            double zhljiaxian = 0;
            double e;
            double a = km / (TOCm * TOCm) - TOCm + alpha * 0.000001 * elas * cosB * Area * (tn - tm);
            double b = kn;
            double c = Math.Sign(a);
            double d = 13.5 * b / Math.Pow(Math.Abs(a), 3) - c;
            if (d >= 1)
            {
                e = Math.Log(d + Math.Sqrt(d * d - 1));
                zhljiaxian = Math.Abs(a) * (Math.Exp(e / 3) + Math.Exp(-e / 3) - c) / 3;
            }
            else if (d <= 1)
            {
                e = Math.Atan(-d / Math.Sqrt(1 - d * d)) + 2 * Math.Atan(1);
                zhljiaxian = Math.Abs(a) * (2 * Math.Cos(e / 3) - c) / 3;
            }
            else if (d == 0)
            {
                zhljiaxian = Math.Pow(b, 1 / 3);
            }
            return zhljiaxian;
        }
        #endregion


        /// <summary>
        /// 导线单位荷载计算程序
        /// </summary>
        /// <param name="wire">导线、结构体</param>
        /// <param name="Hjz">计算基准高度</param>
        /// <param name="calcond">计算工况、结构体</param>
        /// <returns>导线垂直、水平、综合荷载</returns>
        public static Structure.UnitLoad CalWireUnitLoad(Structure.Conductor wire, double Hjz, Structure.CalCondition calcond,double Fwzz=0)
        {
            Structure.UnitLoad result = new Structure.UnitLoad();
            double fgrh1 = 0; double fgrh2 = 0; //'定义了地面粗糙度系数
            double hz; //'对地基准高度Hz
            double Usc;// '线型系数u
            if (Global.CalPara.CodeVersion == "DLT 5582-2020")// '如果采用新国标DLT 5582-2020计算
            {
                double I10 = 0;// '定义了地面粗糙度系数，I10为10米高度名义湍流强度，fgrh1、fgrh2为地面粗糙度指数
                double Bc; double aL;//   '定义导线阵风系数Bc、档距折减系数aL
                switch (Global.CalPara.Grh)//   '地面粗糙度系数
                {
                    case "A":
                        I10 = 0.12;
                        fgrh1 = 1.284;
                        fgrh2 = 0.12;
                        break;
                    case "B":
                        I10 = 0.14;
                        fgrh1 = 1;
                        fgrh2 = 0.15;
                        break;
                    case "C":
                        I10 = 0.23;
                        fgrh1 = 0.544;
                        fgrh2 = 0.22;
                        break;
                    case "D":
                        ;
                        I10 = 0.39;
                        fgrh1 = 0.262;
                        fgrh2 = 0.3;
                        break;
                }

                if (wire.diameter < 17 || calcond.IceValue > 0)//Then '有风工况下导线体型系数，覆冰工况下取1.1
                    Usc = 1.1;
                else
                    Usc = 1;

                if (calcond.name == "最大风")// '大风时折算，其他工况不折算
                    hz = Hjz;
                else
                    hz = 10;

                Bc = 0.9 * (1 + 2 * 2.5 * I10 * Math.Pow((hz / 10), (-fgrh2)));// '阵风系数,张力计算时，峰值因子取2.5
                aL = 1 / (1 + 5 * I10 * Math.Pow((hz / 10), (-fgrh2)));

                result.gv = Global.CalPara.TxG * (wire.weight * (1 + Fwzz * 0.01) + Global.CalPara.TxIcedensity * 3.1415926 * calcond.IceValue * (calcond.IceValue + wire.diameter) / 1000);// '导线自荷载+冰荷载

                result.gh = fgrh1 * Math.Pow((calcond.WindSpeed * Math.Pow((hz / 10), fgrh2)), 2) * (wire.diameter + 2 * calcond.IceValue) * Usc * Bc * aL / 1600; //'导线无冰风荷载,最大风时，风速对高度折算，其他不折算，对地基准高度为10米

                result.g0 = Math.Sqrt(Math.Pow(result.gv, 2) + Math.Pow(result.gh, 2));// '存储导线荷载

            }
            else
            {// '按旧规范GB50545-2010等计算线荷载 - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

                double af; double bf;//  '定义风压不均匀系数af、覆冰增大系数Bf
                switch (Global.CalPara.Grh)//   '地面粗糙度系数
                {
                    case "A":
                        fgrh1 = 1.379;
                        fgrh2 = 0.12;
                        break;
                    case "B":
                        fgrh1 = 1;
                        fgrh2 = 0.16;
                        break;
                    case "C":
                        fgrh1 = 0.616;
                        fgrh2 = 0.22;
                        break;
                    case "D":
                        fgrh1 = 0.318;
                        fgrh2 = 0.3;
                        break;
                }

                if (calcond.IceValue == 0)// Then '无冰工况，覆冰增大系数B=1
                {
                    bf = 1;
                }
                else if (calcond.IceValue <= 5)
                {
                    bf = Global.CalPara.Bf1;
                }
                else if (calcond.IceValue <= 10)
                {
                    bf = Global.CalPara.Bf2;
                }
                else if (calcond.IceValue <= 15)
                {
                    bf = Global.CalPara.Bf3;
                }
                else if (calcond.IceValue <= 20)
                {
                    bf = Global.CalPara.Bf4;
                }
                else if (calcond.IceValue <= 25)
                {
                    bf = Global.CalPara.Bf5;
                }
                else if (calcond.IceValue <= 30)
                {
                    bf = Global.CalPara.Bf6;
                }
                else if (calcond.IceValue <= 40)
                {
                    bf = Global.CalPara.Bf7;
                }
                else if (calcond.IceValue <= 50)
                {
                    bf = Global.CalPara.Bf8;
                }
                else if (calcond.IceValue > 0)
                {
                    bf = Global.CalPara.Bf9;
                }
                else
                {
                    bf = 1.0;
                }


                if (wire.diameter < 17 || calcond.IceValue > 0)// Then '覆冰时，导线体型系数为1.2
                    Usc = 1.2;
                else
                    Usc = 1.1;
                if (calcond.WindSpeed < 20)//Then '定义风压不均匀系数a
                    af = 1;
                else if (calcond.WindSpeed < 27)// Then
                    af = 0.85;
                else if (calcond.WindSpeed < 31.5)// Then
                    af = 0.75;
                else
                    af = 0.7;

                if (calcond.name == "最大风")//  '大风时折算，其他工况不折算
                    hz = Hjz;
                else
                    hz = 10;

                result.gv = Global.CalPara.TxG * (wire.weight* (1 + Fwzz*0.01) + Global.CalPara.TxIcedensity * 3.1415926 * calcond.IceValue * (calcond.IceValue + wire.diameter) / 1000);// '导线自荷载+冰荷载
                result.gh = fgrh1 * Math.Pow((calcond.WindSpeed * Math.Pow((hz / 10), fgrh2)), 2) * (wire.diameter + 2 * calcond.IceValue) * Usc * af * bf / 1600;//  '导线无冰风荷载,最大风时，风速对高度折算，其他不折算，对地基准高度为10米
                result.g0 = Math.Sqrt(Math.Pow(result.gv, 2) + Math.Pow(result.gh, 2));// '存储导线荷载
            }
            return result;
        }
        /// <summary>
        /// 导线单位荷载计算程序，杆塔荷载计算时需要考虑高度折算，做了改动(周贺)
        /// </summary>
        /// <param name="wire">导线，结构体</param>
        /// <param name="Hjz">基准计算高度</param>
        /// <param name="calcond">工况，结构体</param>
        /// <returns></returns>
        public static Structure.UnitLoad CalWireUnitLoadHZ(Structure.Conductor wire, double Hjz, Structure.CalCondition calcond)
        {
            Structure.UnitLoad result = new Structure.UnitLoad();
            double fgrh1 = 0; double fgrh2 = 0; //'定义了地面粗糙度系数
            double hz; //'对地基准高度Hz
            double Usc;// '线型系数u
            if (Global.CalPara.CodeVersion == "DLT 5582-2020")// '如果采用新国标DLT 5582-2020计算
            {
                double I10 = 0;// '定义了地面粗糙度系数，I10为10米高度名义湍流强度，fgrh1、fgrh2为地面粗糙度指数
                double Bc; double aL;//   '定义导线阵风系数Bc、档距折减系数aL
                switch (Global.CalPara.Grh)//   '地面粗糙度系数
                {
                    case "A":
                        I10 = 0.12;
                        fgrh1 = 1.284;
                        fgrh2 = 0.12;
                        break;
                    case "B":
                        I10 = 0.14;
                        fgrh1 = 1;
                        fgrh2 = 0.15;
                        break;
                    case "C":
                        I10 = 0.23;
                        fgrh1 = 0.544;
                        fgrh2 = 0.22;
                        break;
                    case "D":
                        ;
                        I10 = 0.39;
                        fgrh1 = 0.262;
                        fgrh2 = 0.3;
                        break;
                }

                if (wire.diameter < 17 || calcond.IceValue > 0)//Then '有风工况下导线体型系数，覆冰工况下取1.1
                    Usc = 1.1;
                else
                    Usc = 1;
                //if (calcond.name == "最大风")// Then  '大风时折算，其他工况不折算
                //    hz = Hjz;
                //else
                //    hz = 10;
                //这个位置将最大风工况的计算高度不同取值去掉了，就是说每个工况的Hjz是多少，就取多少。接下来的代码hz都用Hjz代替(-周贺)。
                Bc = 0.9 * (1 + 2 * 2.5 * I10 * Math.Pow((Hjz / 10), (-fgrh2)));// '阵风系数,张力计算时，峰值因子取2.5
                //Bc = 阵风系数,张力计算时，峰值因子取2.5
                aL = 1 / (1 + 5 * I10 * Math.Pow((Hjz / 10), (-fgrh2)));

                result.gv = Global.CalPara.TxG * (wire.weight + Global.CalPara.TxIcedensity * 3.1415926 * calcond.IceValue * (calcond.IceValue + wire.diameter) / 1000);// '导线自荷载+冰荷载

                result.gh = fgrh1 * Math.Pow((calcond.WindSpeed * Math.Pow((Hjz / 10), fgrh2)), 2) * (wire.diameter + 2 * calcond.IceValue) * Usc * Bc * aL / 1600; //'导线无冰风荷载,最大风时，风速对高度折算，其他不折算，对地基准高度为10米

                result.g0 = Math.Sqrt(Math.Pow(result.gv, 2) + Math.Pow(result.gh, 2));// '存储导线荷载

            }
            else
            {// '按旧规范GB50545-2010等计算线荷载 - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -

                double af; double bf;//  '定义风压不均匀系数af、覆冰增大系数Bf
                switch (Global.CalPara.Grh)//   '地面粗糙度系数
                {
                    case "A":
                        fgrh1 = 1.379;
                        fgrh2 = 0.12;
                        break;
                    case "B":
                        fgrh1 = 1;
                        fgrh2 = 0.16;
                        break;
                    case "C":
                        fgrh1 = 0.616;
                        fgrh2 = 0.22;
                        break;
                    case "D":
                        fgrh1 = 0.318;
                        fgrh2 = 0.3;
                        break;
                }

                if (calcond.IceValue == 0)// Then '无冰工况，覆冰增大系数B=1
                {
                    bf = 1;
                }
                else if (calcond.IceValue <= 5)
                {
                    bf = Global.CalPara.Bf1;
                }
                else if (calcond.IceValue <= 10)
                {
                    bf = Global.CalPara.Bf2;
                }
                else if (calcond.IceValue <= 15)
                {
                    bf = Global.CalPara.Bf3;
                }
                else if (calcond.IceValue <= 20)
                {
                    bf = Global.CalPara.Bf4;
                }
                else if (calcond.IceValue <= 25)
                {
                    bf = Global.CalPara.Bf5;
                }
                else if (calcond.IceValue <= 30)
                {
                    bf = Global.CalPara.Bf6;
                }
                else if (calcond.IceValue <= 40)
                {
                    bf = Global.CalPara.Bf7;
                }
                else if (calcond.IceValue <= 50)
                {
                    bf = Global.CalPara.Bf8;
                }
                else if (calcond.IceValue > 0)
                {
                    bf = Global.CalPara.Bf9;
                }
                else
                {
                    bf = 1.0;
                }

                if (wire.diameter < 17 || calcond.IceValue > 0)// Then '覆冰时，导线体型系数为1.2
                    Usc = 1.2;
                else
                    Usc = 1.1;
                if (calcond.WindSpeed < 20)//定义风压不均匀系数a
                    af = 1;
                else if (calcond.WindSpeed < 27)// 
                    af = 0.85;
                else if (calcond.WindSpeed < 31.5)// 
                    af = 0.75;
                else
                    af = 0.7;
                //if (calcond.name == "最大风")//  '大风时折算，其他工况不折算
                //    hz = Hjz;
                //else
                //    hz = 10;
                //这个位置将最大风工况的计算高度不同取值去掉了，就是说每个工况的Hjz是多少，就取多少。接下来代码hz不存在了，直接用Hjz代替(周贺)。
                result.gv = Global.CalPara.TxG * (wire.weight + Global.CalPara.TxIcedensity * 3.1415926 * calcond.IceValue * (calcond.IceValue + wire.diameter) / 1000);// '导线自荷载+冰荷载
                result.gh = fgrh1 * Math.Pow((calcond.WindSpeed * Math.Pow((Hjz / 10), fgrh2)), 2) * (wire.diameter + 2 * calcond.IceValue) * Usc * af * bf / 1600;//  '导线无冰风荷载,最大风时，风速对高度折算，其他不折算，对地基准高度为10米
                result.g0 = Math.Sqrt(Math.Pow(result.gv, 2) + Math.Pow(result.gh, 2));// '存储导线荷载
            }
            return result;
        }
        /// <summary>
        /// 绝缘子串单位荷载计算程序，
        /// 周贺：之前只考虑耐张串的计算，这里重新调整，考虑了：
        /// 1.V串需要考虑夹角对受风面积的影响，
        /// 2.复合绝缘子需要折算成盘形绝缘子以计算其覆冰的质量
        /// 3.金具串总质量计算时需要考虑金具折算成绝缘子片数后覆冰的质量
        /// 4.金具串总受风面积计算时需要考虑金具的受风面积
        /// 5.只有耐张串才考虑联间遮挡的折减系数，折减系数的取值原则：1联为1,2联为1.5,3联为2,4联为3,5、6联为4,8联为6.

        /// </summary>
        /// <param name="Str">绝缘子串、结构体</param>
        /// <param name="calcond">计算工况</param>
        /// <param name="Hjz">计算基准高度、结构体</param>
        /// <returns>串垂直、水平、综合荷载</returns>
        public static Structure.StrUnitLoad CalStrUnitLoad(Structure.Insulator Str, Structure.CalCondition calcond, double Hjz = 10)
        {
            Structure.StrUnitLoad result = new Structure.StrUnitLoad();
            //'计算绝缘子串的单位荷载的函数，包括垂直荷载StrGv、水平荷载StrGh、综合荷载StrG0
            //'考虑绝缘子串高度对风压变化系数的影响
            //'折算到单位导线投影面时, 需要再除以分裂数和串长度
            //'Str:绝缘子串型号；
            //'Calcond:串荷载计算工况
            double fgrh1 = 0; double fgrh2 = 0;// '定义了地面粗糙度系数,风压高度系数
            double unitcountf1 = 0; double iceweight; double bf;// '定义多联折减系数unitcountf、覆冰重量、覆冰增大系数B
            if (calcond.IceValue == 0)// 求覆冰增大系数和绝缘子单片覆冰重量
            {
                bf = 1;
                iceweight = 0;
            }
            else if (calcond.IceValue <= 5)
            {
                bf = Global.CalPara.Bf1;
                iceweight = Global.CalPara.Wg1;
            }
            else if (calcond.IceValue <= 10)
            {
                bf = Global.CalPara.Bf2;
                iceweight = Global.CalPara.Wg2;
            }
            else if (calcond.IceValue <= 15)
            {
                bf = Global.CalPara.Bf3;
                iceweight = Global.CalPara.Wg3;
            }
            else if (calcond.IceValue <= 20)
            {
                bf = Global.CalPara.Bf4;
                iceweight = Global.CalPara.Wg4;
            }
            else if (calcond.IceValue <= 25)
            {
                bf = Global.CalPara.Bf5;
                iceweight = Global.CalPara.Wg5;
            }
            else if (calcond.IceValue <= 30)
            {
                bf = Global.CalPara.Bf6;
                iceweight = Global.CalPara.Wg6;
            }
            else if (calcond.IceValue <= 40)
            {
                bf = Global.CalPara.Bf7;
                iceweight = Global.CalPara.Wg7;
            }
            else if (calcond.IceValue <= 50)
            {
                bf = Global.CalPara.Bf8;
                iceweight = Global.CalPara.Wg8;
            }
            else if (calcond.IceValue > 50)
            {
                bf = Global.CalPara.Bf9;
                iceweight = Global.CalPara.Wg9;
            }
            else
            {
                bf = 1.0;
                iceweight = 0;
            }
            if (Str.isnzstr)//如果是耐张串则采用如下遮挡系数
            {
                switch (Str.unitnum)
                {
                    case 1:
                        unitcountf1 = 1;
                        break;
                    case 2:
                        unitcountf1 = 1.5;
                        break;
                    case 3:
                        unitcountf1 = 2;
                        break;
                    case 4:
                        unitcountf1 = 3;
                        break;
                    case 5:
                        unitcountf1 = 4;
                        break;
                    case 6:
                        unitcountf1 = 4;
                        break;
                    case 8:
                        unitcountf1 = 6;
                        break;
                    default:
                        unitcountf1 = 0; // 未知联数默认返回0
                        break;
                }
            }
            else//如果不是耐张串的话
            {
                if (Str.isvstr)//如果是V串，则linecountf1还要×2，因为单联V串实际上有两肢
                    unitcountf1 = 2 * Str.unitnum;
                else//如果不是V串
                    unitcountf1 = Str.unitnum;
            }

            if (Global.CalPara.CodeVersion == "DLT 5582-2020")// 如果采用新国标DLT 5582-2020计算
            {
                switch (Global.CalPara.Grh)//'地面粗糙度系数
                {
                    case "A":
                        fgrh1 = 1.284;
                        fgrh2 = 0.12;
                        break;
                    case "B":
                        fgrh1 = 1;
                        fgrh2 = 0.15;
                        break;
                    case "C":
                        fgrh1 = 0.544;
                        fgrh2 = 0.22;
                        break;
                    case "D":
                        fgrh1 = 0.262;
                        fgrh2 = 0.3;
                        break;
                }
                bf = 1.0;
            }
            else
            {
                switch (Global.CalPara.Grh)//'地面粗糙度系数
                {
                    case "A":
                        fgrh1 = 1.379;
                        fgrh2 = 0.12;
                        break;
                    case "B":
                        fgrh1 = 1;
                        fgrh2 = 0.16;
                        break;
                    case "C":
                        fgrh1 = 0.616;
                        fgrh2 = 0.22;
                        break;
                    case "D":
                        fgrh1 = 0.318;
                        fgrh2 = 0.3;
                        break;
                }

            }
            result.StrGv = (Str.weight + (Str.str_equivalent_insnum + Str.unitnum * Str.insnum_equivalent) * iceweight) * Global.CalPara.TxG;//     '绝缘子串垂直荷载,周贺：这里考虑复合绝缘子长度÷240mm折算成盘形绝缘子数量。也考虑了金具覆冰的重量。

            result.StrGh = fgrh1 * Math.Pow((calcond.WindSpeed * Math.Pow((Hjz / 10), fgrh2)), 2) / 1.6 * bf * (unitcountf1 * Str.insnum * Str.windarea * Math.Cos(Str.vstrangle / 2 / 180 * Global.Pi) + Str.strwindarea);//    '考虑折减系数、风压高度系数，绝缘子串的水平荷载，周贺：考虑了V串夹角对绝缘子受风面积的影响，单独考虑了金具的受风面积

            result.StrG0 = Math.Sqrt(result.StrGv * result.StrGv + result.StrGh * result.StrGh);//    '绝缘子串综合荷载

            return result;
        }       

    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;


namespace OHLD.Model.Structure
{
    /// <summary>
    /// 气象条件
    /// </summary>
    public class WeatherCondition
    {
        /// <summary>
        /// 气象区名称 
        /// </summary>
        public string name { get; set; }

        /// <summary>
        /// 计算基准高度  
        /// </summary>
        public double Hz { get; set; }

        /// <summary>
        /// 工况数量 
        /// </summary>
        public int calnum { get; set; }

        /// <summary>
        /// 计算工况组
        /// </summary>
        public List<CalCondition> calweather { get; set; }


        /// <summary>
        /// 
        /// </summary>
        /// <param name="name"></param>
        /// <param name="hz"></param>
        /// <param name="calnum"></param>
        /// <param name="calweather"></param>
        /// 

        public WeatherCondition()
        {

        }
        public WeatherCondition(string name, double hz, int calnum, List<CalCondition> calweather)
        {
            this.name = name;
            this.Hz = hz;
            this.calnum = calnum;
            this.calweather = calweather;
        }

        /// <summary>
        /// 通过计算工况名称获取计算工况参数，不存在时，返回new CalCondition("气象条件中不存在该计算工况", -5, 10, 0)
        /// </summary>
        /// <param name="CalcondName">计算工况名称</param>
        /// <returns></returns>
        public CalCondition getCalcond(string CalcondName)
        {
            CalCondition cCal= this.calweather.Find(item => item.name == CalcondName);
            if (cCal == null)
            {  
                if(CalcondName.Equals("不均匀覆冰"))
                {
                    cCal = new CalCondition("不均匀覆冰", -5, 10, this.calweather.Find(item => item.name == "覆冰").IceValue);//不均匀覆冰计算工况未断线、-5℃、有不均匀冰、风速10m/s计算
                }
                else if(CalcondName.Equals("断线"))
                {
                    cCal = new CalCondition("断线", -5, 0, this.calweather.Find(item => item.name == "覆冰").IceValue);//断线工况按-5℃、有冰、无风计算
                }
                else
                {
                    cCal = new CalCondition("气象条件中不存在该计算工况", -5, 10, 0);// '返回工况名为未知工况时，表示气象条件中不存在该计算工况
                    MessageBox.Show(string.Format("气象条件中不存在{0}计算工况,请检查气象条件参数，否则计算可能不正确！", CalcondName),"警告！",MessageBoxButtons.OK,MessageBoxIcon.Warning);
                }                
            }
            return cCal;
        }

        /// <summary>
        /// 通过计算工况名称，获取计算工况在calweather中的索引
        /// </summary>
        /// <param name="CalcondName">计算工况名称</param>
        /// <returns></returns>
        public int GetCalcondIndex(string CalcondName)
        {
            int CalcondIndex = 4;
            CalCondition cCal = this.calweather.Find(item => item.name == CalcondName);
            if (cCal != null)
            {
                CalcondIndex = this.calweather.IndexOf(cCal);
            }
            else
            {
                MessageBox.Show(this.name + "不存在" + CalcondName + "这种计算工况，请检查气象参数！");
            }
            return CalcondIndex;
        }

        /// <summary>
        /// 根据电压等级，返回导地线对地平均高度
        /// </summary>
        /// <param name="Voltage"></param>
        /// <returns></returns>
        public static double[] GetCalHz(string Voltage)
        {
            double Hz = 15;
            double Bhz = 15;
            switch (Voltage.Replace("kV", ""))
            {
                case "35": Hz = 10; Bhz = 10; break;
                case "66": Hz = 15; Bhz = 15; break;
                case "110": Hz = 15; Bhz = 15; break;
                case "220": Hz = 15; Bhz = 15; break;
                case "330": Hz = 15; Bhz = 15; break;
                case "500": Hz = 20; Bhz = 20; break;
                case "750": Hz = 23; Bhz = 23; break;
                case "1000": Hz = 30; Bhz = 45; break;
                case "±220": Hz = 15; Bhz = 15; break;
                case "±500": Hz = 20; Bhz = 20; break;
                case "±660": Hz = 20; Bhz = 20; break;
                case "±800": Hz = 30; Bhz = 45; break;
                case "±1100": Hz = 30; Bhz = 65; break;
            }
            return new double[] { Hz, Bhz };
        }

        /// <summary>
        /// 根据气象区名称，导线降温值，计算高度，获取不同气象条件的所有参数，返回一个气象区参数表的List<CalCondition>
        /// </summary>
        /// <param name="weathername">气象区名称</param>
        /// <param name="wirecool">线降温值</param>不再输入导线型号，而是直接输入导线降温值，这样就不必根据不同导线型号查找降温值了
        /// <param name="Grh">粗糙系数</param>
        /// <param name="Hjz">计算高度</param>
        /// <returns></returns>
        public static WeatherCondition GetWeatherCondition(string weathername, double wirecool, string Grh, double Hjz)
        {
            WeatherCondition W = new WeatherCondition();
            List<CalCondition> lstCalname = new List<CalCondition>();
            object[,] arr = WeathercalMethod(weathername, wirecool, Grh, Hjz);
            int rowCount = arr.GetLength(0);
            for (int i = 0; i < rowCount; i++)
            {
                lstCalname.Add(new CalCondition(Convert.ToString(arr[i, 0]), Convert.ToDouble(arr[i, 1]), Convert.ToDouble(arr[i, 2]), Convert.ToDouble(arr[i, 3])));
            }

            W.name = "";
            W.Hz = Hjz;
            W.calnum = lstCalname.Count();//行数
            W.calweather = lstCalname;
            return W;
        }
        /// <summary>
        /// 根据气象区名称，导线降温值，计算高度，获取不同气象条件的所有参数，返回一个气象区参数表
        /// </summary>
        /// <param name="weathername"></param>
        /// <param name="wirecool"></param>
        /// <param name="Grh"></param>
        /// <param name="Hjz"></param>
        /// <returns></returns>
        public static object[,] Weathercal(string weathername, double wirecool, string Grh, double Hjz)
        {
            object[,] arr = WeathercalMethod(weathername, wirecool, Grh, Hjz);
            return arr;
        }

        private static object[,] WeathercalMethod(string weathername, double wirecool, string Grh, double Hjz)
        {
            object[,] arr = new object[18, 4];//定义一个二维数组，盛放各工况的工况、气温、风速、覆冰
            //下面是气象条件的八个参数：
            string[] variables = weathername.Split('_'); // 分割字符串为数组
            double WindSpeed = Convert.ToDouble(variables[0]); //最大风速
            double IceThickness = Convert.ToDouble(variables[1]);//覆冰工况的覆冰厚度
            double LowTemp = Convert.ToDouble(variables[2]);//最低气温
            double AverageTemp = Convert.ToDouble(variables[3]);//平均气温
            double WindTemp = Convert.ToDouble(variables[4]);//大风同时气温
            double IceTemp = Convert.ToDouble(variables[5]);//覆冰同时气温
            double HighTemp = Convert.ToDouble(variables[6]);//最高气温
            string IceArea = variables[7];//冰区：轻L、中M、重H

            arr[0, 0] = "最低气温";
            arr[0, 1] = LowTemp;
            arr[0, 2] = 0;
            arr[0, 3] = 0;

            arr[1, 0] = "平均气温";
            arr[1, 1] = AverageTemp;
            arr[1, 2] = 0;
            arr[1, 3] = 0;

            arr[2, 0] = "最大风";//"最大风"工况，通常如果有冰，则最大风温度取-5，否则取10摄氏度，但沿海地区有特殊情况
            arr[2, 1] = WindTemp;
            arr[2, 2] = WindSpeed;
            arr[2, 3] = 0;

            arr[3, 0] = "覆冰";
            if (IceThickness > 0) //这里暂时设定如果无冰，则覆冰同时温度取5摄氏度，但沿海地区可能有特殊情况
            { arr[3, 1] = IceTemp; }
            else
            { arr[3, 1] = 5; }

            if (IceArea == "H")
            { arr[3, 2] = 15; }
            else
            { arr[3, 2] = 10; }
            arr[3, 3] = IceThickness;

            arr[4, 0] = "最高气温";
            arr[4, 1] = HighTemp;
            arr[4, 2] = 0;
            arr[4, 3] = 0;

            arr[5, 0] = "安装";
            //根据《电力工程设计手册2019年版》P290“气象参数选取与组合”自行总结，安装工况的气温与最低温之间大致有如下对应关系,后又对照《架空输电线路荷载规范》DL / T - 5551 - 2018，本总结也满足要求
            if (LowTemp > 0)
            { arr[5, 1] = LowTemp + 5; }
            else
            {
                if (LowTemp > -10)
                { arr[5, 1] = 0; }
                else
                {
                    if (LowTemp > -20)
                    { arr[5, 1] = -5; }
                    else
                    {
                        if (LowTemp > -30)
                        { arr[5, 1] = -10; }
                        else
                        { arr[5, 1] = -15; }
                    }
                }
            }
            arr[5, 2] = 10;
            arr[5, 3] = 0;

            arr[6, 0] = "外过电压无风";
            arr[6, 1] = 15;
            arr[6, 2] = 0;
            arr[6, 3] = 0;

            arr[7, 0] = "外过电压有风";
            arr[7, 1] = 15;
            switch (Grh)
            {
                case "A":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.12) > 35)
                    { arr[7, 2] = 15; }
                    else
                    { arr[7, 2] = 10; }
                    break;
                case "B":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.15) > 35)
                    { arr[7, 2] = 15; }
                    else
                    { arr[7, 2] = 10; }
                    break;
                case "C":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.22) > 35)
                    { arr[7, 2] = 15; }
                    else
                    { arr[7, 2] = 10; }
                    break;
                case "D":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.25) > 35)
                    { arr[7, 2] = 15; }
                    else
                    { arr[7, 2] = 10; }
                    break;
            }
            arr[7, 3] = 0;

            arr[8, 0] = "操作过电压";
            arr[8, 1] = AverageTemp;
            switch (Grh)
            {
                case "A":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.12) > 30)
                    { arr[8, 2] = Math.Round(WindSpeed * Math.Pow((Hjz * 0.1), 0.12) / 2, 2); }
                    else
                    { arr[8, 2] = 15; }
                    break;
                case "B":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.15) > 30)
                    { arr[8, 2] = Math.Round(WindSpeed * Math.Pow((Hjz * 0.1), 0.15) / 2, 2); }
                    else
                    { arr[8, 2] = 15; }
                    break;
                case "C":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.22) > 30)
                    { arr[8, 2] = Math.Round(WindSpeed * Math.Pow((Hjz * 0.1), 0.22) / 2, 2); }
                    else
                    { arr[8, 2] = 15; }
                    break;
                case "D":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.25) > 30)
                    { arr[8, 2] = Math.Round(WindSpeed * Math.Pow((Hjz * 0.1), 0.25) / 2, 2); }
                    else
                    { arr[8, 2] = 15; }
                    break;
            }
            arr[8, 3] = 0;

            arr[9, 0] = "安装降温"; //安装降温，需要根据导线型号查找导线降温值
            arr[9, 1] = Convert.ToDouble(arr[5, 1]) - wirecool;//安装气温-新线降温值
            arr[9, 2] = arr[5, 2];
            arr[9, 3] = arr[5, 3];

            arr[10, 0] = "V=5m/s";
            arr[10, 1] = arr[1, 1];
            arr[10, 2] = 5;
            arr[10, 3] = 0;

            arr[11, 0] = "带电作业";
            arr[11, 1] = 15;
            arr[11, 2] = 10;
            arr[11, 3] = 0;

            arr[12, 0] = "断线";
            if (Convert.ToDouble(arr[3, 3]) > 0) //如果有覆冰，则断线温度取-5°，如果没有则取5°
            { arr[12, 1] = -5; }
            else
            { arr[12, 1] = 5; }
            arr[12, 2] = 0;
            arr[12, 3] = arr[3, 3];

            arr[13, 0] = "断联";
            if (Convert.ToDouble(arr[3, 3]) > 0)
            { arr[13, 1] = -5; }
            else
            { arr[13, 1] = 5; }
            arr[13, 2] = 0;
            arr[13, 3] = 0;

            arr[14, 0] = "不均匀冰";
            arr[14, 1] = -5;
            arr[14, 2] = 10;
            arr[14, 3] = arr[3, 3];

            arr[15, 0] = "舞动";
            arr[15, 1] = -5;
            arr[15, 2] = 15;
            arr[15, 3] = 5;

            arr[16, 0] = "稀有覆冰";
            arr[16, 1] = -5;
            arr[16, 2] = 10;
            arr[16, 3] = arr[3, 3]; //暂取覆冰的数值

            arr[17, 0] = "稀有大风";
            arr[17, 1] = arr[2, 1]; //暂取大风的数值
            arr[17, 2] = arr[2, 2]; //暂取大风的数值
            arr[17, 3] = 0;
            return arr;
        }
    }
}

using System;


namespace OHLD
{
    class WeatherTable
    {
        /// <summary>
        /// 根据气象条件名称、导线型号、粗糙度类别、高度，从气象条件表中查询出对应的气象条件
        /// </summary>
        /// <param name="weathername"></param>
        /// <param name="wirecool"></param>
        /// <param name="Grh"></param>
        /// <param name="Hjz"></param>
        /// <returns></returns>
        public object[,] Weathercal(string weathername, double wirecool, string Grh, double Hjz)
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

            arr[0,0] = "最低气温";
            arr[0,1] = LowTemp;
            arr[0,2] = 0;
            arr[0,3] = 0;

            arr[1,0] = "平均气温";
            arr[1,1] = AverageTemp;
            arr[1,2] = 0;
            arr[1,3] = 0;

            arr[2,0] = "最大风";//"最大风"工况，通常如果有冰，则最大风温度取-5，否则取10摄氏度，但沿海地区有特殊情况
            arr[2,1] = WindTemp;
            arr[2,2] = WindSpeed;
            arr[2,3] = 0;

            arr[3,0] = "覆冰";
            if(IceThickness > 0) //这里暂时设定如果无冰，则覆冰同时温度取5摄氏度，但沿海地区可能有特殊情况
            { arr[3,1] = IceTemp; }
            else
            {arr[3,1] = 5;}

            if (IceArea == "H")
            {arr[3,2] = 15;}
            else
            {arr[3,2] = 10;}
            arr[3,3] = IceThickness;

            arr[4,0] = "最高气温";
            arr[4,1] = HighTemp;
            arr[4,2] = 0;
            arr[4,3] = 0;

            arr[5,0] = "安装";
            //根据《电力工程设计手册2019年版》P290“气象参数选取与组合”自行总结，安装工况的气温与最低温之间大致有如下对应关系,后又对照《架空输电线路荷载规范》DL / T - 5551 - 2018，本总结也满足要求
            if (LowTemp > 0)
            { arr[5,1] = LowTemp + 5; }            
            else
            {
                if (LowTemp > -10)
                {arr[5,1] = 0;}
                else
                {
                    if (LowTemp > -20)
                    {arr[5,1] = -5;}
                    else
                    {
                        if (LowTemp > -30)
                        {arr[5,1] = -10;}
                        else
                        {arr[5,1] = -15;}
                    }
                }
            }                   
            arr[5,2] = 10;
            arr[5,3] = 0;

            arr[6,0] = "外过电压无风";
            arr[6,1] = 15;
            arr[6,2] = 0;
            arr[6,3] = 0;

            arr[7,0] = "外过电压有风";
            arr[7,1] = 15;
            switch(Grh)
            {
                case "A":                    
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.12)  > 35)
                        {arr[7,2] = 15;}
                    else
                        { arr[7,2] = 10;}                    
                    break;
                case "B":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.15) > 35)
                    { arr[7,2] = 15; }
                    else
                    { arr[7,2] = 10; }
                    break;
                case "C":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.22) > 35)
                    {arr[7,2] = 15; }
                    else
                    { arr[7,2] = 10; }
                    break;
                case "D":
                    if (WindSpeed * Math.Pow((Hjz * 0.1), 0.25) > 35)
                    { arr[7,2] = 15;}
                    else
                    { arr[7,2] = 10;}
                    break;
            }
            arr[7,3] = 0;

            arr[8,0] = "操作过电压";
            arr[8,1] = AverageTemp;
            switch (Grh)
            {
                case "A":
                        if (WindSpeed * Math.Pow((Hjz * 0.1), 0.12) > 30)
                        {arr[8,2] = Math.Round(WindSpeed * Math.Pow((Hjz * 0.1), 0.12) / 2, 2);}
                        else
                        { arr[8,2] = 15; }
                    break;
                case "B":
                        if (WindSpeed * Math.Pow((Hjz * 0.1), 0.15) > 30)
                        { arr[8,2] = Math.Round(WindSpeed * Math.Pow((Hjz * 0.1), 0.15) / 2, 2); }
                        else
                        { arr[8,2] = 15; }
                    break;
                case "C":
                        if (WindSpeed * Math.Pow((Hjz * 0.1), 0.22) > 30)
                        { arr[8,2] = Math.Round(WindSpeed * Math.Pow((Hjz * 0.1), 0.22) / 2, 2); }
                        else
                        { arr[8,2] = 15; }
                        break;
                case "D":
                         if (WindSpeed * Math.Pow((Hjz * 0.1), 0.25) > 30)
                        { arr[8,2] = Math.Round(WindSpeed * Math.Pow((Hjz * 0.1), 0.25) / 2, 2); }
                        else
                        { arr[8,2] = 15; }
                        break;
            }
            arr[8,3] = 0;

            arr[9,0] = "安装降温"; //安装降温，需要根据导线型号查找导线降温值
            arr[9, 1] = Convert.ToDouble(arr[5, 1]) - wirecool;//安装气温-新线降温值
            arr[9,2] = arr[5,2];
            arr[9,3] = arr[5,3];

            arr[10,0] = "V=5m/s";
            arr[10,1] = arr[1,1];
            arr[10,2] = 5;
            arr[10,3] = 0;

            arr[11,0] = "带电作业";
            arr[11,1] = 15;
            arr[11,2] = 10;
            arr[11,3] = 0;

            arr[12,0] = "断线";
            if (Convert.ToDouble(arr[3,3]) > 0) //如果有覆冰，则断线温度取-5°，如果没有则取5°
            { arr[12,1] = -5; }
            else
            { arr[12,1] = 5; }    
            arr[12,2] = 0;
            arr[12,3] = arr[3,3];

            arr[13,0] = "断联";
            if (Convert.ToDouble(arr[3,3]) > 0)
            { arr[13,1] = -5; }
            else
            { arr[13,1] = 5; }    
            arr[13,2] = 0;
            arr[13,3] = 0;

            arr[14,0] = "不均匀冰";
            arr[14,1] = -5;
            arr[14,2] = 10;
            arr[14,3] = arr[3,3];

            arr[15,0] = "舞动";
            arr[15,1] = -5;
            arr[15,2] = 15;
            arr[15,3] = 5;

            arr[16,0] = "稀有覆冰";
            arr[16,1] = -5;
            arr[16,2] = 10;
            arr[16,3] = arr[3,3]; //暂取覆冰的数值

            arr[17,0] = "稀有大风";
            arr[17,1] = arr[2,1]; //暂取大风的数值
            arr[17,2] = arr[2,2]; //暂取大风的数值
            arr[17,3] = 0;
            return arr;
        }
        



    }
}

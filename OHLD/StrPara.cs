using System;
using OHLD.Model.Structure;
using OHLD.Common;
using MySql.Data.MySqlClient;

namespace OHLD
{
/// <summary>
/// 
/// </summary>
    public class StrPara
    {
        /// <summary>
        /// 
        /// </summary>
        /// <param name="strType">串型</param>
        /// <param name="strAngle">V串夹角(如为V串)</param>
        /// <param name="insMaterial"></param>
        /// <param name="insType">绝缘子型号</param>
        /// <param name="insNum">绝缘子数量</param>
        /// <returns></returns>
        //public object[] Strweight(string strType, string insMaterial, string insType, int insNum, double strAngle=0)//绝缘子串的串长\串重\受风面积等，周贺编写
        //{
        //    bool judNz = false;            
        //    double unitcountf1 = 0;//联间遮挡系数
        //    object[] arr = new object[22];//定义一个一维数组，盛放金具串的相关参数
        //                                  //计算得到的数组arr从0到20分别为：
        //                                  //0单肢复合绝缘子折算成盘型绝缘子片数”
        //                                  //1绝缘子总片数
        //                                  //2单片绝缘子质量（kg）
        //                                  //3单片绝缘子高度（mm）
        //                                  //4金具质量（kg）
        //                                  //5金具+绝缘子质量（kg）
        //                                  //6金具长（m）
        //                                  //7金具+绝缘子总长（m）
        //                                  //8金具覆冰增重折合绝缘子片数
        //                                  //9金具受风面积（m2）
        //                                  //10金具+绝缘子受风面积（m2）
        //                                  //11有没有完成金具串计算的提示说明
        //                                  //12联数，在荷载计算时需要用到而增加
        //                                  //13单片绝缘子受风面积（m2/片）
        //                                  //14金具串额定强度（kN）,刘耀中的软件要加
        //                                  //15硬跳支撑管型号
        //                                  //16硬跳支撑管质量（kg）
        //                                  //17硬跳支撑管长度(m)
        //                                  //18硬跳支撑管受风面积(m2)
        //                                  //19如果是V串，则反馈true，否则则是false
        //                                  //20如果是V串，则取出他的V串夹角
        //                                  //21如果是耐张串，则反馈true，否则则是false

        //    arr[11] = "数据库无此金具串";
        //    arr[19] = false;
        //    if (strAngle!=0)
        //        arr[20] = strAngle;
        //    else
        //        arr[20] = 0;
        //    arr[21] = false;
        //    if (string.IsNullOrEmpty(strType)) return arr;

        //    string query = "SELECT * FROM insulator_string WHERE Model=  @Model";
        //    var param = new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = strType };
        //    InsulatorString insulatorString = Global.dbSystem.GetDataTable(query, new[] { param }).ToSingleModel<InsulatorString>();
        //    if (insulatorString != null)
        //    {
        //        if (insulatorString.Type == "V型悬垂串" || insulatorString.Type == "V型跳线串")
        //        {
        //            arr[1] = insulatorString.Unitnum * insNum * 2; //绝缘子总片数
        //            arr[6] = Math.Round(insulatorString.Strlength_or_vstrleglength_no_adjustable * Math.Cos(strAngle / 2 / 180 * Global.Pi) + insulatorString.VstrLinkPlateHoleToWireLength, 2) / 1000; //V串金具长度，单位折成m
        //            arr[19] = true;
        //        }
        //        else
        //        {
        //            arr[1] = insulatorString.Unitnum * insNum * 1;//绝缘子总片数
        //            arr[6] = Math.Round(insulatorString.Strlength_or_vstrleglength_no_adjustable / 1000,2);//其他串金具长度，单位折成m
        //            arr[19] = false;
        //        }
        //        arr[4] = insulatorString.Weight;//金具总质量，kg
        //        arr[8] = insulatorString.Unitnum * insulatorString.Splitnum;//在计算金具覆冰增重时，周贺自己创的一个公式：金具折合绝缘子片数=金具串联数×导线分裂数，比如4联耐张串挂6分裂导线，默认这个金具串的金具等同于24片绝缘子
        //        arr[9] = insulatorString.Windarea;//金具受风面积，m2
        //        arr[11] = "完成计算!";
        //        arr[12] = insulatorString.Unitnum;//联数，在荷载计算时需要用到而增加
        //        arr[14] = insulatorString.Structuralstrength;//金具串额定强度（kN）,刘耀中的软件要加
        //        arr[15] = insulatorString.TxSupportTube;//硬跳支撑管型号
        //        arr[16] = insulatorString.TxSupportTubeWeight;//硬跳支撑管质量(kg)
        //        arr[17] = insulatorString.TxSupportTubeLength;//硬跳支撑管长度(m)
        //        arr[18] = insulatorString.TxSupportTubeWindarea;//硬跳支撑管受风面积(m2)
        //        if (insulatorString.Type == "耐张串" )
        //        {
        //            judNz = true;
        //            arr[21] = true;
        //            switch (insulatorString.Unitnum)
        //            {
        //                case 1:
        //                    unitcountf1 = 1;
        //                    break;
        //                case 2:
        //                    unitcountf1 = 1.5;
        //                    break;
        //                case 3:
        //                    unitcountf1 = 2;
        //                    break;
        //                case 4:
        //                    unitcountf1 = 3;
        //                    break;
        //                case 5:
        //                    unitcountf1 = 4;
        //                    break;
        //                case 6:
        //                    unitcountf1 = 4;
        //                    break;
        //                case 8:
        //                    unitcountf1 = 6;
        //                    break;
        //                default:
        //                    unitcountf1 = 0; // 未知联数默认返回0
        //                    break;
        //            }
        //        }
        //    }
        //    else
        //    { 
        //        return arr; 
        //    }

        //    if (Convert.ToString(arr[11]) != "数据库无此金具串")//确定有这个金具串
        //    { 
        //        if (insType == "" || insMaterial == "") //说明这个金具串无绝缘子
        //        {
        //            arr[2] = 0;
        //            arr[3] = 0;
        //            arr[0] = 0;
        //            arr[5] = arr[4]; //金具+绝缘子质量
        //            arr[7] = arr[6]; //金具+绝缘子总长，单位折成米
        //            arr[10] = Math.Round(Convert.ToDouble(arr[9]), 2); //受风面积
        //            arr[11] = "绝缘子数据不全或该金具串无绝缘子";
        //        }
        //        else //这个金具串有绝缘子
        //        {
        //            //query = "SELECT * FROM insulator WHERE Model = '"+ insType + "' AND Material = '"+ insMaterial + "'";
        //            string insQuery = "SELECT * FROM insulator WHERE Model = @Model AND Material = @Material";
        //            MySqlParameter[] insParams = new[]{new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = insType },new MySqlParameter("@Material", MySqlDbType.VarChar) { Value = insMaterial } };
        //            InsulatorX insulatorX = Global.dbSystem.GetDataTable(insQuery, insParams).ToSingleModel<InsulatorX>();
        //            if (insulatorX != null)//绝缘子能查到
        //            {
        //                arr[2] = insulatorX.Weight;//质量kg
        //                arr[3] = insulatorX.StructuralHeight;//结构高度mm
        //                if (insMaterial == "复合")
        //                { arr[0] = Math.Round(insulatorX.StructuralHeight / 240, 2); } //按照240mm盘型绝缘子折算复合绝缘子数量
        //                else
        //                { arr[0] = insNum; }
        //                arr[5] = Convert.ToInt16(arr[1]) * Convert.ToDouble(arr[2]) + Convert.ToDouble(arr[4]);//金具+绝缘子质量
        //                arr[7] = Math.Round(Convert.ToDouble(arr[6]) + insNum * Convert.ToDouble(arr[3]) / 1000 * Math.Cos(strAngle / 2 / 180 * Global.Pi), 2); //金具+绝缘子总长，单位折成米

        //                if(judNz == true)//如果是耐张串，考虑耐张串通常是各联都在一个水平面上依次铺开的，则考虑风吹遮挡系数
        //                {
        //                    arr[10] = Math.Round(Convert.ToDouble(arr[9]) + unitcountf1 * insulatorX.WindReceivedArea, 2);//耐张串的受风面积
        //                }
        //                else//其他的串即便是多联串，通常没有风吹遮挡关系，注：这里V串也不认为有遮挡关系。
        //                {
        //                    arr[10] = Math.Round(Convert.ToDouble(arr[9]) + Convert.ToDouble(arr[1]) * insulatorX.WindReceivedArea * Math.Cos(strAngle / 2 / 180 * Global.Pi), 2);//其他串总的受风面积
        //                }
        //                arr[11] = "完成计算!";
        //                arr[13] = insulatorX.WindReceivedArea;//单片绝缘子受风面积;
        //            }
        //            else //如果绝缘子栏有参数但数据库中没查到这个绝缘子
        //            {
        //                arr[2] = 0;
        //                arr[3] = 0;
        //                arr[0] = insNum;
        //                arr[5] = arr[4]; //金具+绝缘子质量
        //                arr[7] = arr[6]; //金具+绝缘子总长，单位折成米
        //                arr[10] = Math.Round(Convert.ToDouble(arr[9]), 2); //受风面积
        //                arr[11] = "数据库无此绝缘子";
        //                arr[13] = 0.01;//临时给这个绝缘子一个受风面积
        //            }
        //        }
        //    }
        //    return arr;
        //}

        public object[] Strweight(string strType, string insMaterial, string insType, int insNum, double strAngle = 0)
        {
            bool judNz = false;
            double unitcountf1 = 0;
            object[] arr = new object[22];//定义一个一维数组，盛放金具串的相关参数
                                          //计算得到的数组arr从0到20分别为：
                                          //0单肢复合绝缘子折算成盘型绝缘子片数”
                                          //1绝缘子总片数
                                          //2单片绝缘子质量（kg）
                                          //3单片绝缘子高度（mm）
                                          //4金具质量（kg）
                                          //5金具+绝缘子质量（kg）
                                          //6金具长（m）
                                          //7金具+绝缘子总长（m）
                                          //8金具覆冰增重折合绝缘子片数
                                          //9金具受风面积（m2）
                                          //10金具+绝缘子受风面积（m2）
                                          //11有没有完成金具串计算的提示说明
                                          //12联数，在荷载计算时需要用到而增加
                                          //13单片绝缘子受风面积（m2/片）
                                          //14金具串额定强度（kN）,刘耀中的软件要加
                                          //15硬跳支撑管型号
                                          //16硬跳支撑管质量（kg）
                                          //17硬跳支撑管长度(m)
                                          //18硬跳支撑管受风面积(m2)
                                          //19如果是V串，则反馈true，否则则是false
                                          //20如果是V串，则取出他的V串夹角
                                          //21如果是耐张串，则反馈true，否则则是false
            arr[11] = "数据库无此金具串";
            arr[19] = false;
            arr[20] = strAngle;
            arr[21] = false;

            if (string.IsNullOrEmpty(strType)) return arr;

            // ==========================================
            // 直接用全局缓存，不需要传参！
            // ==========================================
            CacheHelper.InsulatorStringCache.TryGetValue(strType, out InsulatorString insulatorString);

            if (insulatorString != null)
            {
                // 你的所有原有逻辑 100% 不变
                if (insulatorString.Type == "V型悬垂串" || insulatorString.Type == "V型跳线串")
                {
                    arr[1] = insulatorString.Unitnum * insNum * 2;
                    arr[6] = Math.Round(insulatorString.Strlength_or_vstrleglength_no_adjustable * Math.Cos(strAngle / 2 / 180 * Global.Pi) + insulatorString.VstrLinkPlateHoleToWireLength, 2) / 1000;
                    arr[19] = true;
                }
                else
                {
                    arr[1] = insulatorString.Unitnum * insNum;
                    arr[6] = Math.Round(insulatorString.Strlength_or_vstrleglength_no_adjustable / 1000, 2);
                    arr[19] = false;
                }

                arr[4] = insulatorString.Weight;
                arr[8] = insulatorString.Unitnum * insulatorString.Splitnum;
                arr[9] = insulatorString.Windarea;
                arr[11] = "完成计算!";
                arr[12] = insulatorString.Unitnum;
                arr[14] = insulatorString.Structuralstrength;
                arr[15] = insulatorString.TxSupportTube;
                arr[16] = insulatorString.TxSupportTubeWeight;
                arr[17] = insulatorString.TxSupportTubeLength;
                arr[18] = insulatorString.TxSupportTubeWindarea;

                if (insulatorString.Type == "耐张串")
                {
                    judNz = true;
                    arr[21] = true;
                    switch (insulatorString.Unitnum)
                    {
                        case 1: unitcountf1 = 1; break;
                        case 2: unitcountf1 = 1.5; break;
                        case 3: unitcountf1 = 2; break;
                        case 4: unitcountf1 = 3; break;
                        case 5: unitcountf1 = 4; break;
                        case 6: unitcountf1 = 4; break;
                        case 8: unitcountf1 = 6; break;
                        default: unitcountf1 = 0; break;
                    }
                }
            }
            else return arr;

            if (insType == "" || insMaterial == "")
            {
                arr[2] = 0; arr[3] = 0; arr[0] = 0;
                arr[5] = arr[4];
                arr[7] = arr[6];
                arr[10] = Math.Round(Convert.ToDouble(arr[9]), 2);
                arr[11] = "绝缘子数据不全或该金具串无绝缘子";
            }
            else
            {
                string key = insType + "_" + insMaterial;

                // ==========================================
                // 直接用全局缓存！
                // ==========================================
                CacheHelper.InsulatorXCache.TryGetValue(key, out InsulatorX insulatorX);

                if (insulatorX != null)
                {
                    arr[2] = insulatorX.Weight;
                    arr[3] = insulatorX.StructuralHeight;
                    arr[0] = insMaterial == "复合" ? Math.Round(insulatorX.StructuralHeight / 240, 2) : insNum;
                    arr[5] = Convert.ToInt16(arr[1]) * Convert.ToDouble(arr[2]) + Convert.ToDouble(arr[4]);
                    arr[7] = Math.Round(Convert.ToDouble(arr[6]) + insNum * Convert.ToDouble(arr[3]) / 1000 * Math.Cos(strAngle / 2 / 180 * Global.Pi), 2);

                    if (judNz)
                        arr[10] = Math.Round(Convert.ToDouble(arr[9]) + unitcountf1 * insulatorX.WindReceivedArea, 2);
                    else
                        arr[10] = Math.Round(Convert.ToDouble(arr[9]) + Convert.ToDouble(arr[1]) * insulatorX.WindReceivedArea * Math.Cos(strAngle / 2 / 180 * Global.Pi), 2);

                    arr[11] = "完成计算!";
                    arr[13] = insulatorX.WindReceivedArea;
                }
                else
                {
                    arr[2] = 0; arr[3] = 0; arr[0] = insNum;
                    arr[5] = arr[4];
                    arr[7] = arr[6];
                    arr[10] = Math.Round(Convert.ToDouble(arr[9]), 2);
                    arr[11] = "数据库无此绝缘子";
                    arr[13] = 0.01;
                }
            }
            return arr;
        }
        //public double StrLength(string strType, string insMaterial, string insType, int insNum)//耐张绝缘子串的串长，周贺编写
        //{
        //    double strLength = 0;
        //    string query = "SELECT DISTINCT Strlength_or_vstrleglength_no_adjustable FROM insulator_string WHERE Model=@Model";
        //    MySqlParameter[] strParams = new[] { new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = strType }};
        //    InsulatorString insulatorString = Global.dbSystem.GetDataTable(query, strParams).ToSingleModel<InsulatorString>();
        //    if (insulatorString != null)
        //    {strLength = Math.Round(insulatorString.Strlength_or_vstrleglength_no_adjustable, 2); }//金具长，单位mm

        //    query = "SELECT StructuralHeight FROM insulator WHERE Model = @Model AND Material = @Material";
        //    MySqlParameter[] insParams = new[] { new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = insType }, new MySqlParameter("@Material", MySqlDbType.VarChar) { Value = insMaterial } };
        //    InsulatorX insulatorX = Global.dbSystem.GetDataTable(query, insParams).ToSingleModel<InsulatorX>();
        //    if (insulatorX != null)
        //    {strLength = Math.Round((insulatorX.StructuralHeight * insNum + strLength) / 1000 ,2); } //金具+绝缘子总长，单位折成米
        //    return strLength;
        //}
        public double StrLength(string strType, string insMaterial, string insType, int insNum)//耐张绝缘子串的串长，周贺编写
        {
            double strLength = 0;

            // ===================== 从缓存取金具串 =====================
            if (CacheHelper.InsulatorStringCache.TryGetValue(strType, out InsulatorString insulatorString))
            {
                // 金具长度（mm）
                strLength = Math.Round(insulatorString.Strlength_or_vstrleglength_no_adjustable, 2);
            }

            // ===================== 从缓存取绝缘子 =====================
            string key = insType + "_" + insMaterial;
            if (CacheHelper.InsulatorXCache.TryGetValue(key, out InsulatorX insulatorX))
            {
                // 金具 + 绝缘子总长（转成米）
                strLength = Math.Round((insulatorX.StructuralHeight * insNum + strLength) / 1000, 2);
            }

            return strLength;
        }

    }
}

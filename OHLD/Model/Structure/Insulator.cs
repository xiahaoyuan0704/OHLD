using MySql.Data.MySqlClient;
using OHLD.Common;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// 绝缘子串参数表
    /// </summary>
    public class Insulator
    {
        /// <summary>
        /// 绝缘串代号
        /// </summary>
        public string name { get; set; }

        /// <summary>
        /// 总长度(m)
        /// </summary>
        public double len { get; set; }

        /// <summary>
        /// 总质量(kg)
        /// </summary>
        public double weight { get; set; }

        /// <summary>
        /// 联数
        /// </summary>
        public double unitnum { get; set; }

        /// <summary>
        /// 每肢实际绝缘子片数，用于和该型绝缘子的受风面积windarea相乘，来计算整串的实际受风面积。例如复合绝缘子，每肢实际绝缘子通常是1。
        /// </summary>
        public double insnum { get; set; }

        /// <summary>
        /// 每肢绝缘子等效片数，如果是盘形绝缘子，则与insnum数量一致；如果是复合绝缘子，为了计算覆冰质量，则按照复合绝缘子长度除以240mm，得到的数量等效为盘形绝缘子数量，再按照这个等效数量考虑覆冰质量。
        /// </summary>
        public double insnum_equivalent { get; set; }

        /// <summary>
        /// 金具的受风面积(m^2) 
        /// </summary>
        public double strwindarea { get; set; }
        /// <summary>
        /// 单片绝缘子的受风面积(m^2/片) 
        /// </summary>
        public double windarea { get; set; }

        /// <summary>
        /// 金具覆冰增重折合绝缘子片数-8
        /// </summary>
        public double str_equivalent_insnum { get; set; }

        /// <summary>
        /// 绝缘串是不是耐张串，用来计算遮挡系数，本程序默认只有耐张串才有遮挡系数-V
        /// </summary>
        public bool isvstr { get; set; }

        /// <summary>
        /// 绝缘串V串夹角，V串才有，其他的都是0
        /// </summary>
        public double vstrangle { get; set; }

        /// <summary>
        /// 绝缘串是不是耐张串，用来计算遮挡系数，本程序默认只有耐张串才有遮挡系数
        /// </summary>
        public bool isnzstr { get; set; }

        /// <summary>
        /// 绝缘串强度(kN)，有绝缘子时取绝缘子的，没有绝缘子就取金具的，但是这存在一个问题：如果金具是70kN级别，但绝缘子选择120kN的，那么金具串强度会是12吨。
        /// </summary>
        public double strength { get; set; }
        
        /// <summary>
        /// 运行安全系数
        /// </summary>
        public double coffMaxload { get; set; }

        /// <summary>
        /// 年平荷载安全系数
        /// </summary>
        public double coffEverydayload { get; set; }

        /// <summary>
        /// 断线荷载安全系数
        /// </summary>
        public double coffLinebreakage { get; set; }

        /// <summary>
        /// 断联荷载安全系数
        /// </summary>
        public double coffStrbreakage { get; set; }

        /// <summary>
        /// 稀有荷载安全系数
        /// </summary>
        public double coffRare { get; set; }

        public Insulator()
        {
        }

        public Insulator(string name, double len, double weight, double unitnum, double insnum, double insnum_equivalent, double strwindarea, double windarea, double str_equivalent_insnum, bool isvstr, double vstrangle, bool isnzstr,double strength, double coffMaxload, double coffEverydayload, double coffLinebreakage, double coffStrbreakage, double coffRare)
        {
            this.name = name;
            this.len = len;
            this.weight = weight;
            this.unitnum = unitnum;
            this.insnum = insnum;
            this.insnum_equivalent = insnum_equivalent;
            this.strwindarea = strwindarea;
            this.windarea = windarea;
            this.str_equivalent_insnum = str_equivalent_insnum;
            this.isvstr = isvstr;
            this.vstrangle = vstrangle;
            this.isnzstr = isnzstr;
            this.strength = strength;
            this.coffMaxload = coffMaxload;
            this.coffEverydayload = coffEverydayload;
            this.coffLinebreakage = coffLinebreakage;
            this.coffStrbreakage = coffStrbreakage;
            this.coffRare = coffRare;
        }


        /// <summary>
        /// 核心方法：根据金具串参数计算绝缘子串完整属性（替代原StrPara.Strweight方法）
        /// </summary>
        /// <param name="strType">金具串型号</param>
        /// <param name="strAngle">串角度</param>
        /// <param name="insMaterial">绝缘子材料（如复合）</param>
        /// <param name="insType">绝缘子型号</param>
        /// <param name="insNum">绝缘子数量</param>
        /// <returns>计算结果提示信息</returns>
        public string CalInsPara(string strType, string insMaterial, string insType, int insNum, double strAngle = 0)
        {
            // 1. 基础校验
            if (string.IsNullOrWhiteSpace(strType))
            {
                return "金具串型号不能为空";
            }

            try
            {
                // 2. 查询金具串数据
                string fittingQuery = "SELECT * FROM insulator_string WHERE Model = @Model";
                MySqlParameter fittingParam = new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = strType };
                InsulatorString insulatorString = Global.dbSystem.GetDataTable(fittingQuery, new[] { fittingParam }) ?.ToSingleModel<InsulatorString>();

                if (insulatorString == null)
                {
                    return "数据库无此金具串";
                }

                // 3. 初始化金具串基础属性
                InitFittingParams(insulatorString, insNum, strAngle);

                // 4. 计算遮挡系数（本程序仅考虑耐张串有遮挡系数，悬垂串和V串默认没有遮挡）
                double unitcountf1 = 0;
                if (isnzstr)
                {
                    unitcountf1 = GetLineCountFactor(Convert.ToInt16(unitnum));
                }

                // 5. 初始化绝缘子相关属性
                return InitInsulatorParams(insulatorString, insMaterial, insType, insNum, unitcountf1, strAngle);
            }
            catch (Exception ex)
            {
                return $"计算异常：{ex.Message}";
            }
        }
        /// <summary>
        /// 
        /// </summary>
        /// <param name="insulatorString"></param>
        /// <param name="strAngle"></param>
        /// <param name="insNum"></param>
        private void InitFittingParams(InsulatorString insulatorString, int insNum, double strAngle=0)
        {
            // 标记V串/耐张串
            isvstr = insulatorString.Type == "V型悬垂串" || insulatorString.Type == "V型跳线串";
            isnzstr = insulatorString.Type == "耐张串";
            vstrangle = strAngle;

            // 绝缘子总片数
            insnum = insulatorString.Unitnum * insNum * (isvstr ? 2 : 1);

            // 金具长度（转换为米）
            double fittingLength = isvstr? Math.Round((insulatorString.Strlength_or_vstrleglength_no_adjustable * Math.Cos(strAngle / 2 / 180 * Global.Pi)
                              + insulatorString.VstrLinkPlateHoleToWireLength), 2) / 1000
                : Math.Round(insulatorString.Strlength_or_vstrleglength_no_adjustable / 1000, 2);

            // 金具基础参数
            unitnum = insulatorString.Unitnum;//联数
            str_equivalent_insnum = insulatorString.Unitnum * insulatorString.Splitnum;//在计算金具覆冰增重时，周贺自己创的一个公式：金具折合绝缘子片数=金具串联数×导线分裂数，比如4联耐张串挂6分裂导线，默认这个金具串的金具等同于24片绝缘子
            strwindarea = insulatorString.Windarea;
            strength = insulatorString.Structuralstrength * insulatorString.Unitnum;

            // 临时存储金具重量（后续结合绝缘子重量计算总重量）
            double fittingWeight = insulatorString.Weight;

            // 初始化总长度/总重量（后续补充绝缘子部分）
            len = fittingLength;
            weight = fittingWeight;
            //初始化各种安全系数（后续如有绝缘子则再修改）
            coffMaxload = Global.CalPara.coffMaxload_Hardw;//最大使用荷载安全系数，取金具的
            coffEverydayload = Global.CalPara.coffEverydayload_Hardw;// 年平安全系数，没有绝缘子时，取金具的
            coffLinebreakage = Global.CalPara.coffLinebreakage_Hardw;// 断线安全系数，没有绝缘子时，取金具的
            coffStrbreakage = Global.CalPara.coffStrbreakage_Hardw;// 断联安全系数，没有绝缘子时，取金具的
            coffRare = Global.CalPara.coffRare_Hardw;//稀有安全系数，没有绝缘子时，取金具的
        }

        /// <summary>
        /// 初始化绝缘子相关参数
        /// </summary>
        private string InitInsulatorParams(InsulatorString insulatorString, string insMaterial,string insType, int insNum, double linecountf1, double strAngle=0)
        {
            // 绝缘子参数为空：仅保留金具参数
            if (string.IsNullOrWhiteSpace(insType) || string.IsNullOrWhiteSpace(insMaterial))
            {
                insnum_equivalent = 0;
                windarea = 0.01; // 默认单片受风面积
                len = Math.Round(len, 2);
                weight = Math.Round(weight, 2);
                strwindarea = Math.Round(strwindarea, 2);
                return "绝缘子数据不全或该金具串无绝缘子";
            }
            name = insulatorString.Model + "_" + insType + insMaterial+ "_"+ insNum.ToString();

            // 查询绝缘子数据（参数化查询，避免注入）
            string insQuery = "SELECT * FROM insulator WHERE Model = @Model AND Material = @Material";
            MySqlParameter[] insParams = new[]
            {
                new MySqlParameter("@Model", MySqlDbType.VarChar) { Value = insType },
                new MySqlParameter("@Material", MySqlDbType.VarChar) { Value = insMaterial }
            };
            InsulatorX insulatorX = Global.dbSystem.GetDataTable(insQuery, insParams)?.ToSingleModel<InsulatorX>();

            // 绝缘子数据不存在
            if (insulatorX == null)
            {
                insnum_equivalent = insNum;
                windarea = 0.01; // 默认值
                len = Math.Round(len, 2);
                weight = Math.Round(weight, 2);
                strwindarea = Math.Round(strwindarea, 2);
                return "数据库无此绝缘子";
            }
            else// 绝缘子数据存在：计算完整参数
            { 
                double singleInsWeight = insulatorX.Weight;
                double singleInsHeight = insulatorX.StructuralHeight;
                windarea = insulatorX.WindReceivedArea;
                coffMaxload = insMaterial == "复合" ? Global.CalPara.coffMaxload_RIns : Global.CalPara.coffMaxload_PIns;//最大运行安全系数，通常为覆冰或最大风时的安全系数。
                coffEverydayload = Global.CalPara.coffEverydayload_Ins;// 年平荷载安全系数，有绝缘子时，取4
                coffLinebreakage = Global.CalPara.coffLinebreakage_Ins;// 断线安全系数，有绝缘子时，取1.8
                coffStrbreakage = Global.CalPara.coffStrbreakage_Ins;// 断联安全系数，有绝缘子时，取1.5
                coffRare = Global.CalPara.coffRare_Ins;// 稀有安全系数，有绝缘子时，取1.5

                // 等效片数（复合绝缘子特殊处理）
                insnum_equivalent = insMaterial == "复合"? Math.Round(singleInsHeight / 240.0, 2): insNum;
                
                // 总重量 = 绝缘子总重量 + 金具重量
                double insulatorTotalWeight = Convert.ToInt16(insNum) * singleInsWeight;
                weight = Math.Round(insulatorTotalWeight + weight, 2);

                // 总长度 = 金具长度 + 绝缘子总高度（考虑角度）
                double insulatorTotalHeight = insNum * singleInsHeight / 1000 * Math.Cos(strAngle / 2 / 180 * Global.Pi);
                len = Math.Round(len + insulatorTotalHeight, 2);

                // 总受风面积（区分耐张串/非耐张串）
                strwindarea = isnzstr? Math.Round(strwindarea + linecountf1 * windarea, 2)
                    : Math.Round(strwindarea + Convert.ToInt16(insNum) * windarea * Math.Cos(strAngle / 2 / 180 * Global.Pi), 2);

                //绝缘串强度，有绝缘子时取绝缘子的，没有绝缘子就取金具的，这存在一个问题：如果金具是7吨级别，但绝缘子选择12吨的，那么金具串强度会是12吨。
                strength = insulatorX.DestroyLoad * insulatorString.Unitnum;

                return "完成计算!";
            }
        }

        /// <summary>
        /// 获取耐张串遮挡系数
        /// </summary>
        private double GetLineCountFactor(int unitNum)
        {
            double unitcountf1; // 初始化默认值
            switch (unitNum)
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
            return unitcountf1;
        }
        /// <summary>
        /// 获取耐张串遮挡系数
        /// </summary>

        public static string ColumnCHName(string columnName)
        {
            switch (columnName)
            {
                case "name": return "绝缘串代号";
                case "len": return "总长度(m)";
                case "weight": return "重量(kg)";
                case "unitnum": return "联数";
                case "insnum": return "每肢绝缘子实际片数";
                case "insnum_equivalent": return "每肢绝缘子等效片数，用于覆冰质量计算";
                case "windarea": return "单片绝缘子的受风面积(m^2 /片)";
                case "strwindarea": return "金具受风面积(m^2 /片)";
                case "str_equivalent_insnum": return "金具覆冰增重折合绝缘子片数";
                case "judvstr": return "是否是V串"; 
                case "vstrangle":return "V串夹角度数";
                case "judnz":return "是否是耐张串";
                case "strength": return "绝缘串强度(kN)";
                case "coffMaxload": return "最大使用荷载安全系数";
                case "coffEverydayload": return "常年荷载安全系数";
                case "coffLinebreakage": return "断线荷载安全系数";
                case "coffStrbreakage": return "断联荷载安全系数";
                case "coffRare": return "稀有荷载安全系数";


            }
            return null;
        }
        public static string ColumnReAS(string[] columns)
        {
            if (columns == null)
            {
                columns = new string[] { "name", "len", "weight", "unitnum", "insnum", "insnum_equivalent", "strwindarea", "windarea", "str_equivalent_insnum", "judvstr", "vstrangle", "judnz", "strength", "coffMaxload", "coffEverydayload", "coffLinebreakage", "coffStrbreakage", "coffRare" };
            }
            List<string> asArr = new List<string>();
            foreach (string c in columns)
            {

                string reName = ColumnCHName(c);
                if (reName != null)
                {
                    asArr.Add("[" + c + "] AS [" + reName + "]");
                }
            }
            return string.Join(",", asArr);
        }
    }
}

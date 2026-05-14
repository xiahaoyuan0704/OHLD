using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// 导线或地线定位检查表
    /// </summary>
    public class Checklist
    {


        /// <summary>
        /// 杆塔编号
        /// </summary>
        public string TowerID { get; set; }

        /// <summary>
        /// 杆塔类型
        /// </summary>
        public string TowerType { get; set; }

        /// <summary>
        /// 杆号型号
        /// </summary>
        public string TowerNameID { get; set; }

        /// <summary>
        /// 档距(m) 
        /// </summary>
        public double Span { get; set; }

        /// <summary>
        /// 地线绝缘子串2
        /// </气象区>
        public string WeatherName { get; set; }

        /// <summary>
        /// 导线型号
        /// </summary>
        public string WireName { get; set; }

        /// <summary>
        /// 导线挂点高差(m)
        /// </summary>
        public double HeightDifference { get; set; }

        /// <summary>
        /// 导线分裂数
        /// </summary>
        public double subnum { get; set; }

        /// <summary>
        /// 导线安全系数
        /// </summary>
        public double fsafety { get; set; }

        /// <summary>
        /// 导线年平系数
        /// </summary>
        public double everydaytension { get; set; }

        /// <summary>
        /// 导线绝缘子串1
        /// </summary>
        public string insulator1 { get; set; }
        /// <summary>
        /// 导线绝缘子串2
        /// </summary>
        public string insulator2 { get; set; }

        //构造函数
        public Checklist(string towerID, string towerType, string towerNameID, double span, string weatherName, string wireName, double heightDifference, double subnum, double fsafety, double everydaytension, string insulator1, string insulator2)
        {
            TowerID = towerID;
            TowerType = towerType;
            TowerNameID = towerNameID;
            Span = span;
            WeatherName = weatherName;
            WireName = wireName;
            HeightDifference = heightDifference;
            this.subnum = subnum;
            this.fsafety = fsafety;
            this.everydaytension = everydaytension;
            this.insulator1 = insulator1;
            this.insulator2 = insulator2;
        }

        //构造函数
        public Checklist(object[] itemArray)
        {
            TowerID = itemArray[0].ToString();
            TowerType = itemArray[1].ToString();
            TowerNameID = itemArray[2].ToString();
            Span = double.Parse(itemArray[3].ToString());
            WeatherName = itemArray[4].ToString();
            WireName = itemArray[5].ToString();
            HeightDifference = double.Parse(itemArray[6].ToString());
            subnum = double.Parse(itemArray[7].ToString());
            fsafety = double.Parse(itemArray[8].ToString());
            everydaytension = double.Parse(itemArray[9].ToString());
            insulator1 = itemArray[10].ToString();
            insulator2 = itemArray[11].ToString();
        }
    }
}

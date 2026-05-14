using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class StrAdj_hangingdata
    {
        /// <summary>
        /// 杆塔模块
        /// </summary>
        public string TowerModule { get; set; }
        /// <summary>
        /// 杆塔模块类别
        /// </summary>
        public string TowerModuleType { get; set; }
        /// <summary>
        /// 塔上每个金具串挂点数
        /// </summary>
        public int HangingNumPerStr { get; set; }
        /// <summary>
        /// 挂点1所在位置(转角内侧or转角外侧or塔身)
        /// </summary>
        public string HangingP01_Loc { get; set; }
        /// <summary>
        /// 挂点1 S(mm)
        /// </summary>
        public int HangingP01_S { get; set; }
        /// <summary>
        /// 挂点1 L(mm)
        /// </summary>
        public int HangingP01_L { get; set; }
        /// <summary>
        /// 挂点2所在位置(转角内侧or转角外侧or塔身)
        /// </summary>
        public string HangingP02_Loc { get; set; }
        /// <summary>
        /// 挂点2 S(mm)
        /// </summary>
        public int HangingP02_S { get; set; }
        /// <summary>
        /// 挂点2 L(mm)
        /// </summary>
        public int HangingP02_L { get; set; }
        /// <summary>
        /// 挂点3所在位置(转角内侧or转角外侧or塔身)
        /// </summary>
        public string HangingP03_Loc { get; set; }
        /// <summary>
        /// 挂点3 S(mm)
        /// </summary>
        public int HangingP03_S { get; set; }
        /// <summary>
        /// 挂点3 L(mm)
        /// </summary>
        public int HangingP03_L { get; set; }
        /// <summary>
        /// 挂点4所在位置(转角内侧or转角外侧or塔身)
        /// </summary>
        public string HangingP04_Loc { get; set; }
        /// <summary>
        /// 挂点4 S(mm)
        /// </summary>
        public int HangingP04_S { get; set; }
        /// <summary>
        /// 挂点4 L(mm)
        /// </summary>
        public int HangingP04_L { get; set; }
        /// <summary>
        /// 挂点5所在位置(转角内侧or转角外侧or塔身)
        /// </summary>
        public string HangingP05_Loc { get; set; }
        /// <summary>
        /// 挂点5 S(mm)
        /// </summary>
        public int HangingP05_S { get; set; }
        /// <summary>
        /// 挂点5 L(mm)
        /// </summary>
        public int HangingP05_L { get; set; }
        /// <summary>
        /// 挂点6所在位置(转角内侧or转角外侧or塔身)
        /// </summary>
        public string HangingP06_Loc { get; set; }
        /// <summary>
        /// 挂点6 S(mm)
        /// </summary>
        public int HangingP06_S { get; set; }
        /// <summary>
        /// 挂点6 L(mm)
        /// </summary>
        public int HangingP06_L { get; set; }

        public StrAdj_hangingdata()
        { }
        public StrAdj_hangingdata(string _TowerModule, string _TowerModuleType, int _HangingNumPerStr, 
            string _HangingP01_Loc, int _HangingP01_S, int _HangingP01_L, 
            string _HangingP02_Loc, int _HangingP02_S, int _HangingP02_L,
            string _HangingP03_Loc, int _HangingP03_S, int _HangingP03_L,
            string _HangingP04_Loc, int _HangingP04_S, int _HangingP04_L,
            string _HangingP05_Loc, int _HangingP05_S, int _HangingP05_L,
            string _HangingP06_Loc, int _HangingP06_S, int _HangingP06_L)
        {
            this.TowerModule = _TowerModule;
            this.TowerModuleType = _TowerModuleType;
            this.HangingNumPerStr = _HangingNumPerStr;
            this.HangingP01_Loc = _HangingP01_Loc;
            this.HangingP01_S = _HangingP01_S;
            this.HangingP01_L = _HangingP01_L;

            this.HangingP02_Loc = _HangingP02_Loc;
            this.HangingP02_S = _HangingP02_S;
            this.HangingP02_L = _HangingP02_L;

            this.HangingP03_Loc = _HangingP03_Loc;
            this.HangingP03_S = _HangingP03_S;
            this.HangingP03_L = _HangingP03_L;

            this.HangingP04_Loc = _HangingP04_Loc;
            this.HangingP04_S = _HangingP04_S;
            this.HangingP04_L = _HangingP04_L;

            this.HangingP05_Loc = _HangingP05_Loc;
            this.HangingP05_S = _HangingP05_S;
            this.HangingP05_L = _HangingP05_L;

            this.HangingP06_Loc = _HangingP06_Loc;
            this.HangingP06_S = _HangingP06_S;
            this.HangingP06_L = _HangingP06_L;
        }


    }
}

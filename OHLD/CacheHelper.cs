using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Collections.Generic;
using OHLD.Model.Structure; // 你自己的命名空间

namespace OHLD
{
    public static class CacheHelper
    {
        // 全局静态缓存：所有绝缘子串
        public static Dictionary<string, InsulatorString> InsulatorStringCache { get; set; }

        // 全局静态缓存：所有绝缘子
        public static Dictionary<string, InsulatorX> InsulatorXCache { get; set; }



    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD.Model.Structure
{
    /// <summary>
    /// TreeView的Tag 类
    /// </summary>
    public class TreeNodeTag
    {
        /// <summary>
        /// 展示时执行的sql
        /// </summary>
        public string expandsql { get; set; }

        /// <summary>
        /// 点击时执行的sql
        /// </summary>
        public string clicksql { get; set; }

        /// <summary>
        /// 下级
        /// </summary>
        public TreeNodeTag childTag { get; set; }


        public TreeNodeTag(string expandsql, string clicksql, TreeNodeTag childTag)
        {
            this.expandsql = expandsql;
            this.clicksql = clicksql;
            this.childTag = childTag;
        }
    }
}

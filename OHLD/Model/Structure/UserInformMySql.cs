using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model.Structure
{
    class UserInformMySql
    {
        /// <summary>
        /// rtx账号
        /// </summary>
        public string UserRTX { get; set; }
        /// <summary>
        /// 密码
        /// </summary>
        public string Password { get; set; }
        /// <summary>
        /// 用户名
        /// </summary>
        public string UserName { get; set; }
        /// <summary>
        /// 是否管理员
        /// </summary>
        public int AdministratorOrNot { get; set; }
        /// <summary>
        /// 最近登录时间
        /// </summary>
        public string LastLoginTime { get; set; }        
        /// <summary>
        /// 登录次数
        /// </summary>
        public int NumberOfLogins { get; set; }


        public UserInformMySql()
        { }
        public UserInformMySql(string _UserRTX, string _Password, string _UserName, int _AdministratorOrNot,string _LastLoginTime, int _NumberOfLogins)
        {

            this.UserRTX = _UserRTX;
            this.Password = _Password;
            this.UserName = _UserName;
            this.AdministratorOrNot = _AdministratorOrNot;
            this.LastLoginTime = _LastLoginTime;
            this.NumberOfLogins = _NumberOfLogins;
        }


    }
}

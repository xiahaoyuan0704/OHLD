using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace OHLD.Model
{
    public class UserInform
    {

        /// <summary>
        /// ID
        /// </summary>
        public int ID { get; set; }

        /// <summary>
        /// rtx账号
        /// </summary>
        public string UserRTX { get; set; }
        /// <summary>
        /// 密码
        /// </summary>
        public string Password_1 { get; set; }
        /// <summary>
        /// 用户名
        /// </summary>
        public string UserName { get; set; }
        /// <summary>
        /// 最近登录时间
        /// </summary>
        public string LastLoginTime { get; set; }
        /// <summary>
        /// 登录次数
        /// </summary>
        public int NumberOfLogins { get; set; }


        public UserInform()
        { }
        public UserInform(int _ID, string _UserRTX, string _Password_1, string _UserName, string _LastLoginTime,int _NumberOfLogins)
        {
            this.ID = _ID;
            this.UserRTX = _UserRTX;
            this.Password_1 = _Password_1;
            this.UserName = _UserName;
            this.LastLoginTime = _LastLoginTime;
            this.NumberOfLogins = _NumberOfLogins;
        }
    }
}

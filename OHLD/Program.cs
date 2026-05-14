using DevExpress.LookAndFeel;
using DevExpress.Skins;
using DevExpress.UserSkins;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using System.Diagnostics;
using System.IO;
using System.Text;
using MySql.Data.MySqlClient;
using OHLD.UI;
namespace OHLD
    
{
    static class Program
    {
        public static void UpdateLoginCount(string functionName)
        {
            const int maxCount = 1000000;
            int logins_num = 0;

            MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString);
            conn.Open();
            string strSql = @"SELECT count FROM usecount WHERE functionName = @functionName";

            MySqlCommand comm = new MySqlCommand(strSql, conn);
            comm.Parameters.AddWithValue("@functionName", functionName); // 这里补上参数，原代码漏了

            using (MySqlDataReader dr0 = comm.ExecuteReader())
            {
                if (dr0.Read())
                {
                    int index = dr0.GetOrdinal("count");
                    if (!dr0.IsDBNull(index))
                    {
                        int.TryParse(dr0["count"].ToString(), out logins_num);
                    }
                }
                dr0.Close();
            }
            conn.Close();

            int newCount = logins_num >= maxCount ? 1 : logins_num + 1;
            using (MySqlConnection conn01 = new MySqlConnection(Global.SQLConnectionString))
            {
                string query = "UPDATE usecount SET count = @count WHERE functionName = @functionName";
                MySqlCommand cmd = new MySqlCommand(query, conn01);
                cmd.Parameters.AddWithValue("@count", newCount);
                cmd.Parameters.AddWithValue("@functionName", functionName);

                conn01.Open();
                int result = cmd.ExecuteNonQuery();
                conn01.Close();
            }
        }
        public static LoginUser User { get; set; } // 用户名
        public struct LoginUser
        {
            public string name;
            public string password;
            public int UsingNum;// 用于盛放登录次数
            public string Permit;
        }
        /// <summary>
        /// The main entry point for the application.
        /// </summary>
        [STAThread]
        static void Main()
        {
            // 使用DevExpress皮肤
            DevExpress.UserSkins.BonusSkins.Register();
            SkinManager.EnableFormSkins();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            // 禁止重复启动
            if (Process.GetProcessesByName(Process.GetCurrentProcess().ProcessName).Length > 1)
            {
                MessageBox.Show("当前程序已启动，请不要重复启动!", "禁止运行 ", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try // 测试数据库连接情况,并检测版本更新
            {
                using (var conn = new MySqlConnection(Global.SQLConnectionString)) // 连接腾讯云数据库
                {
                    conn.Open();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "数据库连接失败，系统无法登录，请检查网络连接！");
                return;
            }

            Application.Run(new FrmLogin()); // 打开登录界面,并执行程序

            if (Global.LoginOK)
            {
                Application.Run(new OverHLDesign()); // 打开架空输电线路数字化设计软件,并执行程序
            }

        }
    }
}

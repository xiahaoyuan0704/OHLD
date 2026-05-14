
using MySql.Data.MySqlClient;
using System;
using System.Windows.Forms;
using System.Data.OleDb;//连接本地access数据库需要使用这个命名空间
using OHLD.Common;
using OHLD.UI;
using OHLD.Model;
using OHLD.Model.Structure;
using System.Net.NetworkInformation;
using System.Linq;


namespace OHLD.UI
{

    public partial class FrmLogin : DevExpress.XtraEditors.XtraForm
    {        
        public FrmLogin()
        {
            InitializeComponent();
        }
        private void FrmLogin_Load(object sender, EventArgs e)//界面打开时需要加载的内容
        {
            // 1连接本地数据库form_projectinform表填，写入工程基本参数
            string query = "SELECT DISTINCT UserRTX,Password_1 FROM userinform";
            UserInform userInform = Global.dbProject.GetDataTable(query, null).ToSingleModel<UserInform>();
            AccessDBHelper.FillComboBoxFromOleDb(query, this.UserRtxComb, "UserRTX", Global.LocalConnectionString);
            PasswordText.Text= userInform.Password_1;
            rememberPW.Checked = true;
        }
        private void Btnok_Click(object sender, EventArgs e)//1点击“确定”按钮后需要发生的动作
        {
            if (UserRtxComb.Text == "" || PasswordText.Text == "")
            {
                MessageBox.Show("用户名或密码不能为空！", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            // ✅ 获取本机MAC地址
            string currentMac = NetworkInterface
                .GetAllNetworkInterfaces()
                .Where(nic =>
                    // 只保留 以太网 + WIFI 真实物理网卡
                    (nic.NetworkInterfaceType == NetworkInterfaceType.Ethernet ||
                     nic.NetworkInterfaceType == NetworkInterfaceType.Wireless80211) &&
                    // 必须是启用状态
                    nic.OperationalStatus == OperationalStatus.Up &&
                    // 排除虚拟网卡、虚拟机网卡（关键！）
                    !nic.Description.Contains("Virtual") &&
                    !nic.Description.Contains("VMware") &&
                    !nic.Description.Contains("Hyper-V") &&
                    !nic.Description.Contains("Tunnel") &&
                    !nic.Description.Contains("Bluetooth") &&
                    // 必须有MAC地址
                    nic.GetPhysicalAddress().ToString().Length >= 12)
                // 优先取有线网卡，更稳定
                .OrderBy(nic => nic.NetworkInterfaceType == NetworkInterfaceType.Ethernet ? 0 : 1)
                .FirstOrDefault()
                ?.GetPhysicalAddress()
                .ToString()
                ?.Trim() ?? "";

            MySqlConnection conn = new MySqlConnection(Global.SQLConnectionString);
            string password = "";
            int logins_num = 0;
            string storedMac = ""; // 云端存储的MAC
            try
            {
                conn.Open();
                string strSql = @"SELECT UserRTX, Password, UserName, AdministratorOrNot, NumberOfLogins, MACAddress 
                          FROM userinform WHERE UserRTX = @RTX";

                MySqlCommand comm = new MySqlCommand(strSql, conn);
                comm.Parameters.AddWithValue("@RTX", UserRtxComb.Text);

                using (MySqlDataReader dr0 = comm.ExecuteReader())
                {
                    if (dr0.Read())
                    {
                        password = dr0["Password"].ToString();
                        Global.Username = dr0["UserName"].ToString();
                        Global.UserRtx = dr0["UserRTX"].ToString();
                        Global.PWD = password;
                        //logins_num = int.Parse(dr0["NumberOfLogins"].ToString());
                        int index = dr0.GetOrdinal("NumberOfLogins"); // 获取列的索引
                        if (dr0.IsDBNull(index))
                        {
                            logins_num = 0;
                        }
                        else
                        {
                            int.TryParse(dr0["NumberOfLogins"].ToString(), out logins_num);
                        }
                        storedMac = dr0["MACAddress"].ToString();                        
                    }
                    dr0.Close();
                }
                if (PasswordText.Text != password)
                {
                    MessageBox.Show("用户名或密码错误，请重新输入，如忘记密码，请联系管理员", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                    // ====================== ✅ 正确的MAC校验 ======================
                    bool allowLogin = false;

                // 情况1：云端没有MAC → 允许登录
                if (string.IsNullOrWhiteSpace(storedMac))
                {
                    allowLogin = true;
                }
                // 情况2：MAC一致 → 允许登录
                else if (storedMac == currentMac)
                {
                    allowLogin = true;
                }
                // 情况3：MAC不一致 → 拒绝登录
                else
                {
                    MessageBox.Show("该用户名只能在一台电脑上使用！", "安全限制");
                    conn.Close();
                    return;
                }

                // ================ 允许登录后，执行后续逻辑 ================
                if (allowLogin)
                {
                    
                    // 首次登录 → 自动绑定MAC
                    if (string.IsNullOrWhiteSpace(storedMac))
                    {
                        string macSql = "UPDATE userinform SET MACAddress = @mac WHERE UserRTX = @RTX";
                        MySqlCommand cmdMac = new MySqlCommand(macSql, conn);
                        cmdMac.Parameters.AddWithValue("@mac", currentMac);
                        cmdMac.Parameters.AddWithValue("@RTX", UserRtxComb.Text);
                        cmdMac.ExecuteNonQuery();
                    }

                    // ========== 下面是你原来的密码判断逻辑，完全不变 ==========
                    if (password == "123456")
                    {
                        ChangePW changqq = new ChangePW();
                        changqq.Show();
                        this.Hide();
                    }
                    else
                    {
                        if (PasswordText.Text == password)//1.2 如果密码已经修改过，不再是初始密码，且输入的密码又与云端的密码一致，则需要保存这次登录的密码。
                        {
                            string query = @"UPDATE userinform 
                                                 SET UserRTX = @UserRTX, 
                                                     Password_1 = @Password, 
                                                     LastLoginTime = @LastLoginTime, 
                                                     NumberOfLogins = @NumberOfLogins 
                                                 WHERE ID = 1";

                            //往本地数据库中填入用户名、密码、登录次数
                            using (OleDbConnection conn01 = new OleDbConnection(Global.LocalConnectionString))
                            {
                                using (OleDbCommand cmd = new OleDbCommand(query, conn01))
                                {
                                    // 添加参数（ACCESS 不关心 @名字，只关心顺序）
                                    cmd.Parameters.AddWithValue("@UserRTX", this.UserRtxComb.Text);
                                    if (rememberPW.Checked)//如果选中了“记住密码”，则需要往本地数据库中填入用户名、密码、登录次数
                                    {
                                        cmd.Parameters.AddWithValue("@Password", password);
                                    }
                                    else//否则，则需要往本地数据库中填入用户名、登录次数，但要删除密码
                                    { cmd.Parameters.AddWithValue("@Password", ""); }

                                    cmd.Parameters.AddWithValue("@LastLoginTime", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                                    cmd.Parameters.AddWithValue("@NumberOfLogins", logins_num + 1); // 修复笔误

                                    conn01.Open();
                                    cmd.ExecuteNonQuery();
                                }
                            }

                            using (MySqlConnection conn01 = new MySqlConnection(Global.SQLConnectionString))
                            {
                                query = "UPDATE userinform SET LastLoginTime = @timer,NumberOfLogins = @logins_number WHERE UserRTX = @RTX";//往云端数据库中填入最近登录时间、累计登录次数
                                MySqlCommand cmd = new MySqlCommand(query, conn01);
                                cmd.Parameters.AddWithValue("@timer", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
                                cmd.Parameters.AddWithValue("@logins_number", logins_num + 1);
                                cmd.Parameters.AddWithValue("@RTX", this.UserRtxComb.Text);

                                conn01.Open(); // 打开Mysql数据库
                                int result = cmd.ExecuteNonQuery();
                            }
                            string query01 = $"SELECT AdministratorOrNot FROM userinform WHERE UserRTX = '{this.UserRtxComb.Text}'";
                            UserInformMySql userInformMySql = Global.dbSystem.GetDataTable(query01, null).ToSingleModel<UserInformMySql>();

                            Global.AdministratorOrNot = userInformMySql.AdministratorOrNot;
                            Global.LoginOK = true;//运行主程序;
                            this.Close();

                        }
                        else//1.3 如果输入的密码与云端的密码不一致，则提示密码错误
                        {
                            MessageBox.Show("用户名或密码错误，请重新输入，如忘记密码，请联系管理员");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("登录异常：" + ex.Message);
            }
            finally
            {
                if (conn.State == System.Data.ConnectionState.Open)
                    conn.Close();
            }
        }
        /// <summary>
        /// 点击“修改密码”按钮后需要发生的动作
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void BtnRemb_Click(object sender, EventArgs e)//2点击“修改密码”按钮后需要发生的动作
        {
            MySqlConnection conn = new MySqlConnection();
            string password = "";
            conn.ConnectionString = Global.SQLConnectionString;
            conn.Open();

            string strSql = "SELECT Password, UserName, AdministratorOrNot FROM userinform WHERE UserRTX = @RTX"; // 使用参数化查询
            MySqlCommand comm = new MySqlCommand(strSql, conn);
            comm.Parameters.AddWithValue("@RTX", UserRtxComb.Text); // 使用参数化查询以防止SQL注入

            using (MySqlDataReader dr0 = comm.ExecuteReader())
            {
                if (dr0.Read())
                {
                    password = dr0["Password"].ToString();
                    Global.PWD = password;
                    Global.Username = dr0["UserName"].ToString();
                    Global.UserRtx = UserRtxComb.Text;//显示在更改密码界面
                }
                if (PasswordText.Text == password)//1.2 如果不是初始密码，且输入的密码又与云端的密码一致，则需要保存这次登录的密码。
                {                    
                    ChangePW changePW = new ChangePW();
                    changePW.Show();//显示changePW窗口
                    this.Hide();//隐藏本窗口
                }
                else
                {
                    MessageBox.Show("用户名或密码错误，请重新输入后再点击修改密码，如忘记密码，请联系管理员");
                }
            }
        }
        private void Btncancel_Click(object sender, EventArgs e)//3点击“取消”按钮后需要发生的动作
        {
            this.Close();
        }
        // 获取本机第一个有效物理MAC地址
        private string GetMacAddress()
        {
            try
            {
                var macAddr = NetworkInterface
                    .GetAllNetworkInterfaces()
                    .Where(nic => nic.OperationalStatus == OperationalStatus.Up && nic.NetworkInterfaceType != NetworkInterfaceType.Loopback)
                    .Select(nic => nic.GetPhysicalAddress().ToString())
                    .FirstOrDefault();
                return macAddr ?? "";
            }
            catch
            {
                return "";
            }
        }
    }
}

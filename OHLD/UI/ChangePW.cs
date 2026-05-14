using System;
using System.Windows.Forms;
using MySql.Data.MySqlClient;//连接MySql数据库需要使用这个命名空间
using System.Data.OleDb;//连接本地access数据库需要使用这个命名空间

namespace OHLD.UI
{
    public partial class ChangePW : DevExpress.XtraEditors.XtraForm

    {
        public ChangePW()
        {
            InitializeComponent();
        }

        private void ChangePW_Load(object sender, EventArgs e)
        {
            // 显示当前用户账号
            textBox1.Text = Global.UserRtx;
        }

        private void Button1_Click(object sender, EventArgs e)
        {
            // 1. 校验旧密码非空
            if (string.IsNullOrWhiteSpace(oldpw.Text))
            {
                MessageBox.Show("请输入旧密码");
                return; // 提前退出，避免嵌套if
            }

            // 2. 校验旧密码正确性
            if (oldpw.Text != Global.PWD)
            {
                MessageBox.Show("旧密码输入不正确，如忘记旧密码，请联系管理员");
                return;
            }

            // 3. 校验新密码非空
            if (string.IsNullOrWhiteSpace(newpw1.Text) || string.IsNullOrWhiteSpace(newpw2.Text))
            {
                MessageBox.Show("请输入新密码");
                return;
            }

            // 4. 校验两次新密码一致
            if (newpw1.Text != newpw2.Text)
            {
                MessageBox.Show("两次新密码不一致，请重新输入!");
                return;
            }

            // 5. 校验新密码与旧密码不同
            if (oldpw.Text == newpw1.Text)
            {
                MessageBox.Show("新密码和旧密码不能相同，请再次输入新密码！");
                return;
            }

            // 6. 校验新密码复杂度
            if (IsSimplePassword(newpw1.Text))
            {
                MessageBox.Show("新密码过于简单，请再次输入新密码！");
                return;
            }

            try
            {
                // ========== 修复核心：MySQL全参数化更新（无任何拼接，彻底防注入） ==========
                string mySqlUpdateSql = "UPDATE userinform SET Password = @NewPwd WHERE UserRTX = @UserRtx";
                using (MySqlConnection mySqlConn = new MySqlConnection(Global.SQLConnectionString))
                {
                    MySqlCommand mySqlCmd = new MySqlCommand(mySqlUpdateSql, mySqlConn);
                    // 绑定参数（自定义名称，提升可读性，顺序无关）
                    mySqlCmd.Parameters.AddWithValue("@NewPwd", newpw1.Text);
                    mySqlCmd.Parameters.AddWithValue("@UserRtx", textBox1.Text);

                    mySqlConn.Open();
                    mySqlCmd.ExecuteNonQuery();
                    // using自动释放连接，无需手动Close()
                }

                // ========== Access数据库参数化更新（原有逻辑，仅优化参数名） ==========
                string accessUpdateSql = "UPDATE userinform SET UserRTX = @UserRtx, Password_1 = @NewPwd WHERE ID = 1";
                using (OleDbConnection accessConn = new OleDbConnection(Global.LocalConnectionString))
                {
                    OleDbCommand accessCmd = new OleDbCommand(accessUpdateSql, accessConn);
                    // Access支持命名参数，按顺序绑定即可（比?更易读）
                    accessCmd.Parameters.AddWithValue("@UserRtx", textBox1.Text);
                    accessCmd.Parameters.AddWithValue("@NewPwd", newpw1.Text);

                    accessConn.Open();
                    accessCmd.ExecuteNonQuery();
                    // using自动释放连接，无需手动Close()
                }

                // 改密成功，关闭窗口并提示                
                MessageBox.Show("密码和RTX信息已修改成功，请重新登陆！");
                this.Close();
                Application.Exit();
            }
            catch (Exception ex)
            {
                // 新增全局异常捕获，处理数据库操作失败的情况
                MessageBox.Show($"密码修改失败：{ex.Message}，请联系管理员", "操作失败", MessageBoxButtons.OK, MessageBoxIcon.Error);

            }
        }

        // 提取密码复杂度校验为独立方法，让主逻辑更清晰
        private bool IsSimplePassword(string pwd)
        {
            return pwd == "123456" || pwd == "12345678" || pwd == "111111" || pwd == "666666" || pwd == "888888";
        }
        private void Button2_Click(object sender, EventArgs e)
        {
            // 取消改密，关闭窗口
            this.Close();
        }
    }
}

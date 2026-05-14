
namespace OHLD.UI
{
    partial class ChangePW
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.label01 = new System.Windows.Forms.Label();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.textBox1 = new System.Windows.Forms.TextBox();
            this.oldpw = new System.Windows.Forms.TextBox();
            this.newpw1 = new System.Windows.Forms.TextBox();
            this.newpw2 = new System.Windows.Forms.TextBox();
            this.Button1 = new System.Windows.Forms.Button();
            this.Button2 = new System.Windows.Forms.Button();
            this.SuspendLayout();
            // 
            // label01
            // 
            this.label01.AutoSize = true;
            this.label01.ForeColor = System.Drawing.Color.Black;
            this.label01.Location = new System.Drawing.Point(47, 32);
            this.label01.Name = "label01";
            this.label01.Size = new System.Drawing.Size(55, 14);
            this.label01.TabIndex = 0;
            this.label01.Text = "用户账号";
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.ForeColor = System.Drawing.Color.Blue;
            this.label1.Location = new System.Drawing.Point(47, 69);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(79, 14);
            this.label1.TabIndex = 1;
            this.label1.Text = "请输入旧密码";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.ForeColor = System.Drawing.Color.Green;
            this.label2.Location = new System.Drawing.Point(47, 109);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(79, 14);
            this.label2.TabIndex = 2;
            this.label2.Text = "请输入新密码";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.ForeColor = System.Drawing.Color.Green;
            this.label3.Location = new System.Drawing.Point(47, 148);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(67, 14);
            this.label3.TabIndex = 3;
            this.label3.Text = "请再次输入";
            // 
            // textBox1
            // 
            this.textBox1.Location = new System.Drawing.Point(152, 29);
            this.textBox1.Name = "textBox1";
            this.textBox1.Size = new System.Drawing.Size(128, 22);
            this.textBox1.TabIndex = 4;
            // 
            // oldpw
            // 
            this.oldpw.Location = new System.Drawing.Point(152, 66);
            this.oldpw.Name = "oldpw";
            this.oldpw.PasswordChar = '*';
            this.oldpw.Size = new System.Drawing.Size(128, 22);
            this.oldpw.TabIndex = 5;
            // 
            // newpw1
            // 
            this.newpw1.Location = new System.Drawing.Point(152, 106);
            this.newpw1.Name = "newpw1";
            this.newpw1.PasswordChar = '*';
            this.newpw1.Size = new System.Drawing.Size(128, 22);
            this.newpw1.TabIndex = 6;
            // 
            // newpw2
            // 
            this.newpw2.Location = new System.Drawing.Point(152, 145);
            this.newpw2.Name = "newpw2";
            this.newpw2.PasswordChar = '*';
            this.newpw2.Size = new System.Drawing.Size(128, 22);
            this.newpw2.TabIndex = 7;
            // 
            // Button1
            // 
            this.Button1.Location = new System.Drawing.Point(56, 187);
            this.Button1.Name = "Button1";
            this.Button1.Size = new System.Drawing.Size(85, 30);
            this.Button1.TabIndex = 8;
            this.Button1.Text = "确定";
            this.Button1.UseVisualStyleBackColor = true;
            this.Button1.Click += new System.EventHandler(this.Button1_Click);
            // 
            // Button2
            // 
            this.Button2.Location = new System.Drawing.Point(223, 187);
            this.Button2.Name = "Button2";
            this.Button2.Size = new System.Drawing.Size(85, 30);
            this.Button2.TabIndex = 9;
            this.Button2.Text = "取消";
            this.Button2.UseVisualStyleBackColor = true;
            this.Button2.Click += new System.EventHandler(this.Button2_Click);
            // 
            // ChangePW
            // 
            this.ClientSize = new System.Drawing.Size(353, 240);
            this.Controls.Add(this.Button2);
            this.Controls.Add(this.Button1);
            this.Controls.Add(this.newpw2);
            this.Controls.Add(this.newpw1);
            this.Controls.Add(this.oldpw);
            this.Controls.Add(this.textBox1);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.label01);
            this.Name = "ChangePW";
            this.Text = "请修改密码";
            this.Load += new System.EventHandler(this.ChangePW_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.Windows.Forms.Label label01;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox textBox1;
        private System.Windows.Forms.TextBox oldpw;
        private System.Windows.Forms.TextBox newpw1;
        private System.Windows.Forms.TextBox newpw2;
        private System.Windows.Forms.Button Button1;
        private System.Windows.Forms.Button Button2;
    }
}
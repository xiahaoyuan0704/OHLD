
namespace OHLD.UI
{
    partial class FrmLogin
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
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.Btnok = new System.Windows.Forms.Button();
            this.Btncancel = new System.Windows.Forms.Button();
            this.UserRtxComb = new System.Windows.Forms.ComboBox();
            this.PasswordText = new System.Windows.Forms.TextBox();
            this.BtnRemb = new System.Windows.Forms.Button();
            this.rememberPW = new System.Windows.Forms.CheckBox();
            this.SuspendLayout();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Font = new System.Drawing.Font("微软雅黑", 15.75F, System.Drawing.FontStyle.Underline, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.label1.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label1.Location = new System.Drawing.Point(12, 9);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(334, 28);
            this.label1.TabIndex = 0;
            this.label1.Text = "架空线路数字化计算出图软件 V3.0";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Font = new System.Drawing.Font("Tahoma", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label2.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label2.Location = new System.Drawing.Point(50, 53);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(72, 18);
            this.label2.TabIndex = 1;
            this.label2.Text = "用户账号";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Font = new System.Drawing.Font("Tahoma", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label3.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.label3.Location = new System.Drawing.Point(50, 90);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(72, 18);
            this.label3.TabIndex = 1;
            this.label3.Text = "登录密码";
            // 
            // Btnok
            // 
            this.Btnok.Font = new System.Drawing.Font("Tahoma", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btnok.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.Btnok.Location = new System.Drawing.Point(30, 150);
            this.Btnok.Name = "Btnok";
            this.Btnok.Size = new System.Drawing.Size(85, 36);
            this.Btnok.TabIndex = 2;
            this.Btnok.Text = "确定";
            this.Btnok.UseVisualStyleBackColor = true;
            this.Btnok.Click += new System.EventHandler(this.Btnok_Click);
            // 
            // Btncancel
            // 
            this.Btncancel.Font = new System.Drawing.Font("Tahoma", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.Btncancel.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.Btncancel.Location = new System.Drawing.Point(260, 150);
            this.Btncancel.Name = "Btncancel";
            this.Btncancel.Size = new System.Drawing.Size(85, 36);
            this.Btncancel.TabIndex = 2;
            this.Btncancel.Text = "取消";
            this.Btncancel.UseVisualStyleBackColor = true;
            this.Btncancel.Click += new System.EventHandler(this.Btncancel_Click);
            // 
            // UserRtxComb
            // 
            this.UserRtxComb.FormattingEnabled = true;
            this.UserRtxComb.Location = new System.Drawing.Point(134, 50);
            this.UserRtxComb.Name = "UserRtxComb";
            this.UserRtxComb.Size = new System.Drawing.Size(121, 22);
            this.UserRtxComb.TabIndex = 3;
            // 
            // PasswordText
            // 
            this.PasswordText.Location = new System.Drawing.Point(134, 86);
            this.PasswordText.Name = "PasswordText";
            this.PasswordText.PasswordChar = '*';
            this.PasswordText.Size = new System.Drawing.Size(121, 22);
            this.PasswordText.TabIndex = 4;
            // 
            // BtnRemb
            // 
            this.BtnRemb.Font = new System.Drawing.Font("Tahoma", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.BtnRemb.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(0)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.BtnRemb.Location = new System.Drawing.Point(145, 150);
            this.BtnRemb.Name = "BtnRemb";
            this.BtnRemb.Size = new System.Drawing.Size(85, 36);
            this.BtnRemb.TabIndex = 5;
            this.BtnRemb.Text = "修改密码";
            this.BtnRemb.UseVisualStyleBackColor = true;
            this.BtnRemb.Click += new System.EventHandler(this.BtnRemb_Click);
            // 
            // rememberPW
            // 
            this.rememberPW.AutoSize = true;
            this.rememberPW.Location = new System.Drawing.Point(152, 120);
            this.rememberPW.Name = "rememberPW";
            this.rememberPW.Size = new System.Drawing.Size(74, 18);
            this.rememberPW.TabIndex = 43;
            this.rememberPW.Text = "记住密码";
            this.rememberPW.UseVisualStyleBackColor = true;
            // 
            // FrmLogin
            // 
            this.Appearance.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(192)))), ((int)(((byte)(255)))));
            this.Appearance.ForeColor = System.Drawing.Color.Black;
            this.Appearance.Options.UseBackColor = true;
            this.Appearance.Options.UseForeColor = true;
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 14F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(364, 196);
            this.Controls.Add(this.rememberPW);
            this.Controls.Add(this.BtnRemb);
            this.Controls.Add(this.PasswordText);
            this.Controls.Add(this.UserRtxComb);
            this.Controls.Add(this.Btncancel);
            this.Controls.Add(this.Btnok);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.label1);
            this.Name = "FrmLogin";
            this.Text = "登录窗口";
            this.Load += new System.EventHandler(this.FrmLogin_Load);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.Button Btnok;
        private System.Windows.Forms.Button Btncancel;
        private System.Windows.Forms.ComboBox UserRtxComb;
        private System.Windows.Forms.TextBox PasswordText;
        private System.Windows.Forms.Button BtnRemb;
        private System.Windows.Forms.CheckBox rememberPW;
    }
}


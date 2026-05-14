
namespace OHLD.UI
{
    partial class DBscan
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
            this.splitContainer1 = new System.Windows.Forms.SplitContainer();
            this.treeView1 = new System.Windows.Forms.TreeView();
            this.Grh = new System.Windows.Forms.ComboBox();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.Hjz = new System.Windows.Forms.NumericUpDown();
            this.label3 = new System.Windows.Forms.Label();
            this.Wire = new System.Windows.Forms.ComboBox();
            this.label4 = new System.Windows.Forms.Label();
            this.WeatherName = new System.Windows.Forms.ComboBox();
            this.Button_weather = new System.Windows.Forms.Button();
            this.reduction = new System.Windows.Forms.Button();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).BeginInit();
            this.splitContainer1.Panel1.SuspendLayout();
            this.splitContainer1.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.Hjz)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // splitContainer1
            // 
            this.splitContainer1.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            this.splitContainer1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.splitContainer1.Location = new System.Drawing.Point(0, 70);
            this.splitContainer1.Name = "splitContainer1";
            // 
            // splitContainer1.Panel1
            // 
            this.splitContainer1.Panel1.Controls.Add(this.treeView1);
            // 
            // splitContainer1.Panel2
            // 
            //this.splitContainer1.Panel2.Paint += new System.Windows.Forms.PaintEventHandler(this.splitContainer1_Panel2_Paint);
            this.splitContainer1.Size = new System.Drawing.Size(1234, 491);
            this.splitContainer1.SplitterDistance = 205;
            this.splitContainer1.TabIndex = 1;
            // 
            // treeView1
            // 
            this.treeView1.Dock = System.Windows.Forms.DockStyle.Fill;
            this.treeView1.Location = new System.Drawing.Point(0, 0);
            this.treeView1.Name = "treeView1";
            this.treeView1.Size = new System.Drawing.Size(201, 487);
            this.treeView1.TabIndex = 0;
            this.treeView1.AfterSelect += new System.Windows.Forms.TreeViewEventHandler(this.treeView1_AfterSelect);
            // 
            // Grh
            // 
            this.Grh.FormattingEnabled = true;
            this.Grh.Location = new System.Drawing.Point(358, 24);
            this.Grh.Name = "Grh";
            this.Grh.Size = new System.Drawing.Size(55, 20);
            this.Grh.TabIndex = 0;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(290, 28);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(65, 12);
            this.label1.TabIndex = 1;
            this.label1.Text = "地面粗糙度";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(440, 28);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(119, 12);
            this.label2.TabIndex = 2;
            this.label2.Text = "导线平均对地高度(m)";
            // 
            // Hjz
            // 
            this.Hjz.Location = new System.Drawing.Point(562, 24);
            this.Hjz.Name = "Hjz";
            this.Hjz.Size = new System.Drawing.Size(48, 21);
            this.Hjz.TabIndex = 3;
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(637, 28);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(53, 12);
            this.label3.TabIndex = 4;
            this.label3.Text = "导线型号";
            // 
            // Wire
            // 
            this.Wire.FormattingEnabled = true;
            this.Wire.Location = new System.Drawing.Point(693, 24);
            this.Wire.Name = "Wire";
            this.Wire.Size = new System.Drawing.Size(165, 20);
            this.Wire.TabIndex = 5;
            // 
            // label4
            // 
            this.label4.AutoSize = true;
            this.label4.Location = new System.Drawing.Point(28, 28);
            this.label4.Name = "label4";
            this.label4.Size = new System.Drawing.Size(65, 12);
            this.label4.TabIndex = 6;
            this.label4.Text = "气象区名称";
            // 
            // WeatherName
            // 
            this.WeatherName.FormattingEnabled = true;
            this.WeatherName.Location = new System.Drawing.Point(96, 24);
            this.WeatherName.Name = "WeatherName";
            this.WeatherName.Size = new System.Drawing.Size(172, 20);
            this.WeatherName.TabIndex = 7;
            this.WeatherName.SelectedIndexChanged += new System.EventHandler(this.WeatherName_SelectedIndexChanged);
            // 
            // Button_weather
            // 
            this.Button_weather.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(224)))), ((int)(((byte)(192)))));
            this.Button_weather.Font = new System.Drawing.Font("宋体", 9.75F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.Button_weather.ForeColor = System.Drawing.Color.Red;
            this.Button_weather.Location = new System.Drawing.Point(892, 17);
            this.Button_weather.Name = "Button_weather";
            this.Button_weather.Size = new System.Drawing.Size(100, 35);
            this.Button_weather.TabIndex = 8;
            this.Button_weather.Text = "生成气象区表";
            this.Button_weather.UseVisualStyleBackColor = false;
            this.Button_weather.Click += new System.EventHandler(this.Button_weather_Click);
            // 
            // reduction
            // 
            this.reduction.Anchor = System.Windows.Forms.AnchorStyles.Right;
            this.reduction.ImageAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.reduction.Location = new System.Drawing.Point(1140, 17);
            this.reduction.Name = "reduction";
            this.reduction.Size = new System.Drawing.Size(79, 33);
            this.reduction.TabIndex = 9;
            this.reduction.Text = "还原";
            this.reduction.UseVisualStyleBackColor = true;
            this.reduction.Click += new System.EventHandler(this.button2_Click);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.reduction);
            this.groupBox1.Controls.Add(this.Button_weather);
            this.groupBox1.Controls.Add(this.WeatherName);
            this.groupBox1.Controls.Add(this.label4);
            this.groupBox1.Controls.Add(this.Wire);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.Hjz);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.Grh);
            this.groupBox1.Dock = System.Windows.Forms.DockStyle.Top;
            this.groupBox1.Location = new System.Drawing.Point(0, 0);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1234, 70);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            //this.groupBox1.Enter += new System.EventHandler(this.groupBox1_Enter);
            // 
            // DBscan
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 12F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1234, 561);
            this.Controls.Add(this.splitContainer1);
            this.Controls.Add(this.groupBox1);
            this.Name = "DBscan";
            this.Text = "气象条件";
            this.Load += new System.EventHandler(this.DBscan_Load);
            this.splitContainer1.Panel1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.splitContainer1)).EndInit();
            this.splitContainer1.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.Hjz)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion
        private System.Windows.Forms.SplitContainer splitContainer1;
        private System.Windows.Forms.TreeView treeView1;
        private System.Windows.Forms.ComboBox Grh;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.NumericUpDown Hjz;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.ComboBox Wire;
        private System.Windows.Forms.Label label4;
        private System.Windows.Forms.ComboBox WeatherName;
        private System.Windows.Forms.Button Button_weather;
        private System.Windows.Forms.Button reduction;
        private System.Windows.Forms.GroupBox groupBox1;
    }
}

namespace OHLD.UI
{
    partial class TowerLegsCoordinates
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
            this.menuStrip1 = new System.Windows.Forms.MenuStrip();
            this.塔基数据ToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.ImportTool = new System.Windows.Forms.ToolStripMenuItem();
            this.CheckTool = new System.Windows.Forms.ToolStripMenuItem();
            this.ExportTool = new System.Windows.Forms.ToolStripMenuItem();
            this.帮助ToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.注意事项ToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.塔基坐标示意图ToolStripMenuItem = new System.Windows.Forms.ToolStripMenuItem();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.DG_TowerBase = new System.Windows.Forms.DataGridView();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.reduction = new System.Windows.Forms.Button();
            this.label34 = new System.Windows.Forms.Label();
            this.menuStrip1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.DG_TowerBase)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // menuStrip1
            // 
            this.menuStrip1.Items.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.塔基数据ToolStripMenuItem,
            this.帮助ToolStripMenuItem});
            this.menuStrip1.Location = new System.Drawing.Point(0, 0);
            this.menuStrip1.Name = "menuStrip1";
            this.menuStrip1.Padding = new System.Windows.Forms.Padding(7, 2, 0, 2);
            this.menuStrip1.Size = new System.Drawing.Size(1498, 28);
            this.menuStrip1.TabIndex = 0;
            this.menuStrip1.Text = "menuStrip1";
            // 
            // 塔基数据ToolStripMenuItem
            // 
            this.塔基数据ToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.ImportTool,
            this.CheckTool,
            this.ExportTool});
            this.塔基数据ToolStripMenuItem.Font = new System.Drawing.Font("Microsoft YaHei UI", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.塔基数据ToolStripMenuItem.Name = "塔基数据ToolStripMenuItem";
            this.塔基数据ToolStripMenuItem.Size = new System.Drawing.Size(111, 24);
            this.塔基数据ToolStripMenuItem.Text = "导入塔基数据";
            // 
            // ImportTool
            // 
            this.ImportTool.Name = "ImportTool";
            this.ImportTool.Size = new System.Drawing.Size(168, 24);
            this.ImportTool.Text = "导入塔基数据";
            this.ImportTool.Click += new System.EventHandler(this.ImportTool_Click);
            // 
            // CheckTool
            // 
            this.CheckTool.Name = "CheckTool";
            this.CheckTool.Size = new System.Drawing.Size(168, 24);
            this.CheckTool.Text = "检查塔基数据";
            this.CheckTool.Click += new System.EventHandler(this.CheckTool_Click);
            // 
            // ExportTool
            // 
            this.ExportTool.Name = "ExportTool";
            this.ExportTool.Size = new System.Drawing.Size(168, 24);
            this.ExportTool.Text = "导出塔基数据";
            this.ExportTool.Click += new System.EventHandler(this.ExportTool_Click);
            // 
            // 帮助ToolStripMenuItem
            // 
            this.帮助ToolStripMenuItem.DropDownItems.AddRange(new System.Windows.Forms.ToolStripItem[] {
            this.注意事项ToolStripMenuItem,
            this.塔基坐标示意图ToolStripMenuItem});
            this.帮助ToolStripMenuItem.Font = new System.Drawing.Font("Microsoft YaHei UI", 11.25F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.帮助ToolStripMenuItem.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(192)))), ((int)(((byte)(0)))), ((int)(((byte)(192)))));
            this.帮助ToolStripMenuItem.Name = "帮助ToolStripMenuItem";
            this.帮助ToolStripMenuItem.Size = new System.Drawing.Size(51, 24);
            this.帮助ToolStripMenuItem.Text = "帮助";
            // 
            // 注意事项ToolStripMenuItem
            // 
            this.注意事项ToolStripMenuItem.Name = "注意事项ToolStripMenuItem";
            this.注意事项ToolStripMenuItem.Size = new System.Drawing.Size(183, 24);
            this.注意事项ToolStripMenuItem.Text = "注意事项";
            this.注意事项ToolStripMenuItem.Click += new System.EventHandler(this.注意事项ToolStripMenuItem_Click);
            // 
            // 塔基坐标示意图ToolStripMenuItem
            // 
            this.塔基坐标示意图ToolStripMenuItem.Name = "塔基坐标示意图ToolStripMenuItem";
            this.塔基坐标示意图ToolStripMenuItem.Size = new System.Drawing.Size(183, 24);
            this.塔基坐标示意图ToolStripMenuItem.Text = "塔基坐标示意图";
            this.塔基坐标示意图ToolStripMenuItem.Click += new System.EventHandler(this.塔基坐标示意图ToolStripMenuItem_Click);
            // 
            // groupBox2
            // 
            this.groupBox2.Anchor = ((System.Windows.Forms.AnchorStyles)((((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Bottom) 
            | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.groupBox2.Controls.Add(this.DG_TowerBase);
            this.groupBox2.Location = new System.Drawing.Point(14, 98);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(1470, 459);
            this.groupBox2.TabIndex = 8;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "塔基数据";
            // 
            // DG_TowerBase
            // 
            this.DG_TowerBase.AllowDrop = true;
            this.DG_TowerBase.AllowUserToAddRows = false;
            this.DG_TowerBase.BorderStyle = System.Windows.Forms.BorderStyle.Fixed3D;
            this.DG_TowerBase.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.DG_TowerBase.Dock = System.Windows.Forms.DockStyle.Fill;
            this.DG_TowerBase.Location = new System.Drawing.Point(3, 18);
            this.DG_TowerBase.Name = "DG_TowerBase";
            this.DG_TowerBase.RightToLeft = System.Windows.Forms.RightToLeft.No;
            this.DG_TowerBase.RowHeadersWidthSizeMode = System.Windows.Forms.DataGridViewRowHeadersWidthSizeMode.DisableResizing;
            this.DG_TowerBase.RowTemplate.Height = 23;
            this.DG_TowerBase.Size = new System.Drawing.Size(1464, 438);
            this.DG_TowerBase.TabIndex = 0;
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.reduction);
            this.groupBox1.Location = new System.Drawing.Point(14, 30);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(1470, 62);
            this.groupBox1.TabIndex = 9;
            this.groupBox1.TabStop = false;
            // 
            // reduction
            // 
            this.reduction.Anchor = System.Windows.Forms.AnchorStyles.Right;
            this.reduction.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(255)))), ((int)(((byte)(224)))), ((int)(((byte)(192)))));
            this.reduction.Font = new System.Drawing.Font("宋体", 10.5F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.reduction.ForeColor = System.Drawing.Color.Red;
            this.reduction.ImageAlign = System.Drawing.ContentAlignment.MiddleRight;
            this.reduction.Location = new System.Drawing.Point(1343, 16);
            this.reduction.Name = "reduction";
            this.reduction.Size = new System.Drawing.Size(100, 35);
            this.reduction.TabIndex = 9;
            this.reduction.Text = "开始计算";
            this.reduction.UseVisualStyleBackColor = false;
            this.reduction.Click += new System.EventHandler(this.reduction_Click);
            // 
            // label34
            // 
            this.label34.Anchor = ((System.Windows.Forms.AnchorStyles)((System.Windows.Forms.AnchorStyles.Bottom | System.Windows.Forms.AnchorStyles.Left)));
            this.label34.AutoSize = true;
            this.label34.Font = new System.Drawing.Font("宋体", 11.25F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.label34.ForeColor = System.Drawing.Color.FromArgb(((int)(((byte)(128)))), ((int)(((byte)(128)))), ((int)(((byte)(255)))));
            this.label34.Location = new System.Drawing.Point(15, 570);
            this.label34.Name = "label34";
            this.label34.Size = new System.Drawing.Size(819, 15);
            this.label34.TabIndex = 10;
            this.label34.Text = "注：1.如塔基立柱为圆形，则“ABCD腿立柱边长\"需填立柱直径。2、如为F直线塔则\"是否F直线塔\"列需填“是”。";
            // 
            // TowerLegsCoordinates
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(7F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1498, 608);
            this.Controls.Add(this.label34);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.menuStrip1);
            this.Font = new System.Drawing.Font("宋体", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(134)));
            this.MainMenuStrip = this.menuStrip1;
            this.Name = "TowerLegsCoordinates";
            this.Text = "塔基坐标计算";
            this.Load += new System.EventHandler(this.TowerLegsCoordinates_Load);
            this.menuStrip1.ResumeLayout(false);
            this.menuStrip1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            ((System.ComponentModel.ISupportInitialize)(this.DG_TowerBase)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.MenuStrip menuStrip1;
        private System.Windows.Forms.ToolStripMenuItem 塔基数据ToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem ImportTool;
        private System.Windows.Forms.ToolStripMenuItem ExportTool;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.DataGridView DG_TowerBase;
        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.Button reduction;
        private System.Windows.Forms.ToolStripMenuItem CheckTool;
        private System.Windows.Forms.Label label34;
        private System.Windows.Forms.ToolStripMenuItem 帮助ToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem 注意事项ToolStripMenuItem;
        private System.Windows.Forms.ToolStripMenuItem 塔基坐标示意图ToolStripMenuItem;
    }
}
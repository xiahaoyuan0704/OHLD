using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace OHLD.UI
{
    public partial class frmSetCalParameter : DevExpress.XtraEditors.XtraForm
    {
        private bool isLoading = false;//用于界面初始化阶段避免触发其他combobox的值改变事件
        public frmSetCalParameter()
        {
            InitializeComponent();
            //SetStyle
            //(ControlStyles.AllPaintingInWmPaint  //全部在窗口绘制消息中绘图
            // | ControlStyles.OptimizedDoubleBuffer //使用双缓冲
            //, true);
        }

        #region 开启界面双缓冲  解决窗体切换闪屏问题 
        //下面的代码许加在MDI窗体中
        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x02000000;
                return cp;
            }
        }
        #endregion

        private void frmSetCalParameter_Load(object sender, EventArgs e)
        {
            isLoading = true;
            #region 基本参数
            TxG.Text = Global.CalPara.TxG.ToString(); //常用参数,重力加速度
            TxIcedensity.Text = Global.CalPara.TxIcedensity.ToString();//覆冰厚度
            Grh.Items.Add("A");
            Grh.Items.Add("B");
            Grh.Items.Add("C");
            Grh.Items.Add("D");
            Grh.Text = Global.CalPara.Grh;//地面粗糙度

            //规程选择
            if ("GB50545-2010".Equals(Global.CalPara.CodeVersion))
                OldVersion.Checked = true;
            else
                NewVersion.Checked = true;

            //孤立档过牵引计算设置
            DRlen.Text = Global.CalPara.DRlen.ToString();
            BRlen.Text = Global.CalPara.BRlen.ToString();
            Rtemp.Text = Global.CalPara.Rtemp.ToString();

            //架线起始温度参数
            TxJxt01.Text = Global.CalPara.Jxt01.ToString();
            TxJxt02.Text = Global.CalPara.Jxt02.ToString();
            TxJxdt0.Text = Global.CalPara.Jxdt0.ToString();

            TxJxt01.Minimum = -50;//最小值
            TxJxt01.Maximum = 50;
            TxJxt02.Minimum = TxJxt01.Value;//最小值
            TxJxt02.Maximum = 50;
            TxJxdt0.Minimum = 1;//最小值
            TxJxdt0.Maximum = 10;

            //覆冰增大系数参数
            TxB1.Text = Global.CalPara.Bf1.ToString();
            TxB2.Text = Global.CalPara.Bf2.ToString();
            TxB3.Text = Global.CalPara.Bf3.ToString();
            TxB4.Text = Global.CalPara.Bf4.ToString();
            TxB5.Text = Global.CalPara.Bf5.ToString();
            TxB6.Text = Global.CalPara.Bf6.ToString();
            TxB7.Text = Global.CalPara.Bf7.ToString();
            TxB8.Text = Global.CalPara.Bf8.ToString();
            TxB9.Text = Global.CalPara.Bf9.ToString();

            //单片绝缘子覆冰重量kg
            TxWg1.Text = Global.CalPara.Wg1.ToString();
            TxWg2.Text = Global.CalPara.Wg2.ToString();
            TxWg3.Text = Global.CalPara.Wg3.ToString();
            TxWg4.Text = Global.CalPara.Wg4.ToString();
            TxWg5.Text = Global.CalPara.Wg5.ToString();
            TxWg6.Text = Global.CalPara.Wg6.ToString();
            TxWg7.Text = Global.CalPara.Wg7.ToString();
            TxWg8.Text = Global.CalPara.Wg8.ToString();
            TxWg9.Text = Global.CalPara.Wg9.ToString();
            #endregion

            #region 定位检查计算
            //REM 定位检查计算工况设置************************************************
            combSuspensionStressCalcondition.Text = Global.CalPara.SuspensionStressCalcondition;//悬挂点应力校验
            combSuspensionStressCalcondition.Items.Add("最低气温");
            combSuspensionStressCalcondition.Items.Add("平均气温");
            combSuspensionStressCalcondition.Items.Add("最大风");
            combSuspensionStressCalcondition.Items.Add("覆冰");
            combSuspensionStressCalcondition.Items.Add("覆冰验算");

            combOverhangAngleCalcondition.Text = Global.CalPara.OverhangAngleCalcondition;//悬垂角校验
            combOverhangAngleCalcondition.Items.Add("最低气温");
            combOverhangAngleCalcondition.Items.Add("平均气温");
            combOverhangAngleCalcondition.Items.Add("最大风");
            combOverhangAngleCalcondition.Items.Add("覆冰");
            combOverhangAngleCalcondition.Items.Add("最高气温");
            combOverhangAngleCalcondition.Items.Add("覆冰验算");

            combTStringAngleCalcondition.Text = Global.CalPara.TStringAngleCalcondition;//耐张串倒挂校验
            combTStringAngleCalcondition.Items.Add("最低气温");
            combTStringAngleCalcondition.Items.Add("平均气温");
            combTStringAngleCalcondition.Items.Add("最大风");
            combTStringAngleCalcondition.Items.Add("覆冰");

            combStrengthofTStringCalcondition.Text = Global.CalPara.StrengthofTStringCalcondition;//耐张串强度校验
            combStrengthofTStringCalcondition.Items.Add("最低气温");
            combStrengthofTStringCalcondition.Items.Add("平均气温");
            combStrengthofTStringCalcondition.Items.Add("最大风");
            combStrengthofTStringCalcondition.Items.Add("覆冰");
            combStrengthofTStringCalcondition.Items.Add("覆冰验算");

            combStrengthofClampCalcondition.Text = Global.CalPara.StrengthofClampCalcondition;//套壳强度校验
            combStrengthofClampCalcondition.Items.Add("最低气温");
            combStrengthofClampCalcondition.Items.Add("平均气温");
            combStrengthofClampCalcondition.Items.Add("最大风");
            combStrengthofClampCalcondition.Items.Add("覆冰");
            combStrengthofClampCalcondition.Items.Add("覆冰验算");
            #endregion

            #region 不平衡张力计算
            //REM 不均匀覆冰不平衡张力计算********************************************************************
            comblinelevel.Items.Add("一类");
            comblinelevel.Items.Add("二类");
            comblinelevel.Items.Add("三类");
            comblinelevel.Text = Global.CalPara.Transmissionlinelevel;
            Txzlbc.Text = Global.CalPara.zlbc.ToString();

            Unicecoff1.Text = Global.CalPara.Unicecoff1.ToString();//不均匀覆冰工况下，杆塔不均匀覆冰率
            Unicecoff2.Text = Global.CalPara.Unicecoff2.ToString();
            
            combUnevenTensionCalCondition.Items.Add("最低气温");
            combUnevenTensionCalCondition.Items.Add("平均气温");
            combUnevenTensionCalCondition.Items.Add("最大风");
            combUnevenTensionCalCondition.Items.Add("覆冰");
            combUnevenTensionCalCondition.Items.Add("覆冰验算");
            combUnevenTensionCalCondition.Text = Global.CalPara.UnevenTensionCalCondition;// 任意工况不平衡张力计算
            Unicevalue.Text = Global.CalPara.Unicevalue.ToString();


            //REM 脱冰间隙校验**************************
            combTbCalCondition.Items.Add("覆冰");
            combTbCalCondition.Items.Add("覆冰验算");
            combTbCalCondition.Text = Global.CalPara.TbCalCondition;

            Tbicevalue.Text = Global.CalPara.Tbicevalue.ToString();
            Tbicecoff1.Text = Global.CalPara.Tbicecoff1.ToString();
            Tbicecoff2.Text = Global.CalPara.Tbicecoff2.ToString();

            //REM 断线工况覆冰率
            combBreakingTensionCalcondition.Items.Add("最低气温");
            combBreakingTensionCalcondition.Items.Add("平均气温");
            combBreakingTensionCalcondition.Items.Add("最大风");
            combBreakingTensionCalcondition.Items.Add("覆冰");
            combBreakingTensionCalcondition.Items.Add("覆冰验算");
            combBreakingTensionCalcondition.Text =Global.CalPara.BreakingTensionCalcondition;

            Dxicecoff10.Text = Global.CalPara.Dxicecoff10.ToString();
            Dxicecoff11.Text = Global.CalPara.Dxicecoff11.ToString();
            Dxicecoff12.Text = Global.CalPara.Dxicecoff12.ToString();
            Dxicecoff13.Text = Global.CalPara.Dxicecoff13.ToString();
            Dxicecoff14.Text = Global.CalPara.Dxicecoff14.ToString();
            Dxicecoff15.Text = Global.CalPara.Dxicecoff15.ToString();
            Dxicecoff16.Text = Global.CalPara.Dxicecoff16.ToString();
            Dxicecoff17.Text = Global.CalPara.Dxicecoff17.ToString();
            Dxicecoff18.Text = Global.CalPara.Dxicecoff18.ToString();

            Dxicecoff20.Text = Global.CalPara.Dxicecoff20.ToString();
            Dxicecoff21.Text = Global.CalPara.Dxicecoff21.ToString();
            Dxicecoff22.Text = Global.CalPara.Dxicecoff22.ToString();
            Dxicecoff23.Text = Global.CalPara.Dxicecoff23.ToString();
            Dxicecoff24.Text = Global.CalPara.Dxicecoff24.ToString();
            Dxicecoff25.Text = Global.CalPara.Dxicecoff25.ToString();
            Dxicecoff26.Text = Global.CalPara.Dxicecoff26.ToString();
            Dxicecoff27.Text = Global.CalPara.Dxicecoff27.ToString();
            Dxicecoff28.Text = Global.CalPara.Dxicecoff28.ToString();
            #endregion

            #region 金具和绝缘子安全系数
            //线路类型
            if ("一般线路".Equals(Global.CalPara.LineType))
                commonLine.Checked = true;
            else
                longspanLine.Checked = true;

            //REM 绝缘子机械强度安全系数**************************
            coffMaxload_PIns.Text = Global.CalPara.coffMaxload_PIns.ToString();
            coffMaxload_RIns.Text = Global.CalPara.coffMaxload_RIns.ToString();
            coffEverydayload_Ins.Text = Global.CalPara.coffEverydayload_Ins.ToString();
            coffLinebreakage_Ins.Text = Global.CalPara.coffLinebreakage_Ins.ToString();
            coffStrbreakage_Ins.Text = Global.CalPara.coffStrbreakage_Ins.ToString();
            coffRare_Ins.Text = Global.CalPara.coffRare_Ins.ToString();

            coffMaxload_PIns.ReadOnly = true;
            coffMaxload_RIns.ReadOnly = true;
            coffEverydayload_Ins.ReadOnly = true;
            coffLinebreakage_Ins.ReadOnly = true;
            coffStrbreakage_Ins.ReadOnly = true;
            coffRare_Ins.ReadOnly = true;

            //REM 金具机械强度安全系数**************************
            coffMaxload_Hardw.Text = Global.CalPara.coffMaxload_Hardw.ToString();
            coffEverydayload_Hardw.Text = Global.CalPara.coffEverydayload_Hardw.ToString();
            coffLinebreakage_Hardw.Text = Global.CalPara.coffLinebreakage_Hardw.ToString();
            coffStrbreakage_Hardw.Text = Global.CalPara.coffStrbreakage_Hardw.ToString();
            coffRare_Hardw.Text = Global.CalPara.coffRare_Hardw.ToString();

            coffMaxload_Hardw.ReadOnly = true;
            coffEverydayload_Hardw.ReadOnly = true;
            coffLinebreakage_Hardw.ReadOnly = true;
            coffStrbreakage_Hardw.ReadOnly = true;
            coffRare_Hardw.ReadOnly = true;

            coffMaxload_PIns.Minimum = 2.7M;//最大使用荷载，盘形绝缘子
            coffMaxload_PIns.Maximum = 5;
            coffMaxload_PIns.Increment = 0.1M;//每次增减0.1

            coffMaxload_RIns.Minimum = 3.0M;//最大使用荷载,棒型绝缘子
            coffMaxload_RIns.Maximum = 5;
            coffMaxload_RIns.Increment = 0.1M;//每次增减0.1

            coffEverydayload_Ins.Minimum = 4.0M;//常年荷载
            coffEverydayload_Ins.Maximum = 5;
            coffEverydayload_Ins.Increment = 0.1M;//每次增减0.1

            coffLinebreakage_Ins.Minimum = 1.8M;//断线荷载
            coffLinebreakage_Ins.Maximum = 5;
            coffLinebreakage_Ins.Increment = 0.1M;//每次增减0.1

            coffStrbreakage_Ins.Minimum = 1.5M;//断联荷载
            coffStrbreakage_Ins.Maximum = 5;
            coffStrbreakage_Ins.Increment = 0.1M;//每次增减0.1

            coffRare_Ins.Minimum = 1.5M;//稀有荷载
            coffRare_Ins.Maximum = 5;
            coffRare_Ins.Increment = 0.1M;//每次增减0.1


            coffMaxload_Hardw.Minimum = 2.5M;//最大使用荷载
            coffMaxload_Hardw.Maximum = 5;
            coffMaxload_Hardw.Increment = 0.1M;//每次增减0.1

            coffEverydayload_Hardw.Minimum = 4.0M;//常年荷载
            coffEverydayload_Hardw.Maximum = 5;
            coffEverydayload_Hardw.Increment = 0.1M;//每次增减0.1

            coffLinebreakage_Hardw.Minimum = 1.5M;//断线荷载
            coffLinebreakage_Hardw.Maximum = 5;
            coffLinebreakage_Hardw.Increment = 0.1M;//每次增减0.1

            coffStrbreakage_Hardw.Minimum = 1.5M;//断联荷载
            coffStrbreakage_Hardw.Maximum = 5;
            coffStrbreakage_Hardw.Increment = 0.1M;//每次增减0.1

            coffRare_Hardw.Minimum = 1.5M;//稀有荷载
            coffRare_Hardw.Maximum = 5;
            coffRare_Hardw.Increment = 0.1M;//每次增减0.1
            #endregion 

            comblinelevel.SelectedIndexChanged += Comblinelevel_SelectedIndexChanged;
            isLoading = false;// 初始化完成
        }

        private void frmSetCalParameter_FormClosed(object sender, FormClosedEventArgs e)
        {      
            //每次关闭都保存，存在缺点，并不是一个好的操作方式。
            //常用参数
            Global.CalPara.TxG= double.Parse(TxG.Text.Trim());
            Global.CalPara.TxIcedensity=double.Parse(TxIcedensity.Text.Trim());
            Global.CalPara.Grh = Grh.Text;
            //规程选择
            Global.CalPara.CodeVersion = OldVersion.Checked ? "GB50545-2010" : "DLT 5582-2020";
            //过牵引设置
            Global.CalPara.DRlen=double.Parse(DRlen.Text.Trim());
            Global.CalPara.BRlen=double.Parse(BRlen.Text.Trim());
            Global.CalPara.Rtemp=double.Parse(Rtemp.Text.Trim());
            //架线起始温度
            Global.CalPara.Jxt01=double.Parse(TxJxt01.Text.Trim());
            Global.CalPara.Jxt02=double.Parse(TxJxt02.Text.Trim());
            Global.CalPara.Jxdt0=double.Parse(TxJxdt0.Text.Trim());
            //覆冰增大系数
            Global.CalPara.Bf1=double.Parse(TxB1.Text.Trim());
            Global.CalPara.Bf2=double.Parse(TxB2.Text.Trim());
            Global.CalPara.Bf3=double.Parse(TxB3.Text.Trim());
            Global.CalPara.Bf4=double.Parse(TxB4.Text.Trim());
            Global.CalPara.Bf5=double.Parse(TxB5.Text.Trim());
            Global.CalPara.Bf6=double.Parse(TxB6.Text.Trim());
            Global.CalPara.Bf7=double.Parse(TxB7.Text.Trim());
            Global.CalPara.Bf8=double.Parse(TxB8.Text.Trim());
            Global.CalPara.Bf9=double.Parse(TxB9.Text.Trim());
            //单片绝缘子覆冰重量kg
            Global.CalPara.Wg1 = double.Parse(TxWg1.Text.Trim());
            Global.CalPara.Wg2 = double.Parse(TxWg2.Text.Trim());
            Global.CalPara.Wg3 = double.Parse(TxWg3.Text.Trim());
            Global.CalPara.Wg4 = double.Parse(TxWg4.Text.Trim());
            Global.CalPara.Wg5 = double.Parse(TxWg5.Text.Trim());
            Global.CalPara.Wg6 = double.Parse(TxWg6.Text.Trim());
            Global.CalPara.Wg7 = double.Parse(TxWg7.Text.Trim());
            Global.CalPara.Wg8 = double.Parse(TxWg8.Text.Trim());
            Global.CalPara.Wg9 = double.Parse(TxWg9.Text.Trim());


            //定位检查计算工况
            Global.CalPara.SuspensionStressCalcondition = combSuspensionStressCalcondition.Text.Trim();
            Global.CalPara.OverhangAngleCalcondition = combOverhangAngleCalcondition.Text.Trim();
            Global.CalPara.TStringAngleCalcondition = combTStringAngleCalcondition.Text.Trim();
            Global.CalPara.StrengthofTStringCalcondition = combStrengthofTStringCalcondition.Text.Trim();
            Global.CalPara.StrengthofClampCalcondition = combStrengthofClampCalcondition.Text.Trim();


            //不均匀覆冰不平衡张力计算
            Global.CalPara.Transmissionlinelevel = comblinelevel.Text;
            Global.CalPara.zlbc=double.Parse(Txzlbc.Text.Trim());
            Global.CalPara.Unicecoff1 = double.Parse(Unicecoff1.Text.Trim());
            Global.CalPara.Unicecoff2 = double.Parse(Unicecoff2.Text.Trim());
            Global.CalPara.UnevenTensionCalCondition = combUnevenTensionCalCondition.Text.Trim();
            Global.CalPara.Unicevalue=double.Parse(Unicevalue.Text.Trim());

            //脱冰间隙校验
            Global.CalPara.TbCalCondition=combTbCalCondition.Text.Trim();
            Global.CalPara.Tbicevalue=double.Parse(Tbicevalue.Text.Trim());
            Global.CalPara.Tbicecoff1=double.Parse(Tbicecoff1.Text.Trim());
            Global.CalPara.Tbicecoff2=double.Parse(Tbicecoff2.Text.Trim());

            //断线不平衡张力
            Global.CalPara.BreakingTensionCalcondition = combBreakingTensionCalcondition.Text;
            Global.CalPara.Dxicecoff10=double.Parse(Dxicecoff10.Text.Trim());
            Global.CalPara.Dxicecoff11=double.Parse(Dxicecoff11.Text.Trim());
            Global.CalPara.Dxicecoff12=double.Parse(Dxicecoff12.Text.Trim());
            Global.CalPara.Dxicecoff13=double.Parse(Dxicecoff13.Text.Trim());
            Global.CalPara.Dxicecoff14=double.Parse(Dxicecoff14.Text.Trim());
            Global.CalPara.Dxicecoff15=double.Parse(Dxicecoff15.Text.Trim());
            Global.CalPara.Dxicecoff16=double.Parse(Dxicecoff16.Text.Trim());
            Global.CalPara.Dxicecoff17=double.Parse(Dxicecoff17.Text.Trim());
            Global.CalPara.Dxicecoff18=double.Parse(Dxicecoff18.Text.Trim());
            Global.CalPara.Dxicecoff20=double.Parse(Dxicecoff20.Text.Trim());
            Global.CalPara.Dxicecoff21=double.Parse(Dxicecoff21.Text.Trim());
            Global.CalPara.Dxicecoff22=double.Parse(Dxicecoff22.Text.Trim());
            Global.CalPara.Dxicecoff23=double.Parse(Dxicecoff23.Text.Trim());
            Global.CalPara.Dxicecoff24=double.Parse(Dxicecoff24.Text.Trim());
            Global.CalPara.Dxicecoff25=double.Parse(Dxicecoff25.Text.Trim());
            Global.CalPara.Dxicecoff26=double.Parse(Dxicecoff26.Text.Trim());
            Global.CalPara.Dxicecoff27=double.Parse(Dxicecoff27.Text.Trim());
            Global.CalPara.Dxicecoff28=double.Parse(Dxicecoff28.Text.Trim());

            //线路类型
            Global.CalPara.LineType = commonLine.Checked ? "一般线路" : "大跨越";
            //金具和绝缘子安全系数
            Global.CalPara.coffMaxload_PIns = double.Parse(coffMaxload_PIns.Text.Trim());
            Global.CalPara.coffMaxload_RIns = double.Parse(coffMaxload_RIns.Text.Trim());
            Global.CalPara.coffEverydayload_Ins = double.Parse(coffEverydayload_Ins.Text.Trim());
            Global.CalPara.coffLinebreakage_Ins = double.Parse(coffLinebreakage_Ins.Text.Trim());
            Global.CalPara.coffStrbreakage_Ins = double.Parse(coffStrbreakage_Ins.Text.Trim());
            Global.CalPara.coffRare_Ins = double.Parse(coffRare_Ins.Text.Trim());

            Global.CalPara.coffMaxload_Hardw = double.Parse(coffMaxload_Hardw.Text.Trim());
            Global.CalPara.coffEverydayload_Hardw = double.Parse(coffEverydayload_Hardw.Text.Trim());
            Global.CalPara.coffLinebreakage_Hardw = double.Parse(coffLinebreakage_Hardw.Text.Trim());
            Global.CalPara.coffStrbreakage_Hardw = double.Parse(coffStrbreakage_Hardw.Text.Trim());
            Global.CalPara.coffRare_Hardw = double.Parse(coffRare_Hardw.Text.Trim());
        }

        private void Comblinelevel_SelectedIndexChanged(object sender, EventArgs e)
        {
            string[] para;
            switch (comblinelevel.Text)
            {
                case "一类":
                    Unicecoff1.Text = "0.2";//不同类别线路，不均匀覆冰率
                    Unicecoff2.Text = "0";
                    para = new string[]{  " 0.7", " 0.7", " 0.7", " 0.7", " 0.7", " 0.8", " 0.9", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0"};
                    break;
                case "二类":
                    Unicecoff1.Text = "0.3";
                    Unicecoff2.Text = "0.15";
                    para = new string[] { " 0.6", " 0.6", " 0.6", " 0.6", " 0.6", " 0.7", " 0.8", " 0.9", " 1.0",  " 0.7", " 0.7", " 0.7", " 0.7", " 0.7", " 0.8", " 0.9", " 1.0", " 1.0" };
                    break;
                case "三类":
                    Unicecoff1.Text = "0.4";
                    Unicecoff2.Text = "0.3";
                    para = new string[] {  " 0.5", " 0.5", " 0.5", " 0.5", " 0.5", " 0.6", " 0.7", " 0.8", " 0.9",  " 0.6", " 0.6", " 0.6", " 0.6", " 0.6", " 0.7", " 0.8", " 0.9", " 1.0" };
                    break;
                default:
                    para = new string[] {  " 0.7", " 0.7", " 0.7", " 0.7", " 0.7", " 0.8", " 0.9", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0", " 1.0"};
                    break;
            }

            Dxicecoff10.Text = para[0];
            Dxicecoff11.Text = para[1];
            Dxicecoff12.Text = para[2];
            Dxicecoff13.Text = para[3];
            Dxicecoff14.Text = para[4];
            Dxicecoff15.Text = para[5];
            Dxicecoff16.Text = para[6];
            Dxicecoff17.Text = para[7];
            Dxicecoff18.Text = para[8];

            Dxicecoff20.Text = para[9];
            Dxicecoff21.Text = para[10];
            Dxicecoff22.Text = para[11];
            Dxicecoff23.Text = para[12];
            Dxicecoff24.Text = para[13];
            Dxicecoff25.Text = para[14];
            Dxicecoff26.Text = para[15];
            Dxicecoff27.Text = para[16];
            Dxicecoff28.Text = para[17];
        }

        private void commonLine_CheckedChanged(object sender, EventArgs e)
        {
            string[] para = new string[] { " 2.7", " 3.0", " 4.0", " 1.8", " 1.5", " 1.5", " 2.5", " 4.0", " 1.5", " 1.5", " 1.5"};

            coffMaxload_PIns.Text = para[0];
            coffMaxload_RIns.Text = para[1];
            coffEverydayload_Ins.Text = para[2];
            coffLinebreakage_Ins.Text = para[3];
            coffStrbreakage_Ins.Text = para[4];
            coffRare_Ins.Text = para[5];

            coffMaxload_Hardw.Text = para[6];
            coffEverydayload_Hardw.Text = para[7];
            coffLinebreakage_Hardw.Text = para[8];
            coffStrbreakage_Hardw.Text = para[9];
            coffRare_Hardw.Text = para[10];
        }

        private void longspanLine_CheckedChanged(object sender, EventArgs e)
        {
            string[] para = new string[] { " 3.0", " 3.3", " 5.0", " 2.0", " 2.0", " 1.8", " 3.0", " 5.0", " 2.0", " 2.0", " 1.8" };

            coffMaxload_PIns.Text = para[0];
            coffMaxload_RIns.Text = para[1];
            coffEverydayload_Ins.Text = para[2];
            coffLinebreakage_Ins.Text = para[3];
            coffStrbreakage_Ins.Text = para[4];
            coffRare_Ins.Text = para[5];

            coffMaxload_Hardw.Text = para[6];
            coffEverydayload_Hardw.Text = para[7];
            coffLinebreakage_Hardw.Text = para[8];
            coffStrbreakage_Hardw.Text = para[9];
            coffRare_Hardw.Text = para[10];
        }

        private void TxJxt01_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            TxJxt02.Minimum = TxJxt01.Value;//设置终止温度最大最小值
            TxJxt02.Maximum = 60;
        }

        private void TxJxt02_ValueChanged(object sender, EventArgs e)
        {
            if (isLoading) return;//仅用来防止在初始化时触发事件
            TxJxt01.Minimum = -50;//设置终止温度最大最小值
            TxJxt01.Maximum = TxJxt02.Value;
        }
    }
}


using OHLD.Common;
using OHLD.Model.Structure;
using System;
using System.IO;


namespace OHLD
{
    public class Global
    {
        //系统数据库MySQL链接对象
        public static MySqlHelper dbSystem = new MySqlHelper(@"server=49.235.172.71;port=3306;database=xldb22_2_8;SSL Mode=None;uid=root;pwd=AHY001;pooling=true;CharSet=utf8;Connect Timeout=15;Allow User Variables=true");

        //本地数据库Access链接对象   判断是否为null可以作为当前是否已经有项目依据
        public static AccessDBHelper dbProject = new AccessDBHelper("Provider=Microsoft.ACE.OLEDB.12.0;Persist Security Info=False;Jet OLEDB:Database Password =Liuyz@0955;Data Source=" + Path.Combine(System.Environment.CurrentDirectory, "ahysddq.accdb"));
        
        //整个程序全局变量，用于存储计算公式设置中的部分参数
        public static Calparameter CalPara = new Calparameter();//构造函数，并完成了赋值
        public static ConfigHelp Config = new ConfigHelp();
        public const double Pi = Math.PI;//定义常量Π
        // 连接本地数据库，，再定义一个静态类来存储全局变量
        //public static string SQLConnectionString = "server=nj-cdb-0f7gahj7.sql.tencentcdb.com;port=63866;database=xldb22_2_8;uid=root;pwd=Zhou@200612186;pooling=true;CharSet=utf8;Connect Timeout=15;Allow User Variables=true";
        public static string SQLConnectionString = @"server=49.235.172.71;port=3306;database=xldb22_2_8;SSL Mode=None;uid=root;pwd=AHY001;pooling=true;CharSet=utf8;Connect Timeout=30;Allow User Variables=true";

        // 连接本地数据库，再定义一个静态类来存储全局变量
        //注意：如果你的Access版本是2007或更新（.accdb格式），则可能需要将连接字符串中的Provider更改为Microsoft.ACE.OLEDB.12.0。对于Access 2007之前的版本（.mdb格式），则使用Microsoft.Jet.OLEDB.4.0。
        //Public static string LocalConnectionString = @"Provider=Microsoft.jet.OLEDB.4.0;Persist Security Info=False;Jet OLEDB:Database Password = Liuyz@0955;Data Source=" & My.Application.Info.DirectoryPath & "\ahysddq.mdb";//连接本地数据库
        //public static string LocalConnectionString = @"Provider=Microsoft.Jet.OLEDB.4.0;Jet OLEDB:Database Password = Liuyz@0955;Data Source= (LocalDb)\ahysddq.mdb;Persist Security Info=False;";//连接本地数据库
        //public static string LocalConnectionString = @"Provider = Microsoft.ACE.OLEDB.12.0;Database Password = Liuyz@0955;Data Source=" + System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ahysddq.accdb";
        public static string LocalConnectionString = @"Provider = Microsoft.ACE.OLEDB.12.0;Data Source=" + Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location) + "\\ahysddq.accdb;Jet OLEDB:Database Password = Liuyz@0955;";
        public static bool LoginOK { get; set; } // 全局变量是否登录成功
        public static string Username { get; set; } // 用户的姓名，用来显示在界面上
        public static string UserRtx { get; set; } // 用户rtx账号
        public static int AdministratorOrNot { get; set; } // 用户编号
        public static string PWD { get; set; } // 用户密码
    }
}

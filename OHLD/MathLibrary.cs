using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace OHLD
{   
    /// <summary>
    /// 数学三角函数
    /// </summary>
    public class MathLibrary
    {
        /// <summary>
        /// Secant
        /// </summary>
        public static double Sec(double Number)
        {
            return 1 / Math.Cos(Number);
        }


        /// <summary>
        /// Cosecant
        /// </summary>
        public static double Csc(double Number)
        {
            return 1 / Math.Sin(Number);
        }

        /// <summary>
        /// Cotangent
        /// </summary>
        public static double Ctn(double Number)
        {
            return 1 / Math.Tan(Number);
        }

        /// <summary>
        /// Inverse Sine
        /// </summary>
        public static double ASin(double Number)
        {
            return Math.Atan(Number / Math.Sqrt(-Number * Number + 1));
        }

        /// <summary>
        /// Inverse Cosine
        /// </summary>
        public static double ACos(double Number)
        {
            return Math.Atan(-Number / Math.Sqrt(-Number * Number + 1)) + 2 * Math.Atan(1);
        }

        /// <summary>
        /// Inverse Secant
        /// </summary>
        public static double ASec(double Number)
        {
            return Math.Atan(Number / Math.Sqrt(Number * Number - 1)) + Math.Sign((Number) - 1) * (2 * Math.Atan(1));
        }

        /// <summary>
        /// Inverse Cosecant
        /// </summary>
        public static double ACsc(double Number)
        {
            return Math.Atan(Number / Math.Sqrt(Number * Number - 1)) + (Math.Sign(Number) - 1) * (2 * Math.Atan(1));
        }

        /// <summary>
        /// Inverse Cotangent
        /// </summary>
        public static double ACtn(double Number)
        {
            return Math.Atan(Number) + 2 * Math.Atan(1);
        }

        /// <summary>
        /// Hyperbolic Sine
        /// </summary>
        public static double SinH(double Number)
        {
            return (Math.Exp(Number) - Math.Exp(-Number)) / 2;
        }

        /// <summary>
        /// Hyperbolic Cosine
        /// </summary>
        public static double CosH(double Number)
        {
            return (Math.Exp(Number) + Math.Exp(-Number)) / 2;
        }

        /// <summary>
        /// Hyperbolic Tangent
        /// </summary>
        public static double TanH(double Number)
        {
            return (Math.Exp(Number) - Math.Exp(-Number)) / (Math.Exp(Number) + Math.Exp(-Number));
        }

        /// <summary>
        /// Hyperbolic Secant
        /// </summary>
        public static double SecH(double Number)
        {
            return 2 / (Math.Exp(Number) + Math.Exp(-Number));
        }

        /// <summary>
        /// Hyperbolic Cosecant
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double CscH(double Number)
        {
            return 2 / (Math.Exp(Number) - Math.Exp(-Number));
        }

        /// <summary>
        /// Hyperbolic Cotangent
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double CtnH(double Number)
        {
            return (Math.Exp(Number) + Math.Exp(-Number)) / (Math.Exp(Number) - Math.Exp(-Number));
        }

        /// <summary>
        /// Inverse Hyperbolic Sine
        /// </summary>
        /// <param name="number"></param>
        /// <returns></returns>
        public static double ASinH(double number)
        {
            return Math.Log(number + Math.Sqrt(number * number + 1));
        }

        /// <summary>
        /// Inverse Hyperbolic Math.Cosine
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double ACosH(double Number)
        {
            return Math.Log(Number + Math.Sqrt(Number * Number - 1));
        }

        /// <summary>
        /// Inverse Hyperbolic Tangent
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double ATanH(double Number)
        {
            return Math.Log((1 + Number) / (1 - Number)) / 2;
        }

        /// <summary>
        /// Inverse Hyperbolic Secant
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double ASecH(double Number)
        {
            return Math.Log((Math.Sqrt(-Number * Number + 1) + 1) / Number);
        }

        /// <summary>
        /// Inverse Hyperbolic Cosecant
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double ACscH(double Number)
        {
            return Math.Log((Math.Sign(Number) * Math.Sqrt(Number * Number + 1) + 1) / Number);
        }

        /// <summary>
        /// Inverse Hyperbolic Cotangent
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double ACtnH(double Number)
        {
            return Math.Log((Number + 1) / (Number - 1)) / 2;
        }

        /// <summary>
        /// Logarithm to base N
        /// </summary>
        /// <param name="Base"></param>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double LogN(double Base, double Number)
        {
            return Math.Log(Number) / Math.Log(Base);
        }

        /// <summary>
        /// Convert degrees to radians
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double DegToRad(double Number)
        {
            return Number * 0.0174532925199433; // *pi/180
        }

        public static bool IsNullOrEmpty(object value)
        {
            return value == null
                || value == DBNull.Value
                || string.IsNullOrWhiteSpace(value.ToString());
        }
        /// <summary>
        /// Convert radians to degrees
        /// </summary>
        /// <param name="Number"></param>
        /// <returns></returns>
        public static double RadToDeg(double Number)
        {
            return Number * 57.2957795130824; // 180/pi
        }

        #region 定义度分秒转换函数
        /// <summary>
        /// 度分秒转字符，将4.5059转换为字符4°50′59″
        /// </summary>
        /// <param name="angle"></param>
        /// <returns></returns>
        public static string AngleTransString(double angle)
        {
            try
            {
                string d = angle.ToString().Split('.')[0];//度
                string f; //分
                string s;//秒
                if (angle.ToString().Split('.').Length > 1)
                {
                    string end21 = angle.ToString().Split('.')[1];
                    if (end21.Length >2)
                    {
                        f = angle.ToString().Split('.')[1].Substring(0, 2);
                        s = angle.ToString().Replace(d + "." + f, "");
                    }
                    else
                    {
                        f = angle.ToString().Split('.')[1];
                        s = "00";
                    }
                }
                else
                {
                    f = "00";
                    s = "00";
                }
                return d + "°" + f.PadRight(2, '0') + "′" + s.PadRight(2, '0') + "″";
            }
            catch
            {

            }
            return "";
        }


        /// <summary>
        /// 十进制角度转度分秒格式
        /// </summary>
        /// <param name="decimalDegrees">十进制表示的角度</param>
        /// <returns></returns>
        public static string AngleDecimalToString(double decimalDegrees)
        {
            int d = (int)decimalDegrees;
            double faa = (decimalDegrees - d) * 60;
            int f = (int)((decimalDegrees - d) * 60);
            double s = Math.Round((faa - f) * 60, 0);
            return d.ToString() + "." + f.ToString().PadRight(2, '0') + s.ToString().PadRight(2, '0');
        }


        /// <summary>
        /// 将度分秒转换为十进制:如4.5059度分秒转为4.8497
        /// </summary>
        /// <param name="angle"></param>
        /// <returns></returns>
        public static double AngleTransDecimal(string angle)
        {
            double d = double.Parse(angle.ToString().Split('.')[0]);//度
            double f; //分
            double s;//秒
            if (angle.ToString().Split('.').Length > 1)
            {
                string end21 = angle.ToString().Split('.')[1];
                if (end21.Length > 2)
                {
                    f = double.Parse(angle.ToString().Split('.')[1].Substring(0, 2));
                    string ss = angle.ToString().Replace(d + "." + f, "");
                    if (ss.Length > 2)
                    {
                        s = double.Parse(ss) / Math.Pow(10, ss.Length - 2);
                    }
                    else
                    {
                        s = double.Parse(ss);
                    }
                }
                else
                {
                    f = double.Parse(angle.ToString().Split('.')[1]);
                    s = 0;
                }
            }
            else
            {
                f = 0;
                s = 0;
            }
            double result = angle.StartsWith("-") ? d - f / 60 - s / 3600 : d + f / 60 + s / 3600;//需要区分正负数
            return result;
        }

        #endregion

    }
}

using static System.Windows.Forms.VisualStyles.VisualStyleElement;
using System.Globalization;
using System.Diagnostics;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Text;
using System.Security.Cryptography;
using System;

namespace KeyGenerator
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
            Application.EnableVisualStyles();
            makeRSA(); Console.WriteLine("A");
        }

        private void button1_Click(object sender, EventArgs e)
        {
            string encrypted = textBox1.Text;
            RSACryptoServiceProvider rsa = new RSACryptoServiceProvider(2048);
            rsa.PersistKeyInCsp = false;
            rsa.FromXmlString("<RSAParameters xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\">  <Exponent>AQAB</Exponent>  <Modulus>1oMZopXCqdUmPnEvTHSGj2r5Q4pzeziD5O4zIZ6EnlatOLb3Qh5OK0Io4NOGyYHl/h09Vy5fQZKPmVofBChdyWC3FSXvyxQyH0rYXLiX2+yC9yj0K6D+s4OvhOAfyuNkxQwRd2TmwOk7WnJucZMW59Uvdx57XrJIlDy7Vlve/jdmJ+DnjnT4apxOujas8rTFUd8DoaKdIkA/eyJcgJ8nJjayBzwK7GfFvTZPhfznNyyvhHKA3idkT1UaV/SbsEQNSzlCz7L/5TYxQTw/khQWqaZE+V8SekXInBc/FW+02jV38vGvxGKkR5n6iiMOqXTbEI6Z4xQCjay/cMtedO5uSQ==</Modulus>  <P>5fPAzfyKwVMEbEa/AcOWgLYqCCzO6/THkrkiPuDskRsNvBDr1Sbj0qMxCZQrbp+c2tqWYi9vzLTjEaaEpC/XE5CU5ShF6fFrHa2M0nXWgCvwrglAk2on1Iwvq1OK9Ck1bd8dZs5EkfLG7SsFhoUajQ7l2ofemVc3y0PNABSaRSM=</P>  <Q>7s+cLlyK0aR9slBj/XqHFuYLyfgZKiOtzH5hGMWr4S9OcJGlc201kGqnr0Byv5Gxq6X30kbzYfEdB+Riw+TlLmzJptICqbEpmw/scPlGoseOrXcN2x20hqR9JinBMiboXcx/2AAeda+hjC2IfZP1Ptdf76zZ3gTvLP2HyONXA6M=</Q>  <DP>fPiBIzGJs1FLyRCVw/6o76CQrUq01hV81OeajfOtfZrnVvsXQAtXq2UXRG5rQD6sf2BmdEv1hZoVAcWutpBtYeukj/nYLTEQFtv3+XUjMxsuPVc36iW6KdBaI9FOZi1zJRgpoXKeX3dC1ygXY6k46cpb7u0Cc/Grl+NsKQwJX2M=</DP>  <DQ>kD2Vd+stbbKMuUcVHeUD8zC/rh3MFUe3kexDeVLrnfeUySkvZahw0emZnqCurkaxqZt1M+zm1CFuB3ZKsUdvpbrPkZMHSLdZCe90QEhQAcHGy788/zvR7gEsFgDiUAhwETeTgEOSIkMSsDhQWIkld+9eYsVkUlVooSQA/7VQuUE=</DQ>  <InverseQ>GJz3ymMCcznNIT6jpii0ZzvRjNqjrn5ohoENSxH//3Av85xMhfPifeUO4ldtpjNYQ0STtclNbNIsBs/VX0EYQoxSdMH4JYBtFS6tCcAYoKHW+3/LWd7GVU2hsiriCFFLy1gvFySveKHF8/wbij8yw4OJ31vF/U/w4Xg7UXaLInM=</InverseQ>  <D>b8moTVMwO+MpZ/cCCBzdltXPioQXREqiaWY83TNHt2BCK0EmP52dbOuwc+Gn51E7cx73vXwcBgcDsI4Hhdonbe9p2aqIeVNP/4C4mjFUajap1XXRMP9YXGKu0FcgGlJATHPKkmbR3gxtcugZaDSYBj7R2ojXD/Vm32F62zlLTzzJRRF+PLU3IDGwjkcOCgOSvY2rjW2DO/Yuwu6Wz6wZCk2poFlgqDZJNUxXYJ2VXFp3E2Eg9B6LPHBg13sevtmYeD0XdMZeHqcZL8koLmx1eyJyHzYtygFpFUZEULmO6aYGkLGPoJMRpgDTa+xYsgEIUyfYmut38VnfAHwS0Sz3JQ==</D></RSAParameters>");
            string id = Encoding.UTF8.GetString(rsa.Decrypt(StringToByteArray(encrypted), true)).Replace("Gh7Sj_)ksuPDqn2kZ", "");
            Console.WriteLine(Encoding.UTF8.GetString(ToSha256(Encoding.UTF8.GetBytes(id))));
            Console.WriteLine(Convert.ToBase64String(ToSha256(Encoding.UTF8.GetBytes(id))));
        }

        private byte[] ToSha256(byte[] data)
        {
            using (SHA256 sha = SHA256.Create())
            {
                // ComputeHash - returns byte array
                return sha.ComputeHash(data);
            }
        }

        public static byte[] StringToByteArray(string hex)
        {
            if (hex.Length % 2 == 1)
                throw new Exception("The binary key cannot have an odd number of digits");

            byte[] arr = new byte[hex.Length >> 1];

            for (int i = 0; i < hex.Length >> 1; ++i)
            {
                arr[i] = (byte)((GetHexVal(hex[i << 1]) << 4) + (GetHexVal(hex[(i << 1) + 1])));
            }

            return arr;
        }

        public static int GetHexVal(char hex)
        {
            int val = (int)hex;
            //For uppercase A-F letters:
            //return val - (val < 58 ? 48 : 55);
            //For lowercase a-f letters:
            //return val - (val < 58 ? 48 : 87);
            //Or the two combined, but a bit slower:
            return val - (val < 58 ? 48 : (val < 97 ? 55 : 87));
        }

        public static void makeRSA()
        {
            var rsa = RSA.Create();
            rsa.KeySize = 2048;
            Console.WriteLine(rsa.ToXmlString(true));
            Console.WriteLine("Public: "+ rsa.ToXmlString(false));
        }
    }
}


using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Management;
using System.Windows.Forms;
using System.IO;
using System.Configuration;
using System.Data.OleDb;
using System.Drawing;
using System.Threading;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Net.NetworkInformation;
using System.Security.Cryptography; 

namespace dlsm
{
    public partial class License : Form
    {
        public License()
        {
            InitializeComponent();
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void License_Load(object sender, EventArgs e)
        {
            string cpuInfo = string.Empty;
            ManagementClass mc = new ManagementClass("win32_processor");
            ManagementObjectCollection moc = mc.GetInstances();

            foreach (ManagementObject mo in moc)
            {
                if (cpuInfo == "")
                {
                    //Get only the first CPU's ID
                    cpuInfo = mo.Properties["processorID"].Value.ToString();
                    break;
                }
            }
            textBox1.Text = cpuInfo.Substring(0, 4);
            textBox2.Text = cpuInfo.Substring(4, 4);
            textBox3.Text = cpuInfo.Substring(8, 4);
            textBox4.Text = cpuInfo.Substring(12, 4);
        }
        public static string Encrypt(string input, string key)
        {
            byte[] inputArray = UTF8Encoding.UTF8.GetBytes(input);
            TripleDESCryptoServiceProvider tripleDES = new TripleDESCryptoServiceProvider();
            tripleDES.Key = UTF8Encoding.UTF8.GetBytes(key);
            tripleDES.Mode = CipherMode.ECB;
            tripleDES.Padding = PaddingMode.PKCS7;
            ICryptoTransform cTransform = tripleDES.CreateEncryptor();
            byte[] resultArray = cTransform.TransformFinalBlock(inputArray, 0, inputArray.Length);
            tripleDES.Clear();
            return Convert.ToBase64String(resultArray, 0, resultArray.Length);
        }
        string foldername1 = "License";
        private void button1_Click(object sender, EventArgs e)
        {
            DateTime dt = DateTime.Now;
           Int32 month = dt.Month;
           string monthh = month.ToString();
           if (monthh.Length == 1)
           {
               monthh = "0" + monthh;
           }
           Int32 year = dt.Year;
           string yearr = year.ToString();
           if (yearr.Length == 1)
           {
               yearr = "0" + yearr;
           }
           Int32 day = dt.Day;
           string dayy = day.ToString();
           if (dayy.Length == 1)
           {
               dayy = "0" + dayy;
           }
         //  string key = textBox1.Text + textBox2.Text + textBox3.Text + textBox4.Text + dayy+monthh + yearr + "DLMSAEW";
           string encrptkey = textBox1.Text + textBox2.Text + textBox3.Text + textBox4.Text;
           string Cipher = Encrypt(encrptkey, "sblw-3hn8-sqoy19");
           string key = Cipher +"@"+ dayy + monthh + yearr + "DLMSAEW";
           string TextfileName = @"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + "\\Generation_key\\" + "GENKEY" + ".lbk";
           if (!Directory.Exists(@"C:\AEWBCS\Terra_V1.0.1\" + foldername1))
           {
              // Directory.CreateDirectory(@"C:\AEWBCS\Terra_V1.0.1" + foldername1);
               string ff = "Generation_key";
               if (!Directory.Exists(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + ff))
               {
                   Directory.CreateDirectory(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + ff);
               
                   FileInfo fileInfo = new System.IO.FileInfo(TextfileName);
                   if (!fileInfo.IsReadOnly) fileInfo.IsReadOnly = true;
                   NetworkInterface[] ni = NetworkInterface.GetAllNetworkInterfaces();
                   string macadd = string.Empty;
                   foreach (NetworkInterface adapter in ni)
                   {
                       if (macadd == string.Empty)
                       {
                           IPInterfaceProperties properties = adapter.GetIPProperties();
                           macadd = adapter.GetPhysicalAddress().ToString();
                       }
                   }
                   string macrev = "";
                   for (int i = macadd.Length - 1; i >= 0; i--)
                   {
                       macrev = macrev + macadd[i];
                   }
                   string tt = "@" + macrev;
                   key = key + tt;
                   File.AppendAllText(TextfileName, Convert.ToString(key) + "\r\n");
               }
               MessageBox.Show("File Generated");
           }
           else
           {
              // Directory.CreateDirectory(@"C:\AEWBCS\Terra_V1.0.1" + foldername1);
               string ff = "Generation_key";
               if (!Directory.Exists(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + ff))
               {
                   Directory.CreateDirectory(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + ff);
                   //  FileIO.WriteEncryptedFile(TextfileName, "HELLO");
                   FileInfo fileInfo = new System.IO.FileInfo(TextfileName);
                   if (!fileInfo.IsReadOnly) fileInfo.IsReadOnly = true;
                   NetworkInterface[] ni = NetworkInterface.GetAllNetworkInterfaces();
                   string macadd = string.Empty;
                   foreach (NetworkInterface adapter in ni)
                   {
                       if (macadd == string.Empty)
                       {
                           IPInterfaceProperties properties = adapter.GetIPProperties();
                           macadd = adapter.GetPhysicalAddress().ToString();
                       }
                   }
                   string macrev = "";
                   for (int i = macadd.Length - 1; i >= 0; i--)
                   {
                       macrev = macrev + macadd[i];
                   }
                   string tt = "@" + macrev;
                   key = key + tt;
                   File.AppendAllText(TextfileName, Convert.ToString(key) + "\r\n");
                   MessageBox.Show("File Generated");
               }
               else
               {
                   MessageBox.Show("Already File Generated");
               }
           }
           
        }

        private void button2_Click(object sender, EventArgs e)
        {
            string ff = "Generation_key";
            if (Directory.Exists(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + ff))
            {
                string TextfileName = @"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + "\\Generation_key\\" + "GENKEY" + ".lbk";
                string[] lines = File.ReadAllLines("" + TextfileName + "");
                string vallpass;
                DateTime dt = DateTime.Now;
                Int32 curmonth = dt.Month;
                string day = lines[0].Substring(16, 2);
                Int32 pasday = Int32.Parse(day);
                string month = lines[0].Substring(18, 2);
                Int32 patmoth = Int32.Parse(month);
                string year = lines[0].Substring(20, 4);
                Int32 curyear = dt.Year;
                string curyearr = curyear.ToString();
                if (curyearr.Length == 1)
                {
                    curyearr = "0" + curyearr;
                }
                DateTime daysLeft = DateTime.Parse(day + "/" + month + "/" + year);
                DateTime startDate = DateTime.Now;

                //Calculate countdown timer.
                TimeSpan t = startDate - daysLeft;
                string t1 = t.Days.ToString();
                if (t.Days <= 365)
                {
                    if (textBox5.Text != "" && textBox5.Text.Length == 4 && textBox6.Text != "" && textBox6.Text.Length == 4 && textBox7.Text != "" && textBox7.Text.Length == 4 && textBox8.Text != "" && textBox8.Text.Length == 4)
                    {
                        Int32 hh3 = (int)Convert.ToChar(textBox3.Text.Substring(0, 1));
                        if (hh3 >= 48 && hh3 <= 52)
                        {
                            hh3 = hh3 + 2;
                        }
                        else if (hh3 >= 53 && hh3 <= 57)
                        {
                            hh3 = hh3 - 2;
                        }
                        else if (hh3 >= 65 && hh3 <= 83)
                        {
                            hh3 = hh3 + 7;
                        }
                        else if (hh3 >= 84 && hh3 <= 90)
                        {
                            hh3 = hh3 - 7;
                        }
                        else if (hh3 >= 97 && hh3 <= 115)
                        {
                            hh3 = hh3 + 7;
                        }
                        else if (hh3 >= 116 && hh3 <= 122)
                        {
                            hh3 = hh3 - 7;
                        }
                        char c = Convert.ToChar(hh3);
                        string hht3 = c.ToString();
                        //  string hht3 = hh3.ToString();

                        Int32 hh4 = (int)Convert.ToChar(textBox4.Text.Substring(0, 1));
                        if (hh4 >= 48 && hh4 <= 52)
                        {
                            hh4 = hh4 + 2;
                        }
                        else if (hh4 >= 53 && hh4 <= 57)
                        {
                            hh4 = hh4 - 2;
                        }
                        else if (hh4 >= 65 && hh4 <= 83)
                        {
                            hh4 = hh4 + 7;
                        }
                        else if (hh4 >= 84 && hh4 <= 90)
                        {
                            hh4 = hh4 - 7;
                        }
                        else if (hh3 >= 97 && hh3 <= 115)
                        {
                            hh4 = hh4 + 7;
                        }
                        else if (hh3 >= 116 && hh3 <= 122)
                        {
                            hh4 = hh4 - 7;
                        }
                        char c1 = Convert.ToChar(hh4);
                        string hht4 = c1.ToString();
                        // string hht4 = hh4.ToString();
                        Int32 hh2 = (int)Convert.ToChar(textBox2.Text.Substring(0, 1));
                        if (hh2 >= 48 && hh2 <= 52)
                        {
                            hh2 = hh2 + 2;
                        }
                        else if (hh2 >= 53 && hh2 <= 57)
                        {
                            hh2 = hh2 - 2;
                        }
                        else if (hh2 >= 65 && hh2 <= 83)
                        {
                            hh2 = hh2 + 7;
                        }
                        else if (hh2 >= 84 && hh2 <= 90)
                        {
                            hh2 = hh2 - 7;
                        }
                        else if (hh3 >= 97 && hh3 <= 115)
                        {
                            hh2 = hh2 + 7;
                        }
                        else if (hh3 >= 116 && hh3 <= 122)
                        {
                            hh2 = hh2 - 7;
                        }
                        char c2 = Convert.ToChar(hh2);
                        string hht2 = c2.ToString();
                        //string hht2 = hh2.ToString();
                        Int32 hh1 = (int)Convert.ToChar(textBox1.Text.Substring(0, 1));
                        if (hh1 >= 48 && hh1 <= 52)
                        {
                            hh1 = hh1 + 2;
                        }
                        else if (hh1 >= 53 && hh1 <= 57)
                        {
                            hh1 = hh1 - 2;
                        }
                        else if (hh1 >= 65 && hh1 <= 83)
                        {
                            hh1 = hh1 + 7;
                        }
                        else if (hh1 >= 84 && hh1 <= 90)
                        {
                            hh1 = hh1 - 7;
                        }
                        else if (hh3 >= 97 && hh3 <= 115)
                        {
                            hh1 = hh1 + 7;
                        }
                        else if (hh3 >= 116 && hh3 <= 122)
                        {
                            hh1 = hh1 - 7;
                        }
                        char c3 = Convert.ToChar(hh1);
                        string hht1 = c3.ToString();
                        // string hht1 = hh1.ToString();
                        //  vallpass = vallpass + hht + "-";
                        if (textBox5.Text.Substring(0, 1) == hht3 && textBox6.Text.Substring(0, 1) == hht4 && textBox7.Text.Substring(0, 1) == hht1 && textBox8.Text.Substring(0, 1) == hht2)
                        {
                            DateTime dt1 = DateTime.Now;
                            string dayy = dt1.Day.ToString();
                            if (dayy.Length == 1)
                            {
                                dayy = "0" + dayy;
                            }
                            string monthh = dt1.Month.ToString();
                            if (monthh.Length == 1)
                            {
                                monthh = "0" + monthh;
                            }
                            string yearr = dt1.Year.ToString();
                            MessageBox.Show("Your system BCS is registred");
                            string key = textBox5.Text + textBox6.Text + textBox7.Text + textBox8.Text + dayy + monthh + yearr + "DLMSAEW";
                            string TextfileName1 = @"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + "\\License_key\\" + "LENKEY" + ".lbk";
                            string ff1 = "License_key";
                            if (Directory.Exists(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\" + foldername1))
                            {
                                Directory.CreateDirectory(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5Terra_V1.0.1\" + foldername1);

                                if (!Directory.Exists(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + ff1))
                                {
                                    Directory.CreateDirectory(@"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\License\" + ff1);
                                    File.AppendAllText(TextfileName1, Convert.ToString(key) + "\r\n");
                                }
                            }
                            textBox1.Clear(); textBox2.Clear(); textBox3.Clear(); textBox4.Clear();
                            textBox5.Clear();
                            textBox6.Clear();
                            textBox7.Clear();
                            textBox8.Clear();
                            License hh = new License();
                            hh.Close();
                            hh.Hide();
                        }
                        else
                        {
                            MessageBox.Show("ENTER VALID License Key!!!!!!");
                            textBox5.Clear();
                            textBox6.Clear();
                            textBox7.Clear();
                            textBox8.Clear();
                        }
                    }
                    else
                    {
                        MessageBox.Show("ENTER VALID License Key!!!!!!");
                        textBox5.Clear();
                        textBox6.Clear();
                        textBox7.Clear();
                        textBox8.Clear();

                    }

                }
                else
                {
                    MessageBox.Show("you have expired registration plz contact to vendor");
                    textBox5.Clear();
                    textBox6.Clear();
                    textBox7.Clear();
                    textBox8.Clear();
                }
            }
            else
            {
                MessageBox.Show("please generate  Key!!!!!!");
                textBox5.Clear();
                textBox6.Clear();
                textBox7.Clear();
                textBox8.Clear();
            }
        }

        private void textBox6_TextChanged(object sender, EventArgs e)
        {

        }

        private void button4_Click(object sender, EventArgs e)
        {
            
           Form2 ne = new Form2();
           ne.Show();
           this.Hide();
        }
    }
}

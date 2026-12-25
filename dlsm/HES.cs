using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO.Ports;
using System.Globalization;
using System.Security.Cryptography;
using System.IO;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using System.Data.OleDb;
using System.Security.Cryptography;
using System.Net;
using System.Net.Sockets;
using System.Threading;

namespace dlsm
{
    public partial class HES : Form
    {
        public HES( )
        {
            
            InitializeComponent();
        }
        string v1, v2, v3;
        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
          //  if(comboBox1.se
        }
        int hr1 = 0, min1 = 0, sec1 = 0, day1 = 0, month1 = 0, year1 = 0;
        public string MRrtc11(UInt32 g, string time)
        {
            string time1;
            int[] DaysInMonth = { 0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334, 365 };
            UInt32 mc, rd;
            int u8 = 0, Temp = 0;
            mc = g;

            sec1 = (int)(mc % 60);
            mc /= 60;

            hr1 = (int)((mc % 1440) / 60);
            min1 = (int)(mc % 60);

            rd = mc / 1440;

            year1 = 0;

            while (u8 == 0)
            {
                if (year1 % 4 == 0)
                {
                    if (rd >= 366)
                    {
                        year1++;
                        rd -= 366;
                    }
                    else
                    {
                        u8 = 1;
                    }
                }
                else
                {
                    if (rd >= 365)
                    {
                        year1++;
                        rd -= 365;
                    }
                    else
                    {
                        u8 = 1;
                    }
                }
            }

            rd++;

            if ((year1 % 4) == 0)
            {
                if (rd > DaysInMonth[2])
                {
                    rd--;
                    Temp = 1;
                }
            }
            for (int i1 = 0; i1 < 12; i1++)
            {
                if (rd > DaysInMonth[i1] && rd <= DaysInMonth[i1 + 1])
                {
                    month1 = i1 + 1;
                    day1 = (int)(rd - DaysInMonth[i1]);
                    if (month1 == 2)
                        day1 += Temp;
                }
            }
            time1 = day1.ToString("00") + "/" + month1.ToString("00") + "/" + year1.ToString("00") + "   " + hr1.ToString("00") + ":" + min1.ToString("00") + ":" + sec1.ToString("00");
            //  time1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00")+ ":" + sec.ToString("00");
            return time1;
        }
        int hr = 0, min = 0, sec = 0, day = 0, month = 0, year = 0;
        public string rtc11(UInt32 g, string time)
        {
            string time1;
            int[] DaysInMonth = { 0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334, 365 };
            UInt32 mc, rd;
            int u8 = 0, Temp = 0;
            mc = g;

            sec = (int)(mc % 60);
            mc /= 60;

            hr = (int)((mc % 1440) / 60);
            min = (int)(mc % 60);

            rd = mc / 1440;

            year = 0;

            while (u8 == 0)
            {
                if (year % 4 == 0)
                {
                    if (rd >= 366)
                    {
                        year++;
                        rd -= 366;
                    }
                    else
                    {
                        u8 = 1;
                    }
                }
                else
                {
                    if (rd >= 365)
                    {
                        year++;
                        rd -= 365;
                    }
                    else
                    {
                        u8 = 1;
                    }
                }
            }

            rd++;

            if ((year % 4) == 0)
            {
                if (rd > DaysInMonth[2])
                {
                    rd--;
                    Temp = 1;
                }
            }
            for (int i1 = 0; i1 < 12; i1++)
            {
                if (rd > DaysInMonth[i1] && rd <= DaysInMonth[i1 + 1])
                {
                    month = i1 + 1;
                    day = (int)(rd - DaysInMonth[i1]);
                    if (month == 2)
                        day += Temp;
                }
            }
            time1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00");
            //  time1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00")+ ":" + sec.ToString("00");
            return time1;
        }
       // Int32 attemp = 0;
        public byte Crc8(byte inCrc, byte inData)
        {
            int i, p;
            byte val;


            p = inCrc ^ inData;
            val = (byte)p;
            for (i = 0; i < 8; i++)
            {
                if ((val & 0x80) != 0)
                {
                    val <<= 1;
                    val ^= 0x07;
                }
                else
                {
                    val <<= 1;
                }
            }
            return val;
        }
        byte[] recivbuf = new byte[1024];
        TcpClient tc;
        TcpListener tl;
        Int32 attemp = 0;
        string serialno = "";
        public bool RFnewGeneralData()
        {
          //  Array.Clear(recivbuf, 0, recivbuf.Length);
            //   Connect();


            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            //  byte checksum = 0;
            string ch;
            Int32 packet;

            string[] g = new string[11] { "41", "45", "57", "FF", "FF", "FF", "FF", "01", "00", "CC", "00" };
            int checksum = 0;
            //  string chckdata = "";
            byte chsum = 0;
            //string ch;
            for (int i = 0; i < g.Length; i++)
            {
                int chksumdata = (int.Parse(g[i], NumberStyles.HexNumber));

                checksum = checksum + (chksumdata);
            }
            checksum = ((byte)checksum) & 0xFF;
            chsum = (byte)checksum;
            byte[] gncmd = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00, 0xCC, 0x00, (byte)checksum };

            string[] rcvArray = new string[0];
            serialPort1.PortName = v1;
            int payload = 0;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();

            serialPort1.Write(gncmd, 0, gncmd.Length);
         //   tl.Start();
         //   string ip = "192.168.1.228";
         //   Int32 pt = Convert.ToInt32("8101");
          //  IPAddress ipad = IPAddress.Parse(ip);
           
          //  Int32 prt = pt;

       //     tc.Client.Send(gncmd);
            Thread.Sleep(300);
            while (true)
            {
            try
            {
               // tc.Client.ReceiveTimeout = 50000;
               // int rcbyte;


               // int hh = tc.Client.Receive(recivbuf);
               // //   tc.Client.Receive(recivbuf);
               // int hh1 = tc.Client.ReceiveBufferSize;
                serialPort1.ReadTimeout = 1000;
                int portdata = serialPort1.ReadByte();
                string data = int.Parse(portdata.ToString()).ToString("X");
              //  if (recivbuf.Length > 1 && int.Parse(recivbuf[0].ToString()).ToString("X") == "41")
              //  {
                  //  for (int i = 0; i <= hh; i++)
                  //  {
                      //  string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }
                        if (rcvArray.Length == 3 && data != "FF")
                        {
                            //  rcvArray = new string[0];
                            //   chckdata = "";
                            realdata = true;
                        }

                        if (realdata)
                        {
                            if (progressBar1.Value >= 90)
                                progressBar1.Value = 10;
                            progressBar1.Value = progressBar1.Value + 10;
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 6 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        {

                            realdata = true;
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);
                            //rcvArray[rcvArray.Length - 3] = "42";
                            //rcvArray[rcvArray.Length - 2] = "53";
                            //rcvArray[rcvArray.Length - 1] = "53";
                            rcvArray[rcvArray.Length - 3] = "41";
                            rcvArray[rcvArray.Length - 2] = "45";
                            rcvArray[rcvArray.Length - 1] = "57";

                        }
                        if (rcvArray.Length == 12)
                        {
                            payload = Convert.ToInt32((rcvArray[10]), 16);
                            if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "414557")
                            //  if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "425353")
                            {
                                // attemp++;
                                //Thread.Sleep(400);

                                break;
                            }
                            if (payload == 0)
                            {
                                // attemp++;
                                //Thread.Sleep(400);

                                //     break;
                            }
                        }
                        if (rcvArray.Length == payload + 12)
                        //  if (rcvArray.Length == payload + 13)
                        {
                            serialPort1.Close();
                            dwnldsuccess = true;
                            // attemp = 0;
                             break;
                        }
                  // }
                //}
                //else
                //{
                //    MessageBox.Show("Corrupt Data!!!!!!!");
                //    attemp++;
                //}
            }
            catch (TimeoutException o)
            {
                //attemp++;
                serialPort1.Close();
                dwnldsuccess = false;
                //MessageBox.Show("Attemp" + attemp.ToString());

                  break;
            }
            catch (Exception o)
            {
                serialPort1.Close();
                dwnldsuccess = false;
                attemp++;
                //    MessageBox.Show(o.ToString());
                //  break;
            }
              }

            if (dwnldsuccess)
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //checksum = 0;
                //for (int i = 0; i < rcvArray.Length - 1; i++)
                //    checksum = Crc8(checksum, (byte)Convert.ToInt32((rcvArray[i]), 16));
                checksum = 0;
                int chksumdata = 0;
                for (int i = 0; i < rcvArray.Length - 1; i++)
                {
                    chksumdata = (int.Parse(rcvArray[i], NumberStyles.HexNumber));
                    //    checksum = Crc8(checksum, chksumdata);
                    checksum = checksum + (chksumdata);
                }
                checksum = ((byte)checksum) & 0xFF;
               // if (checksum != (byte)Convert.ToInt32(rcvArray[rcvArray.Length - 1], 16))
               // {
               //     attemp++;
               //     MessageBox.Show("CRC Mismatch!!!!!!!");
               // }
               // else
             //   {
                    //  attemp = 0;
                    int ln = MasterArray.Length;
                    Array.Resize(ref MasterArray, ln + rcvArray.Length - 13);
                    Array.Copy(rcvArray, 12, MasterArray, ln, rcvArray.Length - 13);
                    attemp = 0;
                    //    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[1], 16), 2);
                    // string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray[rcvArray.Length - 3], 16), 2);
                    //while (SupportedParaInBin.Length < 8)
                    //    SupportedParaInBin = "0" + SupportedParaInBin;

                    //if (SupportedParaInBin.Substring(7, 1) == "1")
                    //    DailyLsSupported = true;
                    //else
                    //    DailyLsSupported = false;

                    //if (SupportedParaInBin.Substring(6, 1) == "1")
                    //    LoadSurveySupported = true;
                    //else
                    //    LoadSurveySupported = false;
                    //if (SupportedParaInBin.Substring(5, 1) == "1")
                    //    TodSupported = true;
                    //else
                    //    TodSupported = false;
                    //if (SupportedParaInBin.Substring(4, 1) == "1")
                    //    PowerFailSupported = true;
                    //else
                    //    PowerFailSupported = false;
             //   }
            }

            if (dwnldsuccess && attemp == 0)
            {
                string o = Int32.Parse(rcvArray[3], NumberStyles.HexNumber).ToString();
                if (o.Length == 1)
                {
                    o = "0" + o;
                }
                string o1 = Int32.Parse(rcvArray[4], NumberStyles.HexNumber).ToString();
                if (o1.Length == 1)
                {
                    o1 = "0" + o1;
                }
                string o2 = Int32.Parse(rcvArray[5], NumberStyles.HexNumber).ToString();
                if (o2.Length == 1)
                {
                    o2 = "0" + o2;
                }
                string o3 = Int32.Parse(rcvArray[6], NumberStyles.HexNumber).ToString();
                if (o3.Length == 1)
                {
                    o3 = "0" + o3;
                }
                string serialno1 = rcvArray[3] + rcvArray[4] + rcvArray[5] + rcvArray[6];
                serialno = Int32.Parse(serialno1, NumberStyles.HexNumber).ToString();

                // serialno = o+o1 + o2 + o3;
                int LengthOFCoverOpenByte = serialno.Length;
                if (LengthOFCoverOpenByte < 6)
                {
                    //  if (LengthOFCoverOpenByte < 6)
                    // {
                    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                    for (int i1 = 1; i1 <= NoOfZeros; i1++)
                    {
                        serialno = "0" + serialno;
                    }
                }


                GeneralArray = new string[0];
                MasterArray = new string[] { "GNRL" };
                /////////////
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[3];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[4];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[5];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[6];
                ///////////////////////
                int ln = MasterArray.Length;
                Array.Resize(ref MasterArray, ln + rcvArray.Length - 12);
                Array.Copy(rcvArray, 11, MasterArray, 1, rcvArray.Length - 12);
                Array.Resize(ref MasterArray, MasterArray.Length + 1);
                MasterArray[MasterArray.Length - 1] = "GNRLEND";
                packet = Convert.ToInt32((rcvArray[11]), 16);
                ///////////////checkstatusbyte//////
                // MessageBox.Show("" + MasterArray.Length + "");
                //// string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 1], 16), 2);
                // string SupportedParaInBin1 = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);
                // MessageBox.Show("" + MasterArray[MasterArray.Length - 2] + "");
                // MessageBox.Show("" + SupportedParaInBin1 + "");

                if (MasterArray.Length >= 90)
                {
                    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 3], 16), 2);
                    // string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);


                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;

                    if (SupportedParaInBin.Substring(7, 1) == "1")
                        billingSupported = true;
                    // DailyLsSupported = true;
                    else
                        // DailyLsSupported = false;
                        billingSupported = false;

                    if (SupportedParaInBin.Substring(6, 1) == "1")
                        // LoadSurveySupported = true;
                        TodSupported = true;
                    else
                        // LoadSurveySupported = false;
                        TodSupported = false;
                    if (SupportedParaInBin.Substring(5, 1) == "1")
                        // TodSupported = true;
                        LoadSurveySupported = true;
                    else
                        // TodSupported = false;
                        LoadSurveySupported = false;
                    if (SupportedParaInBin.Substring(4, 1) == "1")
                        // PowerFailSupported = true;
                        DailyLsSupported = true;
                    else
                        // PowerFailSupported = false;
                        DailyLsSupported = false;
                    if (SupportedParaInBin.Substring(3, 1) == "1")
                        // PowerFailSupported = true;
                        // DailyLsSupported = true;
                        tamperSupported = true;
                    else
                        // PowerFailSupported = false;
                        // DailyLsSupported = false;
                        tamperSupported = false;
                }
                if (MasterArray.Length < 90)
                {
                    //string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);
                    string SupportedParaInBin = "1F";

                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;

                    if (SupportedParaInBin.Substring(7, 1) == "1")
                        billingSupported = true;
                    // DailyLsSupported = true;
                    else
                        // DailyLsSupported = false;
                        billingSupported = false;

                    if (SupportedParaInBin.Substring(6, 1) == "1")
                        // LoadSurveySupported = true;
                        TodSupported = true;
                    else
                        // LoadSurveySupported = false;
                        TodSupported = false;
                    if (SupportedParaInBin.Substring(5, 1) == "1")
                        // TodSupported = true;
                        LoadSurveySupported = true;
                    else
                        // TodSupported = false;
                        LoadSurveySupported = false;
                    if (SupportedParaInBin.Substring(4, 1) == "1")
                        // PowerFailSupported = true;
                        DailyLsSupported = true;
                    else
                        // PowerFailSupported = false;
                        DailyLsSupported = false;
                    if (SupportedParaInBin.Substring(3, 1) == "1")
                        // PowerFailSupported = true;
                        // DailyLsSupported = true;
                        tamperSupported = true;
                    else
                        // PowerFailSupported = false;
                        // DailyLsSupported = false;
                        tamperSupported = false;
                }
                ///check//

                //     DailyLsSupported = true;
                ////////////////////
                //   serialno = rcvArray[3] + rcvArray[4] + rcvArray[5] + rcvArray[6];

                //InstantArray[0] = (Convert.ToInt32(InstantArray[0], 16) + 40).ToString("X");

                //////////////remindd///////////////////////////


                ////////////////////////////////////////////////
            }
            if (attemp == 0)
                dwnldsuccess = true;
            else
                dwnldsuccess = false;


            return dwnldsuccess;
        }
        public bool GeneralData()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            //   Connect();


            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            Int32 packet;

            string[] g = new string[11] { "41", "45", "57", "FF", "FF", "FF", "FF", "01", "00", "CC", "00" };
            for (int i = 0; i < g.Length; i++)
            {
                //  checksum = Crc8(checksum, g[i]);
                byte chksumdata = (byte)(int.Parse(g[i], NumberStyles.HexNumber));
                checksum = Crc8(checksum, chksumdata);
                ch = checksum.ToString("X");
            }
            byte[] gncmd = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00, 0xCC, 0x00, checksum };

            string[] rcvArray = new string[0];

            int payload = 0;
            //if (!serialPort1.IsOpen)
            //    serialPort1.Open();
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardOutBuffer();

            //serialPort1.Write(gncmd, 0, gncmd.Length);
            tl.Start();
            string ip = "192.168.1.228";
            Int32 pt = Convert.ToInt32("8101");
            IPAddress ipad = IPAddress.Parse(ip);
            //    IPAddress ipad = IPAddress.Parse("192.168.1.171");////jabalpur//
            Int32 prt = pt;

            tc.Client.Send(gncmd);

            //    while (true)
            //   {
            try
            {
                tc.Client.ReceiveTimeout = 15000;
                int rcbyte;

                int hh = tc.Client.Receive(recivbuf);
                //   tc.Client.Receive(recivbuf);
                int hh1 = tc.Client.ReceiveBufferSize;
                //  serialPort1.ReadTimeout = 1000;
                // int portdata = serialPort1.ReadByte();
                // string data = int.Parse(portdata.ToString()).ToString("X");
                if (recivbuf.Length > 1 && int.Parse(recivbuf[0].ToString()).ToString("X") == "41")
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }
                        if (rcvArray.Length == 3 && data != "FF")
                        {
                            //  rcvArray = new string[0];
                            //   chckdata = "";
                            realdata = true;
                        }

                        if (realdata)
                        {
                            if (progressBar1.Value >= 90)
                                progressBar1.Value = 10;
                            progressBar1.Value = progressBar1.Value + 10;
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 6 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        {

                            realdata = true;
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);
                            //rcvArray[rcvArray.Length - 3] = "42";
                            //rcvArray[rcvArray.Length - 2] = "53";
                            //rcvArray[rcvArray.Length - 1] = "53";
                            rcvArray[rcvArray.Length - 3] = "41";
                            rcvArray[rcvArray.Length - 2] = "45";
                            rcvArray[rcvArray.Length - 1] = "57";

                        }
                        if (rcvArray.Length == 12)
                        {
                            payload = Convert.ToInt32((rcvArray[10]), 16);
                            if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "414557")
                            //  if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "425353")
                            {
                                // attemp++;
                                //Thread.Sleep(400);

                                break;
                            }
                            if (payload == 0)
                            {
                                // attemp++;
                                //Thread.Sleep(400);

                                //     break;
                            }
                        }
                        if (rcvArray.Length == payload + 12)
                        //  if (rcvArray.Length == payload + 13)
                        {
                            dwnldsuccess = true;
                            // attemp = 0;
                            //  break;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Corrupt Data!!!!!!!");
                    attemp++;
                }
            }
            catch (TimeoutException o)
            {
                //attemp++;

                dwnldsuccess = false;
                //MessageBox.Show("Attemp" + attemp.ToString());

                //   break;
            }
            catch (Exception o)
            {
                dwnldsuccess = false;
                attemp++;
                //    MessageBox.Show(o.ToString());
                //  break;
            }
            //   }

            if (dwnldsuccess)
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                checksum = 0;
                for (int i = 0; i < rcvArray.Length - 1; i++)
                    checksum = Crc8(checksum, (byte)Convert.ToInt32((rcvArray[i]), 16));
                if (checksum != (byte)Convert.ToInt32(rcvArray[rcvArray.Length - 1], 16))
                {
                    attemp++;
                    MessageBox.Show("CRC Mismatch!!!!!!!");
                }
                else
                {
                    //  attemp = 0;
                    int ln = MasterArray.Length;
                    Array.Resize(ref MasterArray, ln + rcvArray.Length - 13);
                    Array.Copy(rcvArray, 12, MasterArray, ln, rcvArray.Length - 13);
                    attemp = 0;
                    //    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[1], 16), 2);
                    // string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray[rcvArray.Length - 3], 16), 2);
                    //while (SupportedParaInBin.Length < 8)
                    //    SupportedParaInBin = "0" + SupportedParaInBin;

                    //if (SupportedParaInBin.Substring(7, 1) == "1")
                    //    DailyLsSupported = true;
                    //else
                    //    DailyLsSupported = false;

                    //if (SupportedParaInBin.Substring(6, 1) == "1")
                    //    LoadSurveySupported = true;
                    //else
                    //    LoadSurveySupported = false;
                    //if (SupportedParaInBin.Substring(5, 1) == "1")
                    //    TodSupported = true;
                    //else
                    //    TodSupported = false;
                    //if (SupportedParaInBin.Substring(4, 1) == "1")
                    //    PowerFailSupported = true;
                    //else
                    //    PowerFailSupported = false;
                }
            }

            if (dwnldsuccess && attemp == 0)
            {
                string o = Int32.Parse(rcvArray[3], NumberStyles.HexNumber).ToString();
                if (o.Length == 1)
                {
                    o = "0" + o;
                }
                string o1 = Int32.Parse(rcvArray[4], NumberStyles.HexNumber).ToString();
                if (o1.Length == 1)
                {
                    o1 = "0" + o1;
                }
                string o2 = Int32.Parse(rcvArray[5], NumberStyles.HexNumber).ToString();
                if (o2.Length == 1)
                {
                    o2 = "0" + o2;
                }
                string o3 = Int32.Parse(rcvArray[6], NumberStyles.HexNumber).ToString();
                if (o3.Length == 1)
                {
                    o3 = "0" + o3;
                }
                string serialno1 = rcvArray[3] + rcvArray[4] + rcvArray[5] + rcvArray[6];
                serialno = Int32.Parse(serialno1, NumberStyles.HexNumber).ToString();

                // serialno = o+o1 + o2 + o3;
                int LengthOFCoverOpenByte = serialno.Length;
                if (LengthOFCoverOpenByte < 6)
                {
                    //  if (LengthOFCoverOpenByte < 6)
                    // {
                    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                    for (int i1 = 1; i1 <= NoOfZeros; i1++)
                    {
                        serialno = "0" + serialno;
                    }
                }


                GeneralArray = new string[0];
                MasterArray = new string[] { "GNRL" };
                /////////////
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[3];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[4];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[5];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[6];
                ///////////////////////
                int ln = MasterArray.Length;
                Array.Resize(ref MasterArray, ln + rcvArray.Length - 12);
                Array.Copy(rcvArray, 11, MasterArray, 1, rcvArray.Length - 12);
                Array.Resize(ref MasterArray, MasterArray.Length + 1);
                MasterArray[MasterArray.Length - 1] = "GNRLEND";
                packet = Convert.ToInt32((rcvArray[11]), 16);
                ///////////////checkstatusbyte//////
                // MessageBox.Show("" + MasterArray.Length + "");
                //// string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 1], 16), 2);
                // string SupportedParaInBin1 = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);
                // MessageBox.Show("" + MasterArray[MasterArray.Length - 2] + "");
                // MessageBox.Show("" + SupportedParaInBin1 + "");

                if (MasterArray.Length >= 90)
                {
                    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 3], 16), 2);
                    // string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);


                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;

                    if (SupportedParaInBin.Substring(7, 1) == "1")
                        billingSupported = true;
                    // DailyLsSupported = true;
                    else
                        // DailyLsSupported = false;
                        billingSupported = false;

                    if (SupportedParaInBin.Substring(6, 1) == "1")
                        // LoadSurveySupported = true;
                        TodSupported = true;
                    else
                        // LoadSurveySupported = false;
                        TodSupported = false;
                    if (SupportedParaInBin.Substring(5, 1) == "1")
                        // TodSupported = true;
                        LoadSurveySupported = true;
                    else
                        // TodSupported = false;
                        LoadSurveySupported = false;
                    if (SupportedParaInBin.Substring(4, 1) == "1")
                        // PowerFailSupported = true;
                        DailyLsSupported = true;
                    else
                        // PowerFailSupported = false;
                        DailyLsSupported = false;
                    if (SupportedParaInBin.Substring(3, 1) == "1")
                        // PowerFailSupported = true;
                        // DailyLsSupported = true;
                        tamperSupported = true;
                    else
                        // PowerFailSupported = false;
                        // DailyLsSupported = false;
                        tamperSupported = false;
                }
                if (MasterArray.Length < 90)
                {
                    //string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);
                    string SupportedParaInBin = "1F";

                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;

                    if (SupportedParaInBin.Substring(7, 1) == "1")
                        billingSupported = true;
                    // DailyLsSupported = true;
                    else
                        // DailyLsSupported = false;
                        billingSupported = false;

                    if (SupportedParaInBin.Substring(6, 1) == "1")
                        // LoadSurveySupported = true;
                        TodSupported = true;
                    else
                        // LoadSurveySupported = false;
                        TodSupported = false;
                    if (SupportedParaInBin.Substring(5, 1) == "1")
                        // TodSupported = true;
                        LoadSurveySupported = true;
                    else
                        // TodSupported = false;
                        LoadSurveySupported = false;
                    if (SupportedParaInBin.Substring(4, 1) == "1")
                        // PowerFailSupported = true;
                        DailyLsSupported = true;
                    else
                        // PowerFailSupported = false;
                        DailyLsSupported = false;
                    if (SupportedParaInBin.Substring(3, 1) == "1")
                        // PowerFailSupported = true;
                        // DailyLsSupported = true;
                        tamperSupported = true;
                    else
                        // PowerFailSupported = false;
                        // DailyLsSupported = false;
                        tamperSupported = false;
                }
                ///check//

                //     DailyLsSupported = true;
                ////////////////////
                //   serialno = rcvArray[3] + rcvArray[4] + rcvArray[5] + rcvArray[6];

                //InstantArray[0] = (Convert.ToInt32(InstantArray[0], 16) + 40).ToString("X");

                //////////////remindd///////////////////////////


                ////////////////////////////////////////////////
            }
            if (attemp == 0)
                dwnldsuccess = true;
            else
                dwnldsuccess = false;


            return dwnldsuccess;
        }
        public bool newGeneralData()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            //   Connect();
        

            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
          //  byte checksum = 0;
            string ch;
            Int32 packet;

            string[] g = new string[11] { "41", "45", "57", "FF", "FF", "FF", "FF", "01", "00", "CC", "00" };
            int checksum = 0;
          //  string chckdata = "";
            byte chsum = 0;
            //string ch;
            for (int i = 0; i < g.Length; i++)
            {
                int chksumdata = (int.Parse(g[i], NumberStyles.HexNumber));

                checksum = checksum + (chksumdata);
            }
            checksum = ((byte)checksum) & 0xFF;
            chsum = (byte)checksum;
            byte[] gncmd = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00, 0xCC, 0x00, (byte)checksum };

            string[] rcvArray = new string[0];

            int payload = 0;
            //if (!serialPort1.IsOpen)
            //    serialPort1.Open();
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardOutBuffer();

            //serialPort1.Write(gncmd, 0, gncmd.Length);
            tl.Start();
            string ip ="192.168.1.228";
            Int32 pt = Convert.ToInt32("8101");
            IPAddress ipad = IPAddress.Parse(ip);
            //    IPAddress ipad = IPAddress.Parse("192.168.1.171");////jabalpur//
            Int32 prt = pt;

            tc.Client.Send(gncmd);
           
            //    while (true)
            //   {
            try
            {
                tc.Client.ReceiveTimeout = 15000;
                int rcbyte;


                int hh = tc.Client.Receive(recivbuf);
                //   tc.Client.Receive(recivbuf);
                int hh1 = tc.Client.ReceiveBufferSize;
                //  serialPort1.ReadTimeout = 1000;
                // int portdata = serialPort1.ReadByte();
                // string data = int.Parse(portdata.ToString()).ToString("X");
                if (recivbuf.Length > 1 && int.Parse(recivbuf[0].ToString()).ToString("X") == "41")
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }
                        if (rcvArray.Length == 3 && data != "FF")
                        {
                            //  rcvArray = new string[0];
                            //   chckdata = "";
                            realdata = true;
                        }

                        if (realdata)
                        {
                            if (progressBar1.Value >= 90)
                                progressBar1.Value = 10;
                            progressBar1.Value = progressBar1.Value + 10;
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 6 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        {

                            realdata = true;
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);
                            //rcvArray[rcvArray.Length - 3] = "42";
                            //rcvArray[rcvArray.Length - 2] = "53";
                            //rcvArray[rcvArray.Length - 1] = "53";
                            rcvArray[rcvArray.Length - 3] = "41";
                            rcvArray[rcvArray.Length - 2] = "45";
                            rcvArray[rcvArray.Length - 1] = "57";

                        }
                        if (rcvArray.Length == 12)
                        {
                            payload = Convert.ToInt32((rcvArray[10]), 16);
                            if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "414557")
                            //  if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "425353")
                            {
                                // attemp++;
                                //Thread.Sleep(400);
                                
                                break;
                            }
                            if (payload == 0)
                            {
                                // attemp++;
                                //Thread.Sleep(400);
                              
                                //     break;
                            }
                        }
                        if (rcvArray.Length == payload + 12)
                        //  if (rcvArray.Length == payload + 13)
                        {
                            dwnldsuccess = true;
                            // attemp = 0;
                            //  break;
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Corrupt Data!!!!!!!");
                    attemp++;
                }
            }
            catch (TimeoutException o)
            {
                //attemp++;

                dwnldsuccess = false;
                //MessageBox.Show("Attemp" + attemp.ToString());
               
                //   break;
            }
            catch (Exception o)
            {
                dwnldsuccess = false;
                attemp++;
                //    MessageBox.Show(o.ToString());
                //  break;
            }
            //   }

            if (dwnldsuccess)
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //checksum = 0;
                //for (int i = 0; i < rcvArray.Length - 1; i++)
                //    checksum = Crc8(checksum, (byte)Convert.ToInt32((rcvArray[i]), 16));
                checksum = 0;
                int chksumdata = 0;
                for (int i = 0; i < rcvArray.Length - 1; i++)
                {
                    chksumdata = (int.Parse(rcvArray[i], NumberStyles.HexNumber));
                    //    checksum = Crc8(checksum, chksumdata);
                    checksum = checksum + (chksumdata);
                }
                checksum = ((byte)checksum) & 0xFF;
                if (checksum != (byte)Convert.ToInt32(rcvArray[rcvArray.Length - 1], 16))
                {
                    attemp++;
                    MessageBox.Show("CRC Mismatch!!!!!!!");
                }
                else
                {
                    //  attemp = 0;
                    int ln = MasterArray.Length;
                    Array.Resize(ref MasterArray, ln + rcvArray.Length - 13);
                    Array.Copy(rcvArray, 12, MasterArray, ln, rcvArray.Length - 13);
                    attemp = 0;
                    //    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[1], 16), 2);
                    // string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray[rcvArray.Length - 3], 16), 2);
                    //while (SupportedParaInBin.Length < 8)
                    //    SupportedParaInBin = "0" + SupportedParaInBin;

                    //if (SupportedParaInBin.Substring(7, 1) == "1")
                    //    DailyLsSupported = true;
                    //else
                    //    DailyLsSupported = false;

                    //if (SupportedParaInBin.Substring(6, 1) == "1")
                    //    LoadSurveySupported = true;
                    //else
                    //    LoadSurveySupported = false;
                    //if (SupportedParaInBin.Substring(5, 1) == "1")
                    //    TodSupported = true;
                    //else
                    //    TodSupported = false;
                    //if (SupportedParaInBin.Substring(4, 1) == "1")
                    //    PowerFailSupported = true;
                    //else
                    //    PowerFailSupported = false;
                }
            }

            if (dwnldsuccess && attemp == 0)
            {
                string o = Int32.Parse(rcvArray[3], NumberStyles.HexNumber).ToString();
                if (o.Length == 1)
                {
                    o = "0" + o;
                }
                string o1 = Int32.Parse(rcvArray[4], NumberStyles.HexNumber).ToString();
                if (o1.Length == 1)
                {
                    o1 = "0" + o1;
                }
                string o2 = Int32.Parse(rcvArray[5], NumberStyles.HexNumber).ToString();
                if (o2.Length == 1)
                {
                    o2 = "0" + o2;
                }
                string o3 = Int32.Parse(rcvArray[6], NumberStyles.HexNumber).ToString();
                if (o3.Length == 1)
                {
                    o3 = "0" + o3;
                }
                string serialno1 = rcvArray[3] + rcvArray[4] + rcvArray[5] + rcvArray[6];
                serialno = Int32.Parse(serialno1, NumberStyles.HexNumber).ToString();

                // serialno = o+o1 + o2 + o3;
                int LengthOFCoverOpenByte = serialno.Length;
                if (LengthOFCoverOpenByte < 6)
                {
                    //  if (LengthOFCoverOpenByte < 6)
                    // {
                    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                    for (int i1 = 1; i1 <= NoOfZeros; i1++)
                    {
                        serialno = "0" + serialno;
                    }
                }


                GeneralArray = new string[0];
                MasterArray = new string[] { "GNRL" };
                /////////////
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[3];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[4];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[5];
                //Array.Resize(ref MasterArray, MasterArray.Length + 1);
                //MasterArray[MasterArray.Length - 1] = rcvArray[6];
                ///////////////////////
                int ln = MasterArray.Length;
                Array.Resize(ref MasterArray, ln + rcvArray.Length - 12);
                Array.Copy(rcvArray, 11, MasterArray, 1, rcvArray.Length - 12);
                Array.Resize(ref MasterArray, MasterArray.Length + 1);
                MasterArray[MasterArray.Length - 1] = "GNRLEND";
                packet = Convert.ToInt32((rcvArray[11]), 16);
                ///////////////checkstatusbyte//////
                // MessageBox.Show("" + MasterArray.Length + "");
                //// string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 1], 16), 2);
                // string SupportedParaInBin1 = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);
                // MessageBox.Show("" + MasterArray[MasterArray.Length - 2] + "");
                // MessageBox.Show("" + SupportedParaInBin1 + "");

                if (MasterArray.Length >= 90)
                {
                    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 3], 16), 2);
                    // string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);


                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;

                    if (SupportedParaInBin.Substring(7, 1) == "1")
                        billingSupported = true;
                    // DailyLsSupported = true;
                    else
                        // DailyLsSupported = false;
                        billingSupported = false;

                    if (SupportedParaInBin.Substring(6, 1) == "1")
                        // LoadSurveySupported = true;
                        TodSupported = true;
                    else
                        // LoadSurveySupported = false;
                        TodSupported = false;
                    if (SupportedParaInBin.Substring(5, 1) == "1")
                        // TodSupported = true;
                        LoadSurveySupported = true;
                    else
                        // TodSupported = false;
                        LoadSurveySupported = false;
                    if (SupportedParaInBin.Substring(4, 1) == "1")
                        // PowerFailSupported = true;
                        DailyLsSupported = true;
                    else
                        // PowerFailSupported = false;
                        DailyLsSupported = false;
                    if (SupportedParaInBin.Substring(3, 1) == "1")
                        // PowerFailSupported = true;
                        // DailyLsSupported = true;
                        tamperSupported = true;
                    else
                        // PowerFailSupported = false;
                        // DailyLsSupported = false;
                        tamperSupported = false;
                }
                if (MasterArray.Length < 90)
                {
                    //string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[MasterArray.Length - 2], 16), 2);
                    string SupportedParaInBin = "1F";

                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;

                    if (SupportedParaInBin.Substring(7, 1) == "1")
                        billingSupported = true;
                    // DailyLsSupported = true;
                    else
                        // DailyLsSupported = false;
                        billingSupported = false;

                    if (SupportedParaInBin.Substring(6, 1) == "1")
                        // LoadSurveySupported = true;
                        TodSupported = true;
                    else
                        // LoadSurveySupported = false;
                        TodSupported = false;
                    if (SupportedParaInBin.Substring(5, 1) == "1")
                        // TodSupported = true;
                        LoadSurveySupported = true;
                    else
                        // TodSupported = false;
                        LoadSurveySupported = false;
                    if (SupportedParaInBin.Substring(4, 1) == "1")
                        // PowerFailSupported = true;
                        DailyLsSupported = true;
                    else
                        // PowerFailSupported = false;
                        DailyLsSupported = false;
                    if (SupportedParaInBin.Substring(3, 1) == "1")
                        // PowerFailSupported = true;
                        // DailyLsSupported = true;
                        tamperSupported = true;
                    else
                        // PowerFailSupported = false;
                        // DailyLsSupported = false;
                        tamperSupported = false;
                }
                ///check//

                //     DailyLsSupported = true;
                ////////////////////
                //   serialno = rcvArray[3] + rcvArray[4] + rcvArray[5] + rcvArray[6];

                //InstantArray[0] = (Convert.ToInt32(InstantArray[0], 16) + 40).ToString("X");

                //////////////remindd///////////////////////////


                ////////////////////////////////////////////////
            }
            if (attemp == 0)
                dwnldsuccess = true;
            else
                dwnldsuccess = false;
           

            return dwnldsuccess;
        }
        private void DisplayText(object sender, EventArgs e)
        {
            if (newline)
              //  richTextBox1.AppendText(Environment.NewLine);
          //  richTextBox1.AppendText(StrInTextBox);
            textBox2.AppendText(Environment.NewLine);
            textBox2.AppendText(StrInTextBox);



        }
        string cmdch;
        string asspas;
        string bytetype;
        //  string soadd1;
        //  string cliadd1;
        bool newline, block;
        string StrInTextBox = "";
        string classid;
        string[] att1 = new string[0];
        string class1;
        string ver;
        string att;
        string obs;
        string[] MasterArray = new string[0];
        Int32 desadd = 1;
        Int32 soradd = 1;
        Int32 noofobisis;
        //  byte  typepkt;
        byte types;
        int EnergyScalar = 0, MdScalar = 0, PowerScalar = 0, HrEnergyScalar = 0, InsVoltScalar = 0, InsCurrScalar = 0, InsPfScalar = 0, TamVoltScalar = 0, TamCurrentScalar = 0, TamPfScalar = 0, LsVoltScalar = 0, LsCurrScalar = 0, LsEnergyScalar = 0;
        bool indxdata;
        //bool DailyLsSupported = false, LoadSurveySupported = false,  tamperSupported = false, billingSupported = false,TodSupported = false, PowerFailSupported = false;
        bool DailyLsSupported, LoadSurveySupported, tamperSupported, billingSupported, TodSupported, PowerFailSupported;
        string DailyLsParaSupported = "0", LsParaSupported = "0", LsIp = "0";
        string[] InstantArray = new string[0];
        string[] BillingArray = new string[0];
        string[] TodArray = new string[0];
        string[] TamperArray = new string[0];
        string[] DlpArray = new string[0];
        string[] LdsyArray = new string[0];
        string[] ItArray = new string[0];
        string[] billchangearray = new string[0];
        string[] rtcchangearray = new string[0];
        string[] todchangearray = new string[0];
        string[] mdrstchangearray = new string[0];
        string[] mdchangearray = new string[0];
        float tempvoltage;
        float tempcurrent;
        string RTC1 = "0000000000", mdupdatertc = "0000000000", kvmdupdatertc = "0000000000", RTCChangeupdate = "0000000000", TodRTCChange1 = "0000000000", MDRTCChange1 = "0000000000", BillDateChange2 = "0000000000", MdTimeChange2 = "0000000000";
        string cvopenrtc = "0000000000";
        string RTCcover;
        string mdupdatertdate;
        string mdupdatertmonth;
        string mdupdatertyear;
        string mdupdatertccheck1;
        string mdupdatertccheck;
        string r;
        int PCDownloadingYear, PCDownloadingMonth, PCDownloadingYear1;
        int NoOfTod;
        string pfwithsign;
        int cmind;
        string[] GeneralArray = new string[0];
        string KWHValueToUpdate, KWMDValueToUpdate, MDvalueWithDateAndTime;
        string kwmdrtc = "000000000000";
        Int32 lastmonth;
        Int32 lastyear;
        string r12;
        bool rtcmdcheck;
        string kwhforpf;
        bool connectt;
        public void ListenDataJBl()
        {
           
            //string ipad = "192.168.1.171";
        
           // string ip = "192.168.1.228";
            string ip = v1;
           // Int32 pt = Convert.ToInt32("8101");
            Int32 pt = Convert.ToInt32(v2);
            IPAddress ipad = IPAddress.Parse(ip);
            //    IPAddress ipad = IPAddress.Parse("192.168.1.171");////jabalpur//
            Int32 prt = pt;
            //   Int32 prt = 20003;///jabalpur//
            newline = true;
            StrInTextBox = "The server is running at port " + pt + "...";
            this.Invoke(new EventHandler(DisplayText));
            newline = true;
            StrInTextBox = "";
            StrInTextBox = "The local End point is  :" +
                                 ipad;

            this.Invoke(new EventHandler(DisplayText));
            StrInTextBox = "";
            tl = new TcpListener(ipad, prt);
            tl.Server.ReceiveTimeout = 5000;

            tl.Start();

            tc = tl.AcceptTcpClient();

            NetworkStream ns = tc.GetStream();
            StreamReader sr = new StreamReader(ns);
            StrInTextBox = "";
            newline = true;
            StrInTextBox = "The server is Connected...";
            this.Invoke(new EventHandler(DisplayText));
            StrInTextBox = "";
           
            if (tc.Connected == true)
            {
                try
                {
                    tc.Client.ReceiveTimeout = 5000;
                    int rcbyte;


                    int hh = tc.Client.Receive(recivbuf);

                    recivbuf = new byte[0];
                    connectt = true;

                }
                catch (Exception o)
                {
                }
               
                // sendd();
            }
           
        }
        public void newextract()
        {
            int j = 1;
            dataGridView1.Columns.Clear();
            dataGridView2.Columns.Clear();
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string RTC = MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
            ///////////////////////////////////////////////////////


            UInt32 rtc = (Convert.ToUInt32(RTC, 16));

            RTC1 = MRrtc11(rtc, RTC1);

            if (RTC1.Substring(6, 2) == "00")
            {
                RTC1 = "--/--/-- --:--";
            }


            /////////////////

            //   RTC1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00");
            if (RTC1 == "00/00/00 00:00")
                RTC1 = "--/--/-- --:--";
            //      string MeterSrNo = Convert.ToInt64(GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++], 16).ToString();
            // string covercheck = MasterArray[j++];
            string cRTC1 = "0000000000";
            //string CovOpen = MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
            //UInt32 cvrtc = (Convert.ToUInt32(CovOpen, 16));

            //cRTC1 = MRrtc11(cvrtc, cRTC1);

            //if (cRTC1.Substring(6, 2) == "00")
            //{
            //    cRTC1 = "--/--/-- --:--";
            //}

            //if (cRTC1 == "00/00/00 00:00")
            //    cRTC1 = "--/--/-- --:--";
            string Version = "";
            //  string Version = Convert.ToInt64(MasterArray[j++] + MasterArray[j++], 16).ToString();

            //  Version = "3.00";

            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string MdIp = "30";
            string LsIp = "30";
            string MeterRating = "";
            //string MdIp = Convert.ToInt32(MasterArray[j++], 16).ToString();
            //LsIp = Convert.ToInt32(MasterArray[j++], 16).ToString();
            //string MeterRating1 = MasterArray[j++];
            //string MeterRating11 = MeterRating1.TrimStart('0');
            //string MeterRating2 = MasterArray[j++];
            //string MeterRating = MeterRating11 + "-" + MeterRating2 + " A";
           // Int32 meterconstant1 = Int32.Parse(MasterArray[j++] + MasterArray[j++], NumberStyles.HexNumber);

            //  string MeterConstant = meterconstant1.ToString() + " Imp/kWh ";
            string MeterConstant = "1600 Imp/kWh";
          //  int MfgMonth = Convert.ToInt32(MasterArray[j++], 16);
            string Mfg = "Sep 2019";
            //if (MfgMonth >= 1 && MfgMonth <= 12)
            //{
            //    string MfgYear = Convert.ToInt32(MasterArray[j++], 16).ToString("00");

            //    string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
            //    Mfg = MFGMonthValToUpdate + " 20" + MfgYear;
            //}
            //else
            //{
            //    j++;
            //    string MFGMonthValToUpdate = "Jan";
            //    string MfgYear = "17";
            //    Mfg = MFGMonthValToUpdate + " 20" + MfgYear;
            //}
            //  string Mfg = "";
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string VoltageByte1R = MasterArray[j++];
            string VoltageByte2R = MasterArray[j++];
            string VoltageByteR = VoltageByte1R + VoltageByte2R;
            float VoltageByteValueInDecR = Int32.Parse(VoltageByteR, NumberStyles.HexNumber);
            float VoltageValueToUpdate1R = VoltageByteValueInDecR / 100;
            string VoltageValueToUpdateR = VoltageValueToUpdate1R.ToString("0.00");
            ////
            string VoltageByte1Y = MasterArray[j++];
            string VoltageByte2Y = MasterArray[j++];
            string VoltageByteY = VoltageByte1Y + VoltageByte2Y;
            float VoltageByteValueInDecY = Int32.Parse(VoltageByteY, NumberStyles.HexNumber);
            float VoltageValueToUpdate1Y = VoltageByteValueInDecY / 100;
            string VoltageValueToUpdateY = VoltageValueToUpdate1Y.ToString("0.00");
            //
            string VoltageByte1B = MasterArray[j++];
            string VoltageByte2B = MasterArray[j++];
            string VoltageByteB = VoltageByte1B + VoltageByte2B;
            float VoltageByteValueInDecB = Int32.Parse(VoltageByteB, NumberStyles.HexNumber);
            float VoltageValueToUpdate1B = VoltageByteValueInDecB / 100;
            string VoltageValueToUpdateB = VoltageValueToUpdate1B.ToString("0.00");
            ///
            string PhaseCurrentR = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");
            string PhaseCurrentY = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");
            string PhaseCurrentB = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");
            tempvoltage = VoltageValueToUpdate1R;
            Thread.Sleep(200);
            //string PhaseCurrent = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");
            string NeuCurrent = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");
            //pf
            float PowerByteValueInDecR = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);

            float PowerfPFValueToUpdateR = PowerByteValueInDecR / 10;
            if (PowerfPFValueToUpdateR > 1)
                PowerfPFValueToUpdateR = (float)0;
            string PowerPFValueToUpdateR = PowerfPFValueToUpdateR.ToString("0.00");

            float temppfR = float.Parse(PowerPFValueToUpdateR);
            //if (sKWValueToUpdate == "0.00")
            //{
            //    PFValueToUpdate = "-.--";

            //}
            //
            float PowerPFByteValueInDecY = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);

            float PowerfPFValueToUpdateY = PowerPFByteValueInDecY / 10;
            if (PowerfPFValueToUpdateY > 1)
                PowerfPFValueToUpdateY = (float)0;
            string PowerPFValueToUpdateY = PowerfPFValueToUpdateY.ToString("0.00");

            float temppfY = float.Parse(PowerPFValueToUpdateY);
            ///
            float PowerPFByteValueInDecB = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);

            float PowerfPFValueToUpdateB = PowerPFByteValueInDecB / 10;
            if (PowerfPFValueToUpdateB > 1)
                PowerfPFValueToUpdateB = (float)0;
            string PowerPFValueToUpdateB = PowerfPFValueToUpdateB.ToString("0.00");

            float temppfB = float.Parse(PowerPFValueToUpdateB);
            ///Reactive power R Lead//
            float KWValueInDecRRL = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KWValueToUpdateRRL = KWValueInDecRRL / 10;
            string sKWValueToUpdateRRL = KWValueToUpdateRRL.ToString("0.00");
            ///Reactive power Y Lead
            float KWValueInDecRYL = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KWValueToUpdateRYL = KWValueInDecRYL / 10;
            string sKWValueToUpdateRYL = KWValueToUpdateRYL.ToString("0.00");
            ///Reactive power B Lead
            float KWValueInDecRBL = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KWValueToUpdateRBL = KWValueInDecRBL / 10;
            string sKWValueToUpdateRBL = KWValueToUpdateRBL.ToString("0.00");
            ///
            float KWValueInDecRRLag = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KWValueToUpdateRRLag = KWValueInDecRRLag / 10;
            string sKWValueToUpdateRRLag = KWValueToUpdateRRLag.ToString("0.00");
            ///Reactive power Y Lag
            float KWValueInDecRYLag = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KWValueToUpdateRYLag = KWValueInDecRYLag / 10;
            string sKWValueToUpdateRYLag = KWValueToUpdateRYLag.ToString("0.00");
            ///Reactive power B Lag
            float KWValueInDecRBLag = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KWValueToUpdateRBLag = KWValueInDecRBLag / 10;
            string sKWValueToUpdateRBLag = KWValueToUpdateRBLag.ToString("0.00");
            /// kwh/kvah
            float KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KWHValueToUpdate = KWHValueInDec / 100;
            string sKWHValueToUpdate = KWHValueToUpdate.ToString("0.0000");
            float KVAHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KVAHValueToUpdate = KVAHValueInDec / 100;
            string sKVAHValueToUpdate = KVAHValueToUpdate.ToString("0.0000");
            ///

            float KVAHValueInDecLead = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KVAHValueToUpdateLead = KVAHValueInDecLead / 100;
            string sKVAHValueToUpdateLead = KVAHValueToUpdateLead.ToString("0.0000");
            float KVAHValueInDecLag = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            float KVAHValueToUpdateLag = KVAHValueInDecLag / 100;
            string sKVAHValueToUpdateLag = KVAHValueToUpdateLag.ToString("0.0000");
            ///PF instant

            float PFByteValueInDecINSTR = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);

            float fPFValueToUpdateINSTR = PFByteValueInDecINSTR / 1000;
            if (fPFValueToUpdateINSTR > 1)
                fPFValueToUpdateINSTR = (float)0;
            string PFValueToUpdateINSTR = fPFValueToUpdateINSTR.ToString("0.00");

            float temppfINSTR = float.Parse(PFValueToUpdateINSTR);
            /// PF INSTANT Y
            float PFByteValueInDecINSTY = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);

            float fPFValueToUpdateINSTY = PFByteValueInDecINSTY / 1000;
            if (fPFValueToUpdateINSTY > 1)
                fPFValueToUpdateINSTY = (float)0;
            string PFValueToUpdateINSTY = fPFValueToUpdateINSTY.ToString("0.00");

            float temppfINSTY = float.Parse(PFValueToUpdateINSTY);
            //
            float PFByteValueInDecINSTB = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);

            float fPFValueToUpdateINSTB = PFByteValueInDecINSTB / 1000;
            if (fPFValueToUpdateINSTB > 1)
                fPFValueToUpdateINSTB = (float)0;
            string PFValueToUpdateINSTB = fPFValueToUpdateINSTB.ToString("0.00");

            float temppfINSTb = float.Parse(PFValueToUpdateINSTB);
            ///
            //float KWValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float KWValueToUpdate = KWValueInDec / 10;
            //string sKWValueToUpdate = KWValueToUpdate.ToString("0.00");
            //float KVAValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float KVAValueToUpdate = KVAValueInDec / 10;
            //string sKVAValueToUpdate = KVAValueToUpdate.ToString("0.00");

            //float PFByteValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);

            //float fPFValueToUpdate = PFByteValueInDec / 1000;
            //if (fPFValueToUpdate > 1)
            //    fPFValueToUpdate = (float)0;
            //string PFValueToUpdate = fPFValueToUpdate.ToString("0.00");

            //float temppf = float.Parse(PFValueToUpdate);
            //if (sKWValueToUpdate == "0.00")
            //{
            //    PFValueToUpdate = "-.--";

            //}
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            //  string f = GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++];
            //float KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float KWHValueToUpdate = KWHValueInDec / 10000;
            //string sKWHValueToUpdate = KWHValueToUpdate.ToString("0.0000");
            //float KVAHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float KVAHValueToUpdate = KVAHValueInDec / 10000;
            //string sKVAHValueToUpdate = KVAHValueToUpdate.ToString("0.0000");
            //float MDValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float MDValueToUpdate = MDValueInDec / 1000;
            //string sMDValueToUpdate = MDValueToUpdate.ToString("0.0000");
            //string mdrtc = MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
            //rtcmdcheck = false;
            //UInt32 mdrtc1 = (Convert.ToUInt32(mdrtc, 16)) * 60;
            //mdupdatertc = rtc11(mdrtc1, mdupdatertc);

            //if (mdrtc1 == 0)
            //{
            //    mdupdatertc = "00/00/00 00:00";

            //}
            //if (mdrtc1 != 0)
            //{
            //    int ll = mdupdatertc.Length;
            //    mdupdatertdate = mdupdatertc.Substring(0, 2);
            //    mdupdatertmonth = mdupdatertc.Substring(3, 2);
            //    mdupdatertyear = mdupdatertc.Substring(6, 2);
            //    mdupdatertccheck = mdupdatertc.Substring(11, 5);
            //    if (mdupdatertccheck == "00:00")
            //    {
            //        Int32 t = Int32.Parse(mdupdatertdate);
            //        if (t == 1)
            //        {
            //            if ((rtcmdcheck == false) && (mdupdatertmonth == "01" || mdupdatertmonth == "02" || mdupdatertmonth == "04" || mdupdatertmonth == "06" || mdupdatertmonth == "08" || mdupdatertmonth == "09" || mdupdatertmonth == "11"))
            //            {
            //                rtcmdcheck = true;

            //                t = 31;
            //                lastmonth = Int32.Parse(mdupdatertmonth);
            //                if (lastmonth == 1)
            //                {
            //                    lastmonth = 12;
            //                }
            //                else
            //                {
            //                    lastmonth = lastmonth - 1;
            //                }
            //                mdupdatertmonth = lastmonth.ToString();
            //                if (mdupdatertmonth.Length == 1)
            //                {
            //                    mdupdatertmonth = "0" + mdupdatertmonth;
            //                }

            //            }
            //            if ((rtcmdcheck == false) && (mdupdatertmonth == "05" || mdupdatertmonth == "07" || mdupdatertmonth == "10" || mdupdatertmonth == "12"))
            //            {
            //                rtcmdcheck = true;

            //                t = 30;
            //                lastmonth = Int32.Parse(mdupdatertmonth);
            //                lastmonth = lastmonth - 1;
            //                mdupdatertmonth = lastmonth.ToString();
            //                if (mdupdatertmonth.Length == 1)
            //                {
            //                    mdupdatertmonth = "0" + mdupdatertmonth;
            //                }
            //            }
            //            if ((rtcmdcheck == false) && (mdupdatertmonth == "03"))
            //            {
            //                t = 29;
            //                lastmonth = Int32.Parse(mdupdatertmonth);
            //                lastmonth = lastmonth - 1;
            //                mdupdatertmonth = lastmonth.ToString();
            //                if (mdupdatertmonth.Length == 1)
            //                {
            //                    mdupdatertmonth = "0" + mdupdatertmonth;
            //                }
            //            }



            //        }
            //        else
            //        {
            //            t = t - 1;
            //        }
            //        r12 = t.ToString();
            //        if (r12.Length == 1)
            //        {
            //            r12 = "0" + r12;
            //        }

            //        mdupdatertccheck1 = "24:00";
            //        mdupdatertc = r12 + "/" + mdupdatertmonth + "/" + mdupdatertyear + "   " + mdupdatertccheck1;

            //    }
            //    else
            //    {


            //    }

            //}
            //else
            //{

            //}
            Thread.Sleep(200);
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            //float KVMDValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float KVMDValueToUpdate = KVMDValueInDec / 1000;
            //string sKVMDValueToUpdate = KVMDValueToUpdate.ToString("0.0000");
            //string KVMDRTC = MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
            //UInt32 KVMDRTC1 = Convert.ToUInt32(KVMDRTC, 16);
            //kvmdupdatertc = rtc11(KVMDRTC1, kvmdupdatertc);
            //if (KVMDRTC1 == 0)
            //{
            //    kvmdupdatertc = "00/00/00 00:00";
            //}
            // NoOfTod = Convert.ToInt32(MasterArray[j++], 16);

            // int BillingDate = Convert.ToInt32(MasterArray[j++], 16);

            //string HighresPOH = MasterArray[j++] + MasterArray[j++];
            //float DayloadPOHValueInDec = Int32.Parse(HighresPOH, NumberStyles.HexNumber);
            //int Hour = (int)DayloadPOHValueInDec / 60;
            //int min1 = (int)DayloadPOHValueInDec % 60;
            //string poh = Hour.ToString("00") + ":" + min1.ToString("00");//HghResPOH
            //if (poh == "0:00")
            //    poh = "00:00";
            // int TamperCount = Convert.ToInt32(MasterArray[j++] + MasterArray[j++], 16);
            // string eprom = MasterArray[j++];
            // string rtcsat = MasterArray[j++];
            //  string bat = MasterArray[j++];
            //  string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[j++], 16), 2);
            //string pfsign = MasterArray[j++];
            //if (pfsign == "43" && PFValueToUpdate != "1.00")
            //{
            //    pfsign = "Lead";
            //    pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
            //}
            //if (pfsign == "4C" && PFValueToUpdate != "1.00")
            //{
            //    pfsign = "Lag";
            //    pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
            //}
            //if (pfsign == "55")
            //{
            //    pfsign = "Unity";
            //    pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
            //}
            //if (PFValueToUpdate == "-.--")
            //{
            //    pfwithsign = "-.--";
            //}
            //if (PFValueToUpdate == "0.00")
            //{
            //    pfwithsign = "-.--";
            //}
            //string relaystatus = MasterArray[j++];
            //string sat = "";
            //if (relaystatus == "01")
            //{
            //    sat = "Connected";
            //}
            //else
            //{
            //    sat = "DisConnected";
            //}
            Thread.Sleep(200);
            string freqByte1 = MasterArray[j++];
            string freqByte2 = MasterArray[j++];
            string frqByte = freqByte1 + freqByte2;
            float frqByteinDec = Int32.Parse(frqByte, NumberStyles.HexNumber);
            float frqByteinupdate1 = frqByteinDec / 10;
            string frqByteinupdate = frqByteinupdate1.ToString("0.00");
            string frq = frqByteinupdate;
            string relaystatus = MasterArray[j++];
            string sat = "";
            if (relaystatus == "01")
            {
                sat = "Connected";
            }
            else
            {
                sat = "DisConnected";
            }
            //float T1KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float T1KWHValueToUpdate = T1KWHValueInDec / 10000;
            //string T1sKWHValueToUpdate = T1KWHValueToUpdate.ToString("0.0000");
            //float T2KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float T2KWHValueToUpdate = T2KWHValueInDec / 10000;
            //string T2sKWHValueToUpdate = T2KWHValueToUpdate.ToString("0.0000");
            //float T3KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float T3KWHValueToUpdate = T3KWHValueInDec / 10000;
            //string T3sKWHValueToUpdate = T3KWHValueToUpdate.ToString("0.0000");
            //float T4KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float T4KWHValueToUpdate = T4KWHValueInDec / 10000;
            //string T4sKWHValueToUpdate = T4KWHValueToUpdate.ToString("0.0000");
            //float T5KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float T5KWHValueToUpdate = T5KWHValueInDec / 10000;
            //string T5sKWHValueToUpdate = T5KWHValueToUpdate.ToString("0.0000");
            //float T6KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float T6KWHValueToUpdate = T6KWHValueInDec / 10000;
            //string T6sKWHValueToUpdate = T6KWHValueToUpdate.ToString("0.0000");
            //float T7KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float T7KWHValueToUpdate = T7KWHValueInDec / 10000;
            //string T7sKWHValueToUpdate = T7KWHValueToUpdate.ToString("0.0000");
            //float T8KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
            //float T8KWHValueToUpdate = T8KWHValueInDec / 10000;
            //string T8sKWHValueToUpdate = T8KWHValueToUpdate.ToString("0.0000");
            string lo = "";
            string typ = "";
            string cat = "";
            if (v3 == "RF")
            {
                 lo = "ALLIED-DLMS03";
                typ = "AT-341";
                cat = "D1";
            }
            else
            {
                lo = "ALLIED-DLMS04";
                typ = "AT-SM001";
                cat = "D2";
            }
           
            string raTe = "10-60A";
            string mtre = "Allied Engineering Works Pvt. Ltd.";
           
            dataGridView1.Columns.Add("", "");
            DataGridViewColumn column = dataGridView1.Columns[0];
            column.Width = 600;
            dataGridView1.Columns.Add("", "");
            column = dataGridView1.Columns[1];
            column.Width = 600;
            dataGridView1.Rows.Add("Meter Serial Number" + "                                                  " + serialno, "Meter RTC" + "                                                  " + RTC1);
            newline = true;
            String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            StrInTextBox = serialno + "  updated on " + " " + PCDownloadingDate.Substring(9, 8) + " " + "ago";
            this.Invoke(new EventHandler(DisplayText));
            StrInTextBox = "";
            dataGridView1.Rows.Add("Logical Device name" + "                                                  " + lo, "METER TYPE" + "                                                     " + typ);
            dataGridView1.Rows.Add("Demand Period" + "                                                         " + MdIp, "Profile Period" + "                                                  " + LsIp);
            dataGridView1.Rows.Add("Meter Rating" + "                                                         " + raTe, "Category" + "                                                        " + cat);
            dataGridView1.Rows.Add("MeterDetail" + "                                                         " + mtre, "MeterVersion" + "                                                 " + Version);
            //string stty = "OK";

            //cmind = Indx;
            //string IndexValue = "INSERT INTO GeneralTbl ([Index]) VALUES(" + Indx + ")";
            //cmd = new OleDbCommand(IndexValue, con);
            //cmd.ExecuteScalar();
            //IndexValue = "INSERT INTO Instantaneousprofile ([Index]) VALUES(" + Indx + ")";
            //cmd = new OleDbCommand(IndexValue, con);
            //cmd.ExecuteScalar();
            //string query = "UPDATE Instantaneousprofile SET [SERIAL NO]=('" + serialno + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //query = "UPDATE Instantaneousprofile SET [Real Time Clock (Date and Time)]=('" + RTC1 + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Columns.Add("", "");
            column = dataGridView2.Columns[0];
            column.Width = 400;
            dataGridView2.Columns.Add("", "");
            column = dataGridView2.Columns[1];
            column.Width = 400;
            dataGridView2.Columns.Add("", "");
            column = dataGridView2.Columns[2];
            column.Width = 300;
            dataGridView2.Rows.Add("Parameter" + "  ", "OBSIS", "DATA");
            dataGridView2.Rows.Add("Real Time Clock (Date and Time)" + "  ", "0.0.1.0.0.255", RTC1);
            //query = "UPDATE Instantaneousprofile SET [Voltage]=('" + VoltageValueToUpdate1 + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Voltage R-phase" + "  ", "1.0.12.7.0.255", VoltageValueToUpdate1R);
            dataGridView2.Rows.Add("Voltage Y-phase" + "  ", "1.0.12.7.0.255", VoltageValueToUpdate1Y);
            dataGridView2.Rows.Add("Voltage B-phase" + "  ", "1.0.12.7.0.255", VoltageValueToUpdate1B);
            //query = "UPDATE Instantaneousprofile SET [Phase Current]=('" + PhaseCurrent + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Phase Current R-phase" + "  ", "1.0.11.7.0.255", PhaseCurrentR);
            dataGridView2.Rows.Add("Phase Current Y-phase" + "  ", "1.0.11.7.0.255", PhaseCurrentY);
            dataGridView2.Rows.Add("Phase Current B-phase" + "  ", "1.0.11.7.0.255", PhaseCurrentB);
            //query = "UPDATE Instantaneousprofile SET [Neutral Current]=('" + NeuCurrent + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Neutral Current" + "  ", "1.0.91.7.0.255", NeuCurrent);
            //query = "UPDATE Instantaneousprofile SET [Power Factor]=('" + PFValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Power R-phase" + "  ", "1.0.13.7.0.255", PowerPFValueToUpdateR);
            dataGridView2.Rows.Add("Power Y-phase" + "  ", "1.0.13.7.0.255", PowerPFValueToUpdateY);
            dataGridView2.Rows.Add("Power B-phase" + "  ", "1.0.13.7.0.255", PowerPFValueToUpdateB);
            dataGridView2.Rows.Add("INST Power Factor R-phase" + "  ", "1.0.13.7.0.255", PFValueToUpdateINSTR);
            dataGridView2.Rows.Add("INST Power Factor Y-phase" + "  ", "1.0.13.7.0.255", PFValueToUpdateINSTY);
            dataGridView2.Rows.Add("INST Power Factor B-phase" + "  ", "1.0.13.7.0.255", PFValueToUpdateINSTB);
            //query = "UPDATE Instantaneousprofile SET [Frequency]=('" + frq + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Frequency" + "  ", "1.0.14.7.0.255", frq);
            //query = "UPDATE Instantaneousprofile SET [Active power]=('" + sKWValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Reactive power Lead R-phase" + "  ", "1.0.9.7.0.255", sKWValueToUpdateRRL);
            dataGridView2.Rows.Add("Active power Lead Y-phase" + "  ", "1.0.9.7.0.255", sKWValueToUpdateRYL);
            dataGridView2.Rows.Add("Active power Lead B-phase" + "  ", "1.0.9.7.0.255", sKWValueToUpdateRBL);
            //query = "UPDATE Instantaneousprofile SET [Apparent power]=('" + sKVAValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Reactive power Lag R-phase" + "  ", "1.0.1.7.0.255", sKWValueToUpdateRRLag);
            dataGridView2.Rows.Add("Reactive power Lag Y-phase" + "  ", "1.0.1.7.0.255", sKWValueToUpdateRYLag);
            dataGridView2.Rows.Add("Reactive power Lag B-phase" + "  ", "1.0.1.7.0.255", sKWValueToUpdateRBLag);
            //query = "UPDATE Instantaneousprofile SET [Cumulative Energy kWh]=('" + sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Cumulative Energy kWh" + "  ", "1.0.1.8.0.255", sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [Cumulative Energy kVAh]=('" + sKVAHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            dataGridView2.Rows.Add("Cumulative Energy kVAh" + "  ", "1.0.9.8.0.255", sKVAHValueToUpdate);
            dataGridView2.Rows.Add("Cumulative Energy kVArh-Lead" + "  ", "1.0.9.8.0.255", sKVAHValueToUpdateLead);
            dataGridView2.Rows.Add("Cumulative Energy kVArh-Lag" + "  ", "1.0.9.8.0.255", sKVAHValueToUpdateLag);
            //query = "UPDATE Instantaneousprofile SET [Maximum Demand - kW]=('" + sMDValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView2.Rows.Add("Maximum Demand - kW" + "  ", "1.0.1.6.0.255", sMDValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [MD kW -Date & Time]=('" + mdupdatertc + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView2.Rows.Add("MD kW -Date & Time" + "  ", "1.0.1.6.0.255", mdupdatertc);
            //query = "UPDATE Instantaneousprofile SET [Maximum Demand -  kVA]=('" + sKVMDValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView2.Rows.Add("Maximum Demand -  kVA" + "  ", "1.0.9.6.0.255", sKVMDValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [MD kVA  -Date & Time]=('" + kvmdupdatertc + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //  dataGridView2.Rows.Add("MD kVA  -Date & Time" + "  ", "1.0.9.6.0.255", kvmdupdatertc);
            //query = "UPDATE Instantaneousprofile SET [POH]=('" + poh + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //    dataGridView2.Rows.Add("POH" + "  ", "0.0.94.91.14.255", poh);
            //query = "UPDATE Instantaneousprofile SET [TZ1 kwh]=('" + T1sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //    dataGridView2.Rows.Add("TZ1 kwh" + "  ", "1.0.1.8.1.255", T1sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [TZ2 kwh]=('" + T2sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //  dataGridView2.Rows.Add("TZ2 kwh" + "  ", "1.0.1.8.2.255", T2sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [TZ3 kwh]=('" + T3sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //    dataGridView2.Rows.Add("TZ3 kwh" + "  ", "1.0.1.8.3.255", T3sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [TZ4 kwh]=('" + T4sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //     dataGridView2.Rows.Add("TZ4 kwh" + "  ", "1.0.1.8.4.255", T4sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [TZ5 kwh]=('" + T5sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //  dataGridView2.Rows.Add("TZ5 kwh" + "  ", "1.0.1.8.5.255", T5sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [TZ6 kwh]=('" + T6sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView2.Rows.Add("TZ6 kwh" + "  ", "1.0.1.8.6.255", T6sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [TZ7 kwh]=('" + T7sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView2.Rows.Add("TZ7 kwh" + "  ", "1.0.1.8.7.255", T7sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [TZ8 kwh]=('" + T8sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView2.Rows.Add("TZ8 kwh" + "  ", "1.0.1.8.8.255", T8sKWHValueToUpdate);
            //query = "UPDATE Instantaneousprofile SET [Tamper Count]=('" + TamperCount + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView2.Rows.Add("Tamper Count" + "  ", "0.0.94.91.0.255", TamperCount);
            dataGridView2.Rows.Add("Cover Open" + "  ", "0.1.0.0.0.255", cRTC1);
            dataGridView2.Rows.Add("Relay Status" + "  ", "0.1.0.0.0.255", sat);
            //query = "UPDATE GeneralTbl SET [MeterSerialNo]=('" + serialno + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //query = "UPDATE GeneralTbl SET [Real Time Clock (Date and Time)]=('" + RTC1 + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //string lo = "ALLIED-DLMS03";
            //query = "UPDATE GeneralTbl SET [Logical Device name]=('" + lo + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //query = "UPDATE GeneralTbl SET [Demand Period]=('" + MdIp + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView1.Rows.Add("Demand Period" + "                                                  " + MdIp, "Profile Period" + "                                                  " + LsIp);
            //query = "UPDATE GeneralTbl SET [Profile Period]=('" + LsIp + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //query = "UPDATE GeneralTbl SET [MANUFACTURE YEAR]=('" + Mfg + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //string typ = "APL-sm126";
            //query = "UPDATE GeneralTbl SET [METER TYPE]=('" + typ + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            // string raTe = "10-60A";
            //query = "UPDATE GeneralTbl SET [Meter Rating]=('" + raTe + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            // string cat = "D1";
            //query = "UPDATE GeneralTbl SET [Category]=('" + cat + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //   dataGridView1.Rows.Add("Meter Rating" + "                                                  " + raTe, "Category" + "                                                  " + cat);
            // string mtre = "Allied Engineering Works Pvt. Ltd.";
            //query = "UPDATE GeneralTbl SET [MeterDetail]=('" + mtre + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //query = "UPDATE GeneralTbl SET [MeterVersion]=(" + Version + ") WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            ///   dataGridView1.Rows.Add("MeterDetail" + "                                                  " + mtre, "MeterVersion" + "                                                  " + Version);
            //string stty = "OK";
            //query = "UPDATE GeneralTbl SET [EpromStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //query = "UPDATE GeneralTbl SET [RtcStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //query = "UPDATE GeneralTbl SET [BatteryStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            //query = "UPDATE Instantaneousprofile SET [Location]=('" + sat + "') WHERE [Index]=(" + Indx + ")";
            //cmd = new OleDbCommand(query, con);
            //cmd.ExecuteScalar();
            while (progressBar1.Value != 100)
            {
                progressBar1.Value = progressBar1.Value + 5;
            }
            //  MessageBox.Show("Download");
        }
        public void newdatadownload()
        {
            int j = 1;
            bool success;
            if (v3 == "GSM")
            {
                 success = newGeneralData();
            }
            else
            {
                 success = RFnewGeneralData();
            }
           
            while (!success)
            {
                success = newGeneralData();
                //    GeneralData();
                if (attemp == 0)
                {
                    success = true;
                    break;
                }
                if (attemp >= 5)
                {

                    break;
                }
            }
            if (success)
            {
                if (MasterArray.Length > 1)
                {
                    newextract();
                }
            }
        }
        public void RFnewdatadownload()
        {
            int j = 1;

            bool success = RFnewGeneralData();
            while (!success)
            {

                //    GeneralData();
                if (attemp == 0)
                {
                    success = true;
                    break;
                }
                if (attemp >= 5)
                {

                    break;
                }
            }
            if (success)
            {
                newextract();
            }
        }
        public void datadownload()
        {
            int j = 1;

            bool success = GeneralData();
            while (!success)
            {

                //    GeneralData();
                if (attemp == 0)
                {
                    success = true;
                    break;
                }
                if (attemp >= 5)
                {

                    break;
                }
            }
            if (success)
            {
                dataGridView1.Columns.Clear();
                dataGridView2.Columns.Clear();
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                string RTC = MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
                ///////////////////////////////////////////////////////

                //UInt32 rtc = Convert.ToUInt32(RTC,16);
                UInt32 rtc = (Convert.ToUInt32(RTC, 16));
                //  UInt32 rtc = 8193001 * 60;

                //////////////////////
                //   if (rtc != null)
                //    {
                RTC1 = MRrtc11(rtc, RTC1);
                // RTC1 = Time;
                ///    }
                if (RTC1.Substring(6, 2) == "00")
                {
                    RTC1 = "--/--/-- --:--";
                }


                /////////////////

                //   RTC1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00");
                if (RTC1 == "00/00/00 00:00")
                    RTC1 = "--/--/-- --:--";
                //      string MeterSrNo = Convert.ToInt64(GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++], 16).ToString();
               // string covercheck = MasterArray[j++];
                string cRTC1 = "0000000000";
                string CovOpen = MasterArray[j++]+MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
                UInt32 cvrtc = (Convert.ToUInt32(CovOpen, 16));

                cRTC1 = MRrtc11(cvrtc, cRTC1);

                if (cRTC1.Substring(6, 2) == "00")
                {
                    cRTC1 = "--/--/-- --:--";
                }
                //   RTC1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00");
                if (cRTC1 == "00/00/00 00:00")
                    cRTC1 = "--/--/-- --:--";
                string Version = Convert.ToInt64(MasterArray[j++] + MasterArray[j++], 16).ToString();
                // float verss = Int32.Parse(Version, NumberStyles.HexNumber);
                // verss = verss / 100;
                // Version = C.ToString();
                Version = "3.00";

                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;

                string MdIp = Convert.ToInt32(MasterArray[j++], 16).ToString();
                LsIp = Convert.ToInt32(MasterArray[j++], 16).ToString();
                string MeterRating1 = MasterArray[j++];
                string MeterRating11 = MeterRating1.TrimStart('0');
                string MeterRating2 = MasterArray[j++];
                string MeterRating = MeterRating11 + "-" + MeterRating2 + " A";
                Int32 meterconstant1 = Int32.Parse(MasterArray[j++] + MasterArray[j++], NumberStyles.HexNumber);

                string MeterConstant = meterconstant1.ToString() + " Imp/kWh ";
                int MfgMonth = Convert.ToInt32(MasterArray[j++], 16);
                string Mfg = "";
                if (MfgMonth >= 1 && MfgMonth <= 12)
                {
                    string MfgYear = Convert.ToInt32(MasterArray[j++], 16).ToString("00");

                    string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                    Mfg = MFGMonthValToUpdate + " 20" + MfgYear;
                }
                else
                {
                    j++;
                    string MFGMonthValToUpdate = "Jan";
                    string MfgYear = "17";
                    Mfg = MFGMonthValToUpdate + " 20" + MfgYear;
                }
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                string VoltageByte1 = MasterArray[j++];
                string VoltageByte2 = MasterArray[j++];
                string VoltageByte = VoltageByte1 + VoltageByte2;
                float VoltageByteValueInDec = Int32.Parse(VoltageByte, NumberStyles.HexNumber);
                float VoltageValueToUpdate1 = VoltageByteValueInDec / 100;
                string VoltageValueToUpdate = VoltageValueToUpdate1.ToString("0.00");
                tempvoltage = VoltageValueToUpdate1;
                Thread.Sleep(200);
                string PhaseCurrent = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");
                string NeuCurrent = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");

                float KWValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float KWValueToUpdate = KWValueInDec / 10;
                string sKWValueToUpdate = KWValueToUpdate.ToString("0.00");
                float KVAValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float KVAValueToUpdate = KVAValueInDec / 10;
                string sKVAValueToUpdate = KVAValueToUpdate.ToString("0.00");

                float PFByteValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                /* update InstantaneousPowerFactor in InstantaneousQty table*/

                float fPFValueToUpdate = PFByteValueInDec / 1000;
                if (fPFValueToUpdate > 1)
                    fPFValueToUpdate = (float)0;
                string PFValueToUpdate = fPFValueToUpdate.ToString("0.00");

                // MptempPFValueToUpdate = PFValueToUpdate;
                float temppf = float.Parse(PFValueToUpdate);//temprory used  temppf
                if (sKWValueToUpdate == "0.00")
                {
                    PFValueToUpdate = "-.--";
                    // Convert.ToString(temppf)="-.--";
                }
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  string f = GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++];
                float KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float KWHValueToUpdate = KWHValueInDec / 10000;
                string sKWHValueToUpdate = KWHValueToUpdate.ToString("0.0000");
                float KVAHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float KVAHValueToUpdate = KVAHValueInDec / 10000;
                string sKVAHValueToUpdate = KVAHValueToUpdate.ToString("0.0000");
                float MDValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float MDValueToUpdate = MDValueInDec / 1000;
                string sMDValueToUpdate = MDValueToUpdate.ToString("0.0000");
                string mdrtc = MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
                rtcmdcheck = false;
                UInt32 mdrtc1 = (Convert.ToUInt32(mdrtc, 16)) * 60;
                mdupdatertc = rtc11(mdrtc1, mdupdatertc);

                if (mdrtc1 == 0)
                {
                    mdupdatertc = "00/00/00 00:00";

                }
                if (mdrtc1 != 0)
                {
                    int ll = mdupdatertc.Length;
                    mdupdatertdate = mdupdatertc.Substring(0, 2);
                    mdupdatertmonth = mdupdatertc.Substring(3, 2);
                    mdupdatertyear = mdupdatertc.Substring(6, 2);
                    mdupdatertccheck = mdupdatertc.Substring(11, 5);
                    if (mdupdatertccheck == "00:00")
                    {
                        Int32 t = Int32.Parse(mdupdatertdate);
                        if (t == 1)
                        {
                            if ((rtcmdcheck == false) && (mdupdatertmonth == "01" || mdupdatertmonth == "02" || mdupdatertmonth == "04" || mdupdatertmonth == "06" || mdupdatertmonth == "08" || mdupdatertmonth == "09" || mdupdatertmonth == "11"))
                            {
                                rtcmdcheck = true;

                                t = 31;
                                lastmonth = Int32.Parse(mdupdatertmonth);
                                if (lastmonth == 1)
                                {
                                    lastmonth = 12;
                                }
                                else
                                {
                                    lastmonth = lastmonth - 1;
                                }
                                mdupdatertmonth = lastmonth.ToString();
                                if (mdupdatertmonth.Length == 1)
                                {
                                    mdupdatertmonth = "0" + mdupdatertmonth;
                                }

                            }
                            if ((rtcmdcheck == false) && (mdupdatertmonth == "05" || mdupdatertmonth == "07" || mdupdatertmonth == "10" || mdupdatertmonth == "12"))
                            {
                                rtcmdcheck = true;

                                t = 30;
                                lastmonth = Int32.Parse(mdupdatertmonth);
                                lastmonth = lastmonth - 1;
                                mdupdatertmonth = lastmonth.ToString();
                                if (mdupdatertmonth.Length == 1)
                                {
                                    mdupdatertmonth = "0" + mdupdatertmonth;
                                }
                            }
                            if ((rtcmdcheck == false) && (mdupdatertmonth == "03"))
                            {
                                t = 29;
                                lastmonth = Int32.Parse(mdupdatertmonth);
                                lastmonth = lastmonth - 1;
                                mdupdatertmonth = lastmonth.ToString();
                                if (mdupdatertmonth.Length == 1)
                                {
                                    mdupdatertmonth = "0" + mdupdatertmonth;
                                }
                            }



                        }
                        else
                        {
                            t = t - 1;
                        }
                        r12 = t.ToString();
                        if (r12.Length == 1)
                        {
                            r12 = "0" + r12;
                        }

                        mdupdatertccheck1 = "24:00";
                        mdupdatertc = r12 + "/" + mdupdatertmonth + "/" + mdupdatertyear + "   " + mdupdatertccheck1;

                    }
                    else
                    {


                    }

                }
                else
                {

                }
                Thread.Sleep(200);
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                float KVMDValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float KVMDValueToUpdate = KVMDValueInDec / 1000;
                string sKVMDValueToUpdate = KVMDValueToUpdate.ToString("0.0000");
                string KVMDRTC = MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
                UInt32 KVMDRTC1 = Convert.ToUInt32(KVMDRTC, 16);
                kvmdupdatertc = rtc11(KVMDRTC1, kvmdupdatertc);
                if (KVMDRTC1 == 0)
                {
                    kvmdupdatertc = "00/00/00 00:00";
                }
                NoOfTod = Convert.ToInt32(MasterArray[j++], 16);

                int BillingDate = Convert.ToInt32(MasterArray[j++], 16);

                string HighresPOH = MasterArray[j++] + MasterArray[j++];
                float DayloadPOHValueInDec = Int32.Parse(HighresPOH, NumberStyles.HexNumber);
                int Hour = (int)DayloadPOHValueInDec / 60;
                int min1 = (int)DayloadPOHValueInDec % 60;
                string poh = Hour.ToString("00") + ":" + min1.ToString("00");//HghResPOH
                if (poh == "0:00")
                    poh = "00:00";
                int TamperCount = Convert.ToInt32(MasterArray[j++] + MasterArray[j++], 16);
                string eprom = MasterArray[j++];
                string rtcsat = MasterArray[j++];
                string bat = MasterArray[j++];
                string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[j++], 16), 2);
                string pfsign = MasterArray[j++];
                if (pfsign == "43" && PFValueToUpdate != "1.00")
                {
                    pfsign = "Lead";
                    pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
                }
                if (pfsign == "4C" && PFValueToUpdate != "1.00")
                {
                    pfsign = "Lag";
                    pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
                }
                if (pfsign == "55")
                {
                    pfsign = "Unity";
                    pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
                }
                if (PFValueToUpdate == "-.--")
                {
                    pfwithsign = "-.--";
                }
                if (PFValueToUpdate == "0.00")
                {
                    pfwithsign = "-.--";
                }
                string relaystatus = MasterArray[j++];
                string sat = "";
                if (relaystatus == "01")
                {
                    sat = "Connected";
                }
                else
                {
                    sat = "DisConnected";
                }
                Thread.Sleep(200);
                string freqByte1 = MasterArray[j++];
                string freqByte2 = MasterArray[j++];
                string frqByte = freqByte1 + freqByte2;
                float frqByteinDec = Int32.Parse(frqByte, NumberStyles.HexNumber);
                float frqByteinupdate1 = frqByteinDec / 10;
                string frqByteinupdate = frqByteinupdate1.ToString("0.00");
                string frq = frqByteinupdate;
                float T1KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float T1KWHValueToUpdate = T1KWHValueInDec / 10000;
                string T1sKWHValueToUpdate = T1KWHValueToUpdate.ToString("0.0000");
                float T2KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float T2KWHValueToUpdate = T2KWHValueInDec / 10000;
                string T2sKWHValueToUpdate = T2KWHValueToUpdate.ToString("0.0000");
                float T3KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float T3KWHValueToUpdate = T3KWHValueInDec / 10000;
                string T3sKWHValueToUpdate = T3KWHValueToUpdate.ToString("0.0000");
                float T4KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float T4KWHValueToUpdate = T4KWHValueInDec / 10000;
                string T4sKWHValueToUpdate = T4KWHValueToUpdate.ToString("0.0000");
                float T5KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float T5KWHValueToUpdate = T5KWHValueInDec / 10000;
                string T5sKWHValueToUpdate = T5KWHValueToUpdate.ToString("0.0000");
                float T6KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float T6KWHValueToUpdate = T6KWHValueInDec / 10000;
                string T6sKWHValueToUpdate = T6KWHValueToUpdate.ToString("0.0000");
                float T7KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float T7KWHValueToUpdate = T7KWHValueInDec / 10000;
                string T7sKWHValueToUpdate = T7KWHValueToUpdate.ToString("0.0000");
                float T8KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                float T8KWHValueToUpdate = T8KWHValueInDec / 10000;
                string T8sKWHValueToUpdate = T8KWHValueToUpdate.ToString("0.0000");
                //string Indexz = "Select Count(*) from GeneralTbl";
                ////c.Open();
                //cmd = new OleDbCommand(Indexz, con);
                //Indx = (Int32)cmd.ExecuteScalar();

                //Indx = Indx + 1;
                //if (Indx > 1)
                //{
                //    string IndexValue11 = "Select [Index] from GeneralTbl order by Index desc";
                //    OleDbDataAdapter tempdaa = new OleDbDataAdapter(IndexValue11, con);
                //    DataTable tempdtt = new DataTable();
                //    tempdaa.Fill(tempdtt);
                //    string g = tempdtt.Rows[0][0].ToString();
                //    Indx = int.Parse(g);
                //    Indx = Indx + 1;
                //}
                string lo = "ALLIED-DLMS03";
                string typ = "APL-sm126";
                string raTe = "10-60A";
                string mtre = "Allied Engineering Works Pvt. Ltd.";
                string cat = "D1";
                dataGridView1.Columns.Add("", "");
                DataGridViewColumn column = dataGridView1.Columns[0];
                column.Width = 600;
                dataGridView1.Columns.Add("", "");
                column = dataGridView1.Columns[1];
                column.Width = 600;
                dataGridView1.Rows.Add("Meter Serial Number" + "                                                  " + serialno, "Meter RTC" + "                                                  " + RTC1);
                newline = true;
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
                StrInTextBox = serialno + "  updated on " +" "+ PCDownloadingDate.Substring(9,5) +" "+ "ago";
                this.Invoke(new EventHandler(DisplayText));
                StrInTextBox = "";
                dataGridView1.Rows.Add("Logical Device name" + "                                                  " + lo, "METER TYPE" + "                                                     " + typ);
                dataGridView1.Rows.Add("Demand Period"+ "                                                         " + MdIp, "Profile Period" + "                                                  " + LsIp);
                dataGridView1.Rows.Add("Meter Rating" + "                                                         " + raTe, "Category" + "                                                        " + cat);
                dataGridView1.Rows.Add("MeterDetail" +  "                                                         " + mtre, "MeterVersion" + "                                                 " + Version);
                //string stty = "OK";
                
                //cmind = Indx;
                //string IndexValue = "INSERT INTO GeneralTbl ([Index]) VALUES(" + Indx + ")";
                //cmd = new OleDbCommand(IndexValue, con);
                //cmd.ExecuteScalar();
                //IndexValue = "INSERT INTO Instantaneousprofile ([Index]) VALUES(" + Indx + ")";
                //cmd = new OleDbCommand(IndexValue, con);
                //cmd.ExecuteScalar();
                //string query = "UPDATE Instantaneousprofile SET [SERIAL NO]=('" + serialno + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //query = "UPDATE Instantaneousprofile SET [Real Time Clock (Date and Time)]=('" + RTC1 + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Columns.Add("", "");
                column = dataGridView2.Columns[0];
                column.Width = 400;
                dataGridView2.Columns.Add("", "");
                column = dataGridView2.Columns[1];
                column.Width = 400;
                dataGridView2.Columns.Add("", "");
                column = dataGridView2.Columns[2];
                column.Width = 300;
                dataGridView2.Rows.Add("Parameter" + "  ", "OBSIS", "DATA");
                dataGridView2.Rows.Add("Real Time Clock (Date and Time)" + "  ", "0.0.1.0.0.255", RTC1);
                //query = "UPDATE Instantaneousprofile SET [Voltage]=('" + VoltageValueToUpdate1 + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Voltage" + "  ", "1.0.12.7.0.255", VoltageValueToUpdate1);
                //query = "UPDATE Instantaneousprofile SET [Phase Current]=('" + PhaseCurrent + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Phase Current" + "  ", "1.0.11.7.0.255", PhaseCurrent);
                //query = "UPDATE Instantaneousprofile SET [Neutral Current]=('" + NeuCurrent + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Neutral Current" + "  ", "1.0.91.7.0.255", NeuCurrent);
                //query = "UPDATE Instantaneousprofile SET [Power Factor]=('" + PFValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Power Factor" + "  ", "1.0.13.7.0.255", PFValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [Frequency]=('" + frq + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Frequency" + "  ", "1.0.14.7.0.255", frq);
                //query = "UPDATE Instantaneousprofile SET [Active power]=('" + sKWValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Active power" + "  ", "1.0.9.7.0.255", sKWValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [Apparent power]=('" + sKVAValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Apparent power" + "  ", "1.0.1.7.0.255", sKVAValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [Cumulative Energy kWh]=('" + sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Cumulative Energy kWh" + "  ", "1.0.1.8.0.255", sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [Cumulative Energy kVAh]=('" + sKVAHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Cumulative Energy kVAh" + "  ", "1.0.9.8.0.255", sKVAHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [Maximum Demand - kW]=('" + sMDValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Maximum Demand - kW" + "  ", "1.0.1.6.0.255", sMDValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [MD kW -Date & Time]=('" + mdupdatertc + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("MD kW -Date & Time" + "  ", "1.0.1.6.0.255", mdupdatertc);
                //query = "UPDATE Instantaneousprofile SET [Maximum Demand -  kVA]=('" + sKVMDValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Maximum Demand -  kVA" + "  ", "1.0.9.6.0.255", sKVMDValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [MD kVA  -Date & Time]=('" + kvmdupdatertc + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("MD kVA  -Date & Time" + "  ", "1.0.9.6.0.255", kvmdupdatertc);
                //query = "UPDATE Instantaneousprofile SET [POH]=('" + poh + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("POH" + "  ", "0.0.94.91.14.255", poh);
                //query = "UPDATE Instantaneousprofile SET [TZ1 kwh]=('" + T1sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("TZ1 kwh" + "  ", "1.0.1.8.1.255", T1sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [TZ2 kwh]=('" + T2sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("TZ2 kwh" + "  ", "1.0.1.8.2.255", T2sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [TZ3 kwh]=('" + T3sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("TZ3 kwh" + "  ", "1.0.1.8.3.255", T3sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [TZ4 kwh]=('" + T4sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("TZ4 kwh" + "  ", "1.0.1.8.4.255", T4sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [TZ5 kwh]=('" + T5sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("TZ5 kwh" + "  ", "1.0.1.8.5.255", T5sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [TZ6 kwh]=('" + T6sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("TZ6 kwh" + "  ", "1.0.1.8.6.255", T6sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [TZ7 kwh]=('" + T7sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("TZ7 kwh" + "  ", "1.0.1.8.7.255", T7sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [TZ8 kwh]=('" + T8sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("TZ8 kwh" + "  ", "1.0.1.8.8.255", T8sKWHValueToUpdate);
                //query = "UPDATE Instantaneousprofile SET [Tamper Count]=('" + TamperCount + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                dataGridView2.Rows.Add("Tamper Count" + "  ", "0.0.94.91.0.255", TamperCount);
                dataGridView2.Rows.Add("Cover Open" + "  ", "0.1.0.0.0.255", cRTC1);
                dataGridView2.Rows.Add("Relay Status" + "  ", "0.1.0.0.0.255", sat);
                //query = "UPDATE GeneralTbl SET [MeterSerialNo]=('" + serialno + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //query = "UPDATE GeneralTbl SET [Real Time Clock (Date and Time)]=('" + RTC1 + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //string lo = "ALLIED-DLMS03";
                //query = "UPDATE GeneralTbl SET [Logical Device name]=('" + lo + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //query = "UPDATE GeneralTbl SET [Demand Period]=('" + MdIp + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
             //   dataGridView1.Rows.Add("Demand Period" + "                                                  " + MdIp, "Profile Period" + "                                                  " + LsIp);
                //query = "UPDATE GeneralTbl SET [Profile Period]=('" + LsIp + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //query = "UPDATE GeneralTbl SET [MANUFACTURE YEAR]=('" + Mfg + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //string typ = "APL-sm126";
                //query = "UPDATE GeneralTbl SET [METER TYPE]=('" + typ + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
               // string raTe = "10-60A";
                //query = "UPDATE GeneralTbl SET [Meter Rating]=('" + raTe + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
               // string cat = "D1";
                //query = "UPDATE GeneralTbl SET [Category]=('" + cat + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
             //   dataGridView1.Rows.Add("Meter Rating" + "                                                  " + raTe, "Category" + "                                                  " + cat);
               // string mtre = "Allied Engineering Works Pvt. Ltd.";
                //query = "UPDATE GeneralTbl SET [MeterDetail]=('" + mtre + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //query = "UPDATE GeneralTbl SET [MeterVersion]=(" + Version + ") WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
             ///   dataGridView1.Rows.Add("MeterDetail" + "                                                  " + mtre, "MeterVersion" + "                                                  " + Version);
                //string stty = "OK";
                //query = "UPDATE GeneralTbl SET [EpromStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //query = "UPDATE GeneralTbl SET [RtcStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //query = "UPDATE GeneralTbl SET [BatteryStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                //query = "UPDATE Instantaneousprofile SET [Location]=('" + sat + "') WHERE [Index]=(" + Indx + ")";
                //cmd = new OleDbCommand(query, con);
                //cmd.ExecuteScalar();
                while (progressBar1.Value != 100)
                {
                    progressBar1.Value = progressBar1.Value + 5;
                }
              //  MessageBox.Show("Download");
            }
        }
        private void button2_Click(object sender, EventArgs e)
        {
            if (v3 == "GSM")
            {
                if (tc == null)
                {
                    //if (tc.Connected != true)
                    //{
                    ListenDataJBl();
                    // }
                }
                if (comboBox1.SelectedIndex == 1)
                {
                    timer1.Interval = 10000;
                    timer1.Start();
                    // datadownload();
                    newdatadownload();

                }
                else if (comboBox1.SelectedIndex == 0)
                {

                    int j = 1;

                    bool success = GeneralData();
                    //while (!success)
                    //{

                    //       GeneralData();
                    //    if (attemp == 0)
                    //    {
                    //        success = true;
                    //        break;
                    //    }
                    //    if (attemp >= 5)
                    //    {

                    //        break;
                    //    }
                    //}
                    if (success)
                    {
                        if (MasterArray.Length > 1)
                        {
                            newextract();
                        }
                    }
                }
            }
            else
            {
                if (comboBox1.SelectedIndex == 1)
                {
                    timer1.Interval = 10000;
                    timer1.Start();
                    // datadownload();
                    newdatadownload();
                   // RFnewGeneralData

                }
                else if (comboBox1.SelectedIndex == 0)
                {

                    int j = 1;

                  //  bool success = GeneralData();
                    bool success=  RFnewGeneralData();
                    while (!success)
                    {

                        //    GeneralData();
                        if (attemp == 0)
                        {
                            success = true;
                            break;
                        }
                        if (attemp >= 5)
                        {

                            break;
                        }
                    }
                    if (success)
                    {
                        if (MasterArray.Length > 1)
                        {
                            newextract();
                        }
                    }
                }
            }
        }
        public void extract()
        {
            int j=1;
            if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        string RTC = MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
                        ///////////////////////////////////////////////////////

                        //UInt32 rtc = Convert.ToUInt32(RTC,16);
                        UInt32 rtc = (Convert.ToUInt32(RTC, 16));
                        //  UInt32 rtc = 8193001 * 60;

                        //////////////////////
                        //   if (rtc != null)
                        //    {
                        RTC1 = MRrtc11(rtc, RTC1);
                        // RTC1 = Time;
                        ///    }



                        /////////////////

                        //   RTC1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00");
                        if (RTC1 == "00/00/00 00:00")
                            RTC1 = "--/--/-- --:--";
                        //      string MeterSrNo = Convert.ToInt64(GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++], 16).ToString();
                        string covercheck = MasterArray[j++];

                        string CovOpen = MasterArray[j++] + MasterArray[j++] + MasterArray[j++];

                        string Version = Convert.ToInt64(MasterArray[j++] + MasterArray[j++], 16).ToString();
                        // float verss = Int32.Parse(Version, NumberStyles.HexNumber);
                        // verss = verss / 100;
                        // Version = C.ToString();
                        Version = "3.00";

                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;

                        string MdIp = Convert.ToInt32(MasterArray[j++], 16).ToString();
                        LsIp = Convert.ToInt32(MasterArray[j++], 16).ToString();
                        string MeterRating1 = MasterArray[j++];
                        string MeterRating11 = MeterRating1.TrimStart('0');
                        string MeterRating2 = MasterArray[j++];
                        string MeterRating = MeterRating11 + "-" + MeterRating2 + " A";
                        Int32 meterconstant1 = Int32.Parse(MasterArray[j++] + MasterArray[j++], NumberStyles.HexNumber);

                        string MeterConstant = meterconstant1.ToString() + " Imp/kWh ";
                        int MfgMonth = Convert.ToInt32(MasterArray[j++], 16);
                        string Mfg = "";
                        if (MfgMonth >= 1 && MfgMonth <= 12)
                        {
                            string MfgYear = Convert.ToInt32(MasterArray[j++], 16).ToString("00");

                            string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                            Mfg = MFGMonthValToUpdate + " 20" + MfgYear;
                        }
                        else
                        {
                            j++;
                            string MFGMonthValToUpdate = "Jan";
                            string MfgYear = "17";
                            Mfg = MFGMonthValToUpdate + " 20" + MfgYear;
                        }
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        string VoltageByte1 = MasterArray[j++];
                        string VoltageByte2 = MasterArray[j++];
                        string VoltageByte = VoltageByte1 + VoltageByte2;
                        float VoltageByteValueInDec = Int32.Parse(VoltageByte, NumberStyles.HexNumber);
                        float VoltageValueToUpdate1 = VoltageByteValueInDec / 100;
                        string VoltageValueToUpdate = VoltageValueToUpdate1.ToString("0.00");
                        tempvoltage = VoltageValueToUpdate1;
                        Thread.Sleep(200);
                        string PhaseCurrent = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");
                        string NeuCurrent = ((float)(Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber)) / 100).ToString("0.00");

                        float KWValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float KWValueToUpdate = KWValueInDec / 10;
                        string sKWValueToUpdate = KWValueToUpdate.ToString("0.00");
                        float KVAValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float KVAValueToUpdate = KVAValueInDec / 10;
                        string sKVAValueToUpdate = KVAValueToUpdate.ToString("0.00");

                        float PFByteValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        /* update InstantaneousPowerFactor in InstantaneousQty table*/

                        float fPFValueToUpdate = PFByteValueInDec / 1000;
                        if (fPFValueToUpdate > 1)
                            fPFValueToUpdate = (float)0;
                        string PFValueToUpdate = fPFValueToUpdate.ToString("0.00");

                        // MptempPFValueToUpdate = PFValueToUpdate;
                        float temppf = float.Parse(PFValueToUpdate);//temprory used  temppf
                        if (sKWValueToUpdate == "0.00")
                        {
                            PFValueToUpdate = "-.--";
                            // Convert.ToString(temppf)="-.--";
                        }
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        //  string f = GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++] + GeneralArray[j++];
                        float KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float KWHValueToUpdate = KWHValueInDec / 10000;
                        string sKWHValueToUpdate = KWHValueToUpdate.ToString("0.0000");
                        float KVAHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float KVAHValueToUpdate = KVAHValueInDec / 10000;
                        string sKVAHValueToUpdate = KVAHValueToUpdate.ToString("0.0000");
                        float MDValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float MDValueToUpdate = MDValueInDec / 1000;
                        string sMDValueToUpdate = MDValueToUpdate.ToString("0.0000");
                        string mdrtc = MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
                        rtcmdcheck = false;
                        UInt32 mdrtc1 = (Convert.ToUInt32(mdrtc, 16)) * 60;
                        mdupdatertc = rtc11(mdrtc1, mdupdatertc);

                        if (mdrtc1 == 0)
                        {
                            mdupdatertc = "00/00/00 00:00";

                        }
                        if (mdrtc1 != 0)
                        {
                            int ll = mdupdatertc.Length;
                            mdupdatertdate = mdupdatertc.Substring(0, 2);
                            mdupdatertmonth = mdupdatertc.Substring(3, 2);
                            mdupdatertyear = mdupdatertc.Substring(6, 2);
                            mdupdatertccheck = mdupdatertc.Substring(11, 5);
                            if (mdupdatertccheck == "00:00")
                            {
                                Int32 t = Int32.Parse(mdupdatertdate);
                                if (t == 1)
                                {
                                    if ((rtcmdcheck == false) && (mdupdatertmonth == "01" || mdupdatertmonth == "02" || mdupdatertmonth == "04" || mdupdatertmonth == "06" || mdupdatertmonth == "08" || mdupdatertmonth == "09" || mdupdatertmonth == "11"))
                                    {
                                        rtcmdcheck = true;

                                        t = 31;
                                        lastmonth = Int32.Parse(mdupdatertmonth);
                                        if (lastmonth == 1)
                                        {
                                            lastmonth = 12;
                                        }
                                        else
                                        {
                                            lastmonth = lastmonth - 1;
                                        }
                                        mdupdatertmonth = lastmonth.ToString();
                                        if (mdupdatertmonth.Length == 1)
                                        {
                                            mdupdatertmonth = "0" + mdupdatertmonth;
                                        }

                                    }
                                    if ((rtcmdcheck == false) && (mdupdatertmonth == "05" || mdupdatertmonth == "07" || mdupdatertmonth == "10" || mdupdatertmonth == "12"))
                                    {
                                        rtcmdcheck = true;

                                        t = 30;
                                        lastmonth = Int32.Parse(mdupdatertmonth);
                                        lastmonth = lastmonth - 1;
                                        mdupdatertmonth = lastmonth.ToString();
                                        if (mdupdatertmonth.Length == 1)
                                        {
                                            mdupdatertmonth = "0" + mdupdatertmonth;
                                        }
                                    }
                                    if ((rtcmdcheck == false) && (mdupdatertmonth == "03"))
                                    {
                                        t = 29;
                                        lastmonth = Int32.Parse(mdupdatertmonth);
                                        lastmonth = lastmonth - 1;
                                        mdupdatertmonth = lastmonth.ToString();
                                        if (mdupdatertmonth.Length == 1)
                                        {
                                            mdupdatertmonth = "0" + mdupdatertmonth;
                                        }
                                    }



                                }
                                else
                                {
                                    t = t - 1;
                                }
                                r12 = t.ToString();
                                if (r12.Length == 1)
                                {
                                    r12 = "0" + r12;
                                }

                                mdupdatertccheck1 = "24:00";
                                mdupdatertc = r12 + "/" + mdupdatertmonth + "/" + mdupdatertyear + "   " + mdupdatertccheck1;

                            }
                            else
                            {


                            }

                        }
                        else
                        {

                        }
                        Thread.Sleep(200);
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        float KVMDValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float KVMDValueToUpdate = KVMDValueInDec / 1000;
                        string sKVMDValueToUpdate = KVMDValueToUpdate.ToString("0.0000");
                        string KVMDRTC = MasterArray[j++] + MasterArray[j++] + MasterArray[j++];
                        UInt32 KVMDRTC1 = Convert.ToUInt32(KVMDRTC, 16);
                        kvmdupdatertc = rtc11(KVMDRTC1, kvmdupdatertc);
                        if (KVMDRTC1 == 0)
                        {
                            kvmdupdatertc = "00/00/00 00:00";
                        }
                        NoOfTod = Convert.ToInt32(MasterArray[j++], 16);

                        int BillingDate = Convert.ToInt32(MasterArray[j++], 16);

                        string HighresPOH = MasterArray[j++] + MasterArray[j++];
                        float DayloadPOHValueInDec = Int32.Parse(HighresPOH, NumberStyles.HexNumber);
                        int Hour = (int)DayloadPOHValueInDec / 60;
                        int min1 = (int)DayloadPOHValueInDec % 60;
                        string poh = Hour.ToString("00") + ":" + min1.ToString("00");//HghResPOH
                        if (poh == "0:00")
                            poh = "00:00";
                        int TamperCount = Convert.ToInt32(MasterArray[j++] + MasterArray[j++], 16);
                        string eprom = MasterArray[j++];
                        string rtcsat = MasterArray[j++];
                        string bat = MasterArray[j++];
                        string SupportedParaInBin = Convert.ToString(Convert.ToInt32(MasterArray[j++], 16), 2);
                        string pfsign = MasterArray[j++];
                        if (pfsign == "43" && PFValueToUpdate != "1.00")
                        {
                            pfsign = "Lead";
                            pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
                        }
                        if (pfsign == "4C" && PFValueToUpdate != "1.00")
                        {
                            pfsign = "Lag";
                            pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
                        }
                        if (pfsign == "55")
                        {
                            pfsign = "Unity";
                            pfwithsign = PFValueToUpdate + "(" + pfsign + ")";
                        }
                        if (PFValueToUpdate == "-.--")
                        {
                            pfwithsign = "-.--";
                        }
                        if (PFValueToUpdate == "0.00")
                        {
                            pfwithsign = "-.--";
                        }
                        string relaystatus = MasterArray[j++];
                        string sat = "";
                        if (relaystatus == "01")
                        {
                            sat = "Connected";
                        }
                        else
                        {
                            sat = "DisConnected";
                        }
                        Thread.Sleep(200);
                        string freqByte1 = MasterArray[j++];
                        string freqByte2 = MasterArray[j++];
                        string frqByte = freqByte1 + freqByte2;
                        float frqByteinDec = Int32.Parse(frqByte, NumberStyles.HexNumber);
                        float frqByteinupdate1 = frqByteinDec / 10;
                        string frqByteinupdate = frqByteinupdate1.ToString("0.00");
                        string frq = frqByteinupdate;
                        float T1KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float T1KWHValueToUpdate = T1KWHValueInDec / 10000;
                        string T1sKWHValueToUpdate = T1KWHValueToUpdate.ToString("0.0000");
                        float T2KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float T2KWHValueToUpdate = T2KWHValueInDec / 10000;
                        string T2sKWHValueToUpdate = T2KWHValueToUpdate.ToString("0.0000");
                        float T3KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float T3KWHValueToUpdate = T3KWHValueInDec / 10000;
                        string T3sKWHValueToUpdate = T3KWHValueToUpdate.ToString("0.0000");
                        float T4KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float T4KWHValueToUpdate = T4KWHValueInDec / 10000;
                        string T4sKWHValueToUpdate = T4KWHValueToUpdate.ToString("0.0000");
                        float T5KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float T5KWHValueToUpdate = T5KWHValueInDec / 10000;
                        string T5sKWHValueToUpdate = T5KWHValueToUpdate.ToString("0.0000");
                        float T6KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float T6KWHValueToUpdate = T6KWHValueInDec / 10000;
                        string T6sKWHValueToUpdate = T6KWHValueToUpdate.ToString("0.0000");
                        float T7KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float T7KWHValueToUpdate = T7KWHValueInDec / 10000;
                        string T7sKWHValueToUpdate = T7KWHValueToUpdate.ToString("0.0000");
                        float T8KWHValueInDec = Int32.Parse((MasterArray[j++] + MasterArray[j++] + MasterArray[j++] + MasterArray[j++]), NumberStyles.HexNumber);
                        float T8KWHValueToUpdate = T8KWHValueInDec / 10000;
                        string T8sKWHValueToUpdate = T8KWHValueToUpdate.ToString("0.0000");
                        //string Indexz = "Select Count(*) from GeneralTbl";
                        ////c.Open();
                        //cmd = new OleDbCommand(Indexz, con);
                        //Indx = (Int32)cmd.ExecuteScalar();

                        //Indx = Indx + 1;
                        //if (Indx > 1)
                        //{
                        //    string IndexValue11 = "Select [Index] from GeneralTbl order by Index desc";
                        //    OleDbDataAdapter tempdaa = new OleDbDataAdapter(IndexValue11, con);
                        //    DataTable tempdtt = new DataTable();
                        //    tempdaa.Fill(tempdtt);
                        //    string g = tempdtt.Rows[0][0].ToString();
                        //    Indx = int.Parse(g);
                        //    Indx = Indx + 1;
                        //}
                        string lo = "ALLIED-DLMS03";
                        string typ = "APL-sm126";
                        dataGridView1.Columns.Add("", "");
                        DataGridViewColumn column = dataGridView1.Columns[0];
                        column.Width = 300;
                        dataGridView1.Columns.Add("", "");
                        column = dataGridView1.Columns[1];
                        column.Width = 300;
                        dataGridView1.Rows.Add("Meter Serial Number" + "  " + serialno, "Meter RTC"+ "   "+RTC1);
                        newline = true;
                        StrInTextBox =  serialno+"  updated"+" "+"ago";
                        this.Invoke(new EventHandler(DisplayText));
                        StrInTextBox = "";
                        dataGridView1.Rows.Add("Logical Device name" + "  " + lo, "METER TYPE" + "   " + typ);
                        //cmind = Indx;
                        //string IndexValue = "INSERT INTO GeneralTbl ([Index]) VALUES(" + Indx + ")";
                        //cmd = new OleDbCommand(IndexValue, con);
                        //cmd.ExecuteScalar();
                        //IndexValue = "INSERT INTO Instantaneousprofile ([Index]) VALUES(" + Indx + ")";
                        //cmd = new OleDbCommand(IndexValue, con);
                        //cmd.ExecuteScalar();
                        //string query = "UPDATE Instantaneousprofile SET [SERIAL NO]=('" + serialno + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //query = "UPDATE Instantaneousprofile SET [Real Time Clock (Date and Time)]=('" + RTC1 + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Columns.Add("", "");
                        column = dataGridView2.Columns[0];
                        column.Width = 300;
                        dataGridView2.Columns.Add("", "");
                        column = dataGridView2.Columns[1];
                        column.Width = 300;
                        dataGridView2.Columns.Add("", "");
                        column = dataGridView2.Columns[2];
                        column.Width = 300;
                        dataGridView2.Rows.Add("Parameter" + "  ", "OBSIS", "DATA");
                        dataGridView2.Rows.Add("Real Time Clock (Date and Time)" + "  ", "0.1.0.0.0.255" , RTC1);
                        //query = "UPDATE Instantaneousprofile SET [Voltage]=('" + VoltageValueToUpdate1 + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Voltage" + "  ", "0.1.0.0.0.255" , VoltageValueToUpdate1);
                        //query = "UPDATE Instantaneousprofile SET [Phase Current]=('" + PhaseCurrent + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Phase Current" + "  ", "0.1.0.0.0.255" ,PhaseCurrent);
                        //query = "UPDATE Instantaneousprofile SET [Neutral Current]=('" + NeuCurrent + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Neutral Current" + "  ", "0.1.0.0.0.255" , NeuCurrent);
                        //query = "UPDATE Instantaneousprofile SET [Power Factor]=('" + PFValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Power Factor" + "  ", "0.1.0.0.0.255" , PFValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [Frequency]=('" + frq + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Frequency" + "  ", "0.1.0.0.0.255" , frq);
                        //query = "UPDATE Instantaneousprofile SET [Active power]=('" + sKWValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Active power" + "  ", "0.1.0.0.0.255" , sKWValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [Apparent power]=('" + sKVAValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Apparent power" + "  ", "0.1.0.0.0.255", sKVAValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [Cumulative Energy kWh]=('" + sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Cumulative Energy kWh" + "  ", "0.1.0.0.0.255" , sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [Cumulative Energy kVAh]=('" + sKVAHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Cumulative Energy kVAh" + "  ", "0.1.0.0.0.255" , sKVAHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [Maximum Demand - kW]=('" + sMDValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Maximum Demand - kW" + "  ", "0.1.0.0.0.255" , sMDValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [MD kW -Date & Time]=('" + mdupdatertc + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("MD kW -Date & Time" + "  ", "0.1.0.0.0.255" , mdupdatertc);
                        //query = "UPDATE Instantaneousprofile SET [Maximum Demand -  kVA]=('" + sKVMDValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Maximum Demand -  kVA" + "  ", "0.1.0.0.0.255", sKVMDValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [MD kVA  -Date & Time]=('" + kvmdupdatertc + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("MD kVA  -Date & Time" + "  ", "0.1.0.0.0.255" , kvmdupdatertc);
                        //query = "UPDATE Instantaneousprofile SET [POH]=('" + poh + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("POH" + "  ", "0.1.0.0.0.255" , poh);
                        //query = "UPDATE Instantaneousprofile SET [TZ1 kwh]=('" + T1sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("TZ1 kwh" + "  ", "0.1.0.0.0.255" , T1sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [TZ2 kwh]=('" + T2sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("TZ2 kwh" + "  ", "0.1.0.0.0.255" , T2sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [TZ3 kwh]=('" + T3sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("TZ3 kwh" + "  ", "0.1.0.0.0.255" ,  T3sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [TZ4 kwh]=('" + T4sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("TZ4 kwh" + "  ", "0.1.0.0.0.255" + "   " + T4sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [TZ5 kwh]=('" + T5sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("TZ5 kwh" + "  ", "0.1.0.0.0.255" + "   " + T5sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [TZ6 kwh]=('" + T6sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("TZ6 kwh" + "  ", "0.1.0.0.0.255" + "   " + T6sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [TZ7 kwh]=('" + T7sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("TZ7 kwh" + "  ", "0.1.0.0.0.255" + "   " + T7sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [TZ8 kwh]=('" + T8sKWHValueToUpdate + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("TZ8 kwh" + "  ", "0.1.0.0.0.255" + "   " + T8sKWHValueToUpdate);
                        //query = "UPDATE Instantaneousprofile SET [Tamper Count]=('" + TamperCount + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView2.Rows.Add("Tamper Count" + "  ", "0.1.0.0.0.255" + "   " + TamperCount);
                        //query = "UPDATE GeneralTbl SET [MeterSerialNo]=('" + serialno + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //query = "UPDATE GeneralTbl SET [Real Time Clock (Date and Time)]=('" + RTC1 + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //string lo = "ALLIED-DLMS03";
                        //query = "UPDATE GeneralTbl SET [Logical Device name]=('" + lo + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //query = "UPDATE GeneralTbl SET [Demand Period]=('" + MdIp + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        dataGridView1.Rows.Add("Demand Period" + "  " + MdIp, "Profile Period" + "   " + LsIp);
                        //query = "UPDATE GeneralTbl SET [Profile Period]=('" + LsIp + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //query = "UPDATE GeneralTbl SET [MANUFACTURE YEAR]=('" + Mfg + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //string typ = "APL-sm126";
                        //query = "UPDATE GeneralTbl SET [METER TYPE]=('" + typ + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        string raTe = "10-60A";
                        //query = "UPDATE GeneralTbl SET [Meter Rating]=('" + raTe + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                       string cat = "D1";
                        //query = "UPDATE GeneralTbl SET [Category]=('" + cat + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                       dataGridView1.Rows.Add("Meter Rating" + "  " + raTe, "Category" + "   " + cat);
                       string mtre = "Allied Engineering Works Pvt. Ltd.";
                        //query = "UPDATE GeneralTbl SET [MeterDetail]=('" + mtre + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //query = "UPDATE GeneralTbl SET [MeterVersion]=(" + Version + ") WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                       dataGridView1.Rows.Add("MeterDetail" + "  " + mtre, "MeterVersion" + "   " + Version);
                        //string stty = "OK";
                        //query = "UPDATE GeneralTbl SET [EpromStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //query = "UPDATE GeneralTbl SET [RtcStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //query = "UPDATE GeneralTbl SET [BatteryStatus]=('" + stty + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        //query = "UPDATE Instantaneousprofile SET [Location]=('" + sat + "') WHERE [Index]=(" + Indx + ")";
                        //cmd = new OleDbCommand(query, con);
                        //cmd.ExecuteScalar();
                        while (progressBar1.Value != 100)
                        {
                            progressBar1.Value = progressBar1.Value + 5;
                        }
                        MessageBox.Show("Download");
                    
        }
        private void HES_Load(object sender, EventArgs e)
        {
            //if (v3 == "RF")
            //{
            //    button3.Enabled = true;
                
            //}
            //string lo = "ALLIED-DLMS03";
            //string typ = "APL-sm126";
            //dataGridView1.Columns.Add("", "");
            //DataGridViewColumn column = dataGridView1.Columns[0];
            //column.Width = 300;
            //dataGridView1.Columns.Add("", "");
            //column = dataGridView1.Columns[1];
            //column.Width = 300;
            //dataGridView1.Rows.Add("Meter Serial Number" + "  " + serialno, "Meter RTC" + "   " + RTC1);
            //newline = true;
            //StrInTextBox = serialno + "  updated" + " " + "ago";
            //this.Invoke(new EventHandler(DisplayText));
            //StrInTextBox = "";
            //dataGridView1.Rows.Add("Logical Device name" + "  " + lo, "METER TYPE" + "   " + typ);
        }

        private void timer1_Tick(object sender, EventArgs e)
        {
           // datadownload();
            if (stop == false)
            {
                //Thread test = new Thread(datadownload);
                //test.Priority = ThreadPriority.Normal;
                //test.Start();
                //test.Join();
             //   datadownload();
                newdatadownload();
            }

        }
        bool stop = false;
        bool realdata = false;
        private void button1_Click(object sender, EventArgs e)
        {
            stop = true;
        }
        public void relayconnect()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string chckdata = "";
            string ch;
            byte checksum = 0;
            byte[] cmdcov = new byte[0];
            byte[] covercrc = new byte[0];
            int payload = 0;
            covercrc = new byte[11] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, 0x01, 0xCC, 0x00 };
            for (int i = 0; i < covercrc.Length; i++)
            {

                byte chksumdata = (byte)(covercrc[i]);
                checksum = Crc8(checksum, chksumdata);
                ch = checksum.ToString("X");
            }
            cmdcov = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, 0x01, 0xCC, 0x00, checksum };
            // byte[] cmdcov = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x12, 0x01, 0xCC, 0x00, checksum };


            string[] rcvArray = new string[0];
            //if (!serialPort1.IsOpen)
            //    serialPort1.Open();
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardOutBuffer();

            //serialPort1.Write(cmdcov, 0, cmdcov.Length);

            //selectport = serialPort1.PortName;

            //serialPort1.ReadTimeout = 1000;
            tl.Start();
            string ip = "192.168.1.228";
            Int32 pt = Convert.ToInt32("8101");
            IPAddress ipad = IPAddress.Parse(ip);
            //    IPAddress ipad = IPAddress.Parse("192.168.1.171");////jabalpur//
            Int32 prt = pt;

            tc.Client.Send(cmdcov);
            // serialPort1.ReadTimeout = 300;
            //  while (true)
            //  {
            try
            {


                tc.Client.ReceiveTimeout = 10000;
                int rcbyte;


                int hh = tc.Client.Receive(recivbuf);
                //    recivbuf = new byte[0];
                // int jj=  tc.Client.Receive(recivbuf);
                int hh1 = tc.Client.ReceiveBufferSize;
                //  serialPort1.ReadTimeout = 1000;
                // int portdata = serialPort1.ReadByte();
                // string data = int.Parse(portdata.ToString()).ToString("X");
                if (recivbuf.Length > 1 && int.Parse(recivbuf[0].ToString()).ToString("X") == "41")
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }
                        if (rcvArray.Length == 3 && data != "FF")
                        {

                            realdata = true;
                        }
                        if (realdata)
                        {
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 6 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        // else if (chckdata.Length >= 30 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        {

                            realdata = true;
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);

                            rcvArray[rcvArray.Length - 3] = "41";
                            rcvArray[rcvArray.Length - 2] = "45";
                            rcvArray[rcvArray.Length - 1] = "57";

                        }
                        if (rcvArray.Length == 15)
                        {
                            payload = Convert.ToInt32((rcvArray[10]), 16);
                            if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "414557")
                            //  if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "425353")
                            {
                                //  label14.Text = "Cover Open  - " + "    " + "FAILED";
                                MessageBox.Show("Relay Connection Failed");
                                break;
                            }
                            if (rcvArray[11] + rcvArray[12] + rcvArray[13] == "534554")
                            {
                                // label14.Text = "Cover Open  - " + "    " + "PASSED";
                                MessageBox.Show("Relay Connection Passed");

                                break;
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Try Again!!!");
                    //  break;
                }

            }

            catch (Exception o)
            {
                MessageBox.Show("Try Again!!!");
                // break;
            }

            //  }
        }
        public void newrelayconnect()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string chckdata = "";
            string ch;
            byte checksum = 0;
            byte[] cmdcov = new byte[0];
            byte[] covercrc = new byte[0];
            int payload = 0;
            covercrc = new byte[11] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x17, 0x00, 0xCC, 0x00 };
            for (int i = 0; i < covercrc.Length; i++)
            {

                byte chksumdata = (byte)(covercrc[i]);
                checksum = Crc8(checksum, chksumdata);
                ch = checksum.ToString("X");
            }
            cmdcov = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x17, 0x00, 0xCC, 0x00, 0xBC };
            // byte[] cmdcov = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x12, 0x01, 0xCC, 0x00, checksum };


            string[] rcvArray = new string[0];
            //if (!serialPort1.IsOpen)
            //    serialPort1.Open();
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardOutBuffer();

            //serialPort1.Write(cmdcov, 0, cmdcov.Length);

            //selectport = serialPort1.PortName;

            //serialPort1.ReadTimeout = 1000;
            tl.Start();
            string ip = "192.168.1.228";
            Int32 pt = Convert.ToInt32("8101");
            IPAddress ipad = IPAddress.Parse(ip);
            //    IPAddress ipad = IPAddress.Parse("192.168.1.171");////jabalpur//
            Int32 prt = pt;

            tc.Client.Send(cmdcov);
            // serialPort1.ReadTimeout = 300;
            //  while (true)
            //  {
            try
            {


                tc.Client.ReceiveTimeout = 10000;
                int rcbyte;


                int hh = tc.Client.Receive(recivbuf);
                //    recivbuf = new byte[0];
                // int jj=  tc.Client.Receive(recivbuf);
                int hh1 = tc.Client.ReceiveBufferSize;
                //  serialPort1.ReadTimeout = 1000;
                // int portdata = serialPort1.ReadByte();
                // string data = int.Parse(portdata.ToString()).ToString("X");
                if (recivbuf.Length > 1 && int.Parse(recivbuf[0].ToString()).ToString("X") == "41")
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }
                        if (rcvArray.Length == 3 && data != "FF")
                        {

                            realdata = true;
                        }
                        if (realdata)
                        {
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 6 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        // else if (chckdata.Length >= 30 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        {

                            realdata = true;
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);

                            rcvArray[rcvArray.Length - 3] = "41";
                            rcvArray[rcvArray.Length - 2] = "45";
                            rcvArray[rcvArray.Length - 1] = "57";

                        }
                        if (rcvArray.Length == 15)
                        {
                            payload = Convert.ToInt32((rcvArray[10]), 16);
                            if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "414557")
                            //  if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "425353")
                            {
                                //  label14.Text = "Cover Open  - " + "    " + "FAILED";
                                MessageBox.Show("Relay Connection Failed");
                                break;
                            }
                            if (rcvArray[11] + rcvArray[12] + rcvArray[13] == "534554")
                            {
                                // label14.Text = "Cover Open  - " + "    " + "PASSED";
                                MessageBox.Show("Relay Connection Passed");

                                break;
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Try Again!!!");
                    //  break;
                }

            }

            catch (Exception o)
            {
                MessageBox.Show("Try Again!!!");
                // break;
            }

            //  }
        }
        public void relaydisconnect()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string chckdata = "";
            string ch;
            byte checksum = 0;
            byte[] cmdcov = new byte[0];
            byte[] covercrc = new byte[0];
            int payload = 0;
            covercrc = new byte[11] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, 0x01, 0xCC, 0x00 };
            for (int i = 0; i < covercrc.Length; i++)
            {

                byte chksumdata = (byte)(covercrc[i]);
                checksum = Crc8(checksum, chksumdata);
                ch = checksum.ToString("X");
            }
            cmdcov = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x19, 0x01, 0xCC, 0x00, checksum };
            // byte[] cmdcov = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x12, 0x01, 0xCC, 0x00, checksum };


            string[] rcvArray = new string[0];
            //if (!serialPort1.IsOpen)
            //    serialPort1.Open();
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardOutBuffer();

            //serialPort1.Write(cmdcov, 0, cmdcov.Length);

            //selectport = serialPort1.PortName;

            //serialPort1.ReadTimeout = 1000;
            tl.Start();
            string ip = "192.168.1.228";
            Int32 pt = Convert.ToInt32("8101");
            IPAddress ipad = IPAddress.Parse(ip);
            //    IPAddress ipad = IPAddress.Parse("192.168.1.171");////jabalpur//
            Int32 prt = pt;

            tc.Client.Send(cmdcov);
            // serialPort1.ReadTimeout = 300;
            //  while (true)
            // {
            try
            {

                //int portdata = serialPort1.ReadByte();
                //string data = int.Parse(portdata.ToString()).ToString("X");
                tc.Client.ReceiveTimeout = 10000;
                int rcbyte;


                int hh = tc.Client.Receive(recivbuf);
                //   tc.Client.Receive(recivbuf);
                int hh1 = tc.Client.ReceiveBufferSize;
                //  serialPort1.ReadTimeout = 1000;
                // int portdata = serialPort1.ReadByte();
                // string data = int.Parse(portdata.ToString()).ToString("X");
                if (recivbuf.Length > 1 && int.Parse(recivbuf[0].ToString()).ToString("X") == "41")
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }
                        if (rcvArray.Length == 3 && data != "FF")
                        {

                            realdata = true;
                        }
                        if (realdata)
                        {
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 6 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        // else if (chckdata.Length >= 30 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        {

                            realdata = true;
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);

                            rcvArray[rcvArray.Length - 3] = "41";
                            rcvArray[rcvArray.Length - 2] = "45";
                            rcvArray[rcvArray.Length - 1] = "57";

                        }
                        if (rcvArray.Length == 15)
                        {
                            payload = Convert.ToInt32((rcvArray[10]), 16);
                            if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "414557")
                            //  if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "425353")
                            {
                                //  label14.Text = "Cover Open  - " + "    " + "FAILED";
                                MessageBox.Show("Relay Connection Failed");
                                break;

                            }
                            if (rcvArray[11] + rcvArray[12] + rcvArray[13] == "534554")
                            {
                                // label14.Text = "Cover Open  - " + "    " + "PASSED";
                                MessageBox.Show("Relay Connection Passed");

                                break;
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Try Again!!!");
                    // break;
                }

            }

            catch (Exception o)
            {
                MessageBox.Show("Try Again!!!");
                //  break;
            }

            // }
        }
        public void newrelaydisconnect()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string chckdata = "";
            string ch;
            byte checksum = 0;
            byte[] cmdcov = new byte[0];
            byte[] covercrc = new byte[0];
            int payload = 0;
            covercrc = new byte[11] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, 0x00, 0xCC, 0x00 };
            for (int i = 0; i < covercrc.Length; i++)
            {

                byte chksumdata = (byte)(covercrc[i]);
                checksum = Crc8(checksum, chksumdata);
                ch = checksum.ToString("X");
            }
            cmdcov = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, 0x00, 0xCC, 0x00, 0xBD };
            // byte[] cmdcov = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x12, 0x01, 0xCC, 0x00, checksum };


            string[] rcvArray = new string[0];
            //if (!serialPort1.IsOpen)
            //    serialPort1.Open();
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardOutBuffer();

            //serialPort1.Write(cmdcov, 0, cmdcov.Length);

            //selectport = serialPort1.PortName;

            //serialPort1.ReadTimeout = 1000;
            tl.Start();
            string ip = "192.168.1.228";
            Int32 pt = Convert.ToInt32("8101");
            IPAddress ipad = IPAddress.Parse(ip);
            //    IPAddress ipad = IPAddress.Parse("192.168.1.171");////jabalpur//
            Int32 prt = pt;

            tc.Client.Send(cmdcov);
            // serialPort1.ReadTimeout = 300;
            //  while (true)
            // {
            try
            {

                //int portdata = serialPort1.ReadByte();
                //string data = int.Parse(portdata.ToString()).ToString("X");
                tc.Client.ReceiveTimeout = 10000;
                int rcbyte;


                int hh = tc.Client.Receive(recivbuf);
                //   tc.Client.Receive(recivbuf);
                int hh1 = tc.Client.ReceiveBufferSize;
                //  serialPort1.ReadTimeout = 1000;
                // int portdata = serialPort1.ReadByte();
                // string data = int.Parse(portdata.ToString()).ToString("X");
                if (recivbuf.Length > 1 && int.Parse(recivbuf[0].ToString()).ToString("X") == "41")
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }
                        if (rcvArray.Length == 3 && data != "FF")
                        {

                            realdata = true;
                        }
                        if (realdata)
                        {
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 6 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        // else if (chckdata.Length >= 30 && chckdata.Substring(chckdata.Length - 6, 6) == "414557")
                        {

                            realdata = true;
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);

                            rcvArray[rcvArray.Length - 3] = "41";
                            rcvArray[rcvArray.Length - 2] = "45";
                            rcvArray[rcvArray.Length - 1] = "57";

                        }
                        if (rcvArray.Length == 15)
                        {
                            payload = Convert.ToInt32((rcvArray[10]), 16);
                            if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "414557")
                            //  if (rcvArray[0] + rcvArray[1] + rcvArray[2] != "425353")
                            {
                                //  label14.Text = "Cover Open  - " + "    " + "FAILED";
                                MessageBox.Show("Relay Connection Failed");
                                break;

                            }
                            if (rcvArray[11] + rcvArray[12] + rcvArray[13] == "534554")
                            {
                                // label14.Text = "Cover Open  - " + "    " + "PASSED";
                                MessageBox.Show("Relay Connection Passed");

                                break;
                            }
                        }
                    }
                }
                else
                {
                    MessageBox.Show("Try Again!!!");
                    // break;
                }

            }

            catch (Exception o)
            {
                MessageBox.Show("Try Again!!!");
                //  break;
            }

            // }
        }
       
        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (v3 == "GSM")
            {
                if (tc.Connected != true)
                {
                    ListenDataJBl();
                }

                if (comboBox2.SelectedIndex == 0)
                {
                    newrelayconnect();
                }
                else if (comboBox2.SelectedIndex == 1)
                {
                    newrelaydisconnect();
                }
            }
            else
            {
                if (comboBox2.SelectedIndex == 0)
                {
                   // newrelayconnect();
                    rfrelayconnect();
                    
                }
                else if (comboBox2.SelectedIndex == 1)
                {
                  //  newrelaydisconnect();
                    rfrelaydisconnect();
                }
            }
        }
        public void rfrelaydisconnect()
        {
            byte PacketNo = 0x00;
            // byte TotalPacket = 0x00;

            int checksum = 0;
            byte[] g = new byte[11] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, PacketNo, 0xCC, 0x00 };
            for (int i = 0; i < g.Length; i++)
            {
                // int chksumdata = (int.Parse(g[i], NumberStyles.HexNumber));
                byte chksumdata = (byte)(g[i]);
                checksum = checksum + (chksumdata);
            }

            checksum = ((byte)checksum) & 0xFF;
            byte chsum = (byte)checksum;
            byte[] gncmd = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x18, PacketNo, 0xCC, 0x00, (byte)checksum };
            string[] rcvArray = new string[0];
            int payload = 0;
            serialPort1.PortName = v1;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(gncmd, 0, gncmd.Length);
         
            System.Threading.Thread.Sleep(2000);
            int numb3 = serialPort1.BytesToRead;
            chckdata = "";
            while (true)
            {
                try
                {
                 //   serialPort1.ReadTimeout = 2000;
                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    chckdata = chckdata + data;
                    if (chckdata.Length / 2 == numb3)
                    {
                        serialPort1.Close();
                        MessageBox.Show("Relay Disconnect Successfully..!!!!");
                        break;
                    }
                }
                catch
                {
                    serialPort1.Close();
                    break;
                }

            }
        }
        int numb2;
        public void rfrelayconnect()
        {
            byte PacketNo = 0x00;
            byte TotalPacket = 0x00;
            numb2 = 0;

            int checksum = 0;
            byte[] g = new byte[11] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x17, PacketNo, 0xCC, 0x00 };
            for (int i = 0; i < g.Length; i++)
            {
                // int chksumdata = (int.Parse(g[i], NumberStyles.HexNumber));
                byte chksumdata = (byte)(g[i]);
                checksum = checksum + (chksumdata);
            }

            checksum = ((byte)checksum) & 0xFF;
            byte chsum = (byte)checksum;
            byte[] gncmd = new byte[12] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x17, PacketNo, 0xCC, 0x00, (byte)checksum };
            string[] rcvArray = new string[0];
            int payload = 0;
            serialPort1.PortName = v1;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(gncmd, 0, gncmd.Length);
            // System.Threading.Thread.Sleep(500);
             numb2 = serialPort1.BytesToRead;
              System.Threading.Thread.Sleep(2000);
            chckdata = "";
            numb2 = serialPort1.BytesToRead;

            while (true)
            {
                try
                {
                  //  serialPort1.ReadTimeout = 1000;
                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    chckdata = chckdata + data;
                    if (chckdata.Length / 2 == numb2)
                    {
                        serialPort1.Close();
                        MessageBox.Show("Relay Connect Successfully..!!!!");
                        break;
                    }
                }
                catch
                {
                    serialPort1.Close();
                    break;
                }

            }
        }
        String[] s1 = new String[0];
        bool VAR = false;
        String aa = "";
        string scanid = "";
        bool bytecount = false;
        string chckdata = "";
        string[] pvt = new string[0];
        string c = "";
        private void button3_Click(object sender, EventArgs e)
        {
            chckdata = "";
            serialPort1.BaudRate = int.Parse("115200");
            serialPort1.PortName = v1;
            if (serialPort1.IsOpen)
                serialPort1.Close();
            serialPort1.Open();

            byte[] byteArray = new byte[] { (byte)83, (byte)67, (byte)65, (byte)78 };
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaudRate = int.Parse("115200");
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(byteArray, 0, byteArray.Length);
            //
            System.Threading.Thread.Sleep(200);
            int numb = serialPort1.BytesToRead;
            while (true)
            {
                try
                {
                    serialPort1.ReadTimeout = 2000;
                    int portdata = serialPort1.ReadByte();


                    string data = int.Parse(portdata.ToString()).ToString("X");

                    if (data.Length == 1)
                        data = "0" + data;
                    int bb = Convert.ToInt32(data, 16);
                    if (bb == 10)
                    {
                        bb = 58;
                        //char c = (char)bb;
                        //chckdata = chckdata + c.ToString();
                    }
                    char c = (char)bb;
                    chckdata = chckdata + c.ToString();
                    if (chckdata.Length == numb)
                    {
                        chckdata = chckdata.Remove(0, 6);
                        pvt = chckdata.Split(':');
                       
                        VAR = true;

                        if (pvt.Length > 5)
                        {
                            comboBox3.Visible = true;
                            newline = true;
                            StrInTextBox = "";
                            StrInTextBox = "2 meters present in Circle";
                            this.Invoke(new EventHandler(DisplayText));
                            StrInTextBox = "";

                            newline = true;
                            StrInTextBox = "";
                            StrInTextBox = pvt[0] + ":" + pvt[1] + ":" + pvt[2] + ":" + pvt[3];
                            this.Invoke(new EventHandler(DisplayText));
                            StrInTextBox = "";
                            newline = true;
                            StrInTextBox = "";
                            StrInTextBox = pvt[5] + ":" + pvt[6] + ":" + pvt[7] + ":" + pvt[8];
                            this.Invoke(new EventHandler(DisplayText));
                            StrInTextBox = "";
                            string id1 = pvt[0] + ":" + pvt[1] + ":" + pvt[2] + ":" + pvt[3];
                            string id2 = pvt[5] + ":" + pvt[6] + ":" + pvt[7] + ":" + pvt[8];

                           
                            comboBox3.Items.Add(id1);
                            comboBox3.Items.Add(id2);
                        }
                        else
                        {
                            comboBox3.Visible = true;
                            newline = true;
                            StrInTextBox = "";
                            StrInTextBox = "1 meters present in Circle";
                            this.Invoke(new EventHandler(DisplayText));
                            StrInTextBox = "";

                            newline = true;
                            StrInTextBox = "";
                            StrInTextBox = pvt[0] + ":" + pvt[1] + ":" + pvt[2] + ":" + pvt[3];
                            string id1 = pvt[0] + ":" + pvt[1] + ":" + pvt[2] + ":" + pvt[3];
                           // string id2 = pvt[4] + ":" + pvt[5] + ":" + pvt[6] + ":" + pvt[7];

                            this.Invoke(new EventHandler(DisplayText));
                            StrInTextBox = "";
                            comboBox3.Items.Add(id1);
                           // comboBox3.Items.Add(id2);
                        }
                        newline = true;
                        StrInTextBox = "";
                        StrInTextBox = "Scan Successful";
                        this.Invoke(new EventHandler(DisplayText));
                        StrInTextBox = "";
                        serialPort1.Close();
                       // connectrf();
                       // MessageBox.Show("Scan Successful");
                        break;
                    }
                }
                catch
                {
                    newline = true;
                    StrInTextBox = "";
                    StrInTextBox = "Scan Failed plz try again!!!";
                    this.Invoke(new EventHandler(DisplayText));
                    StrInTextBox = "";
                    serialPort1.Close();
                    break;

                }
            }
        }
        public void connectrf()
        {
            // if (VAR == true)
            //{
            string[] nwpvt = new string[0];
            string vall= comboBox3.SelectedItem.ToString();
            nwpvt = vall.Split(':');
            for (int i = 0; i < nwpvt.Length; i++)
                {
                    string b = pvt[i].ToString();
                    int len = b.Length;
                    if (len < 4)
                    {
                        int diff = 4 - len;
                        for (int ii = 0; ii < diff; ii++)
                        {
                            c = "0" + b;
                        }
                        pvt[i] = c;

                    }
                }
                string b1 = pvt[0].Substring(0, 2);
                byte bb1 = (byte)(Int32.Parse(b1,NumberStyles.HexNumber));
                string b2 = (pvt[0].Substring(2, 2));
                byte bb2 = (byte)(Int32.Parse(b2, NumberStyles.HexNumber));
                string b3 = (pvt[1].Substring(0, 2));
                byte bb3 = (byte)(Int32.Parse(b3, NumberStyles.HexNumber));
                string b4 = (pvt[1].Substring(2, 2));
                byte bb4 = (byte)(Int32.Parse(b4, NumberStyles.HexNumber));
                string b5 = (pvt[2].Substring(0, 2));
                byte bb5 = (byte)(Int32.Parse(b5, NumberStyles.HexNumber));
                string b6 = (pvt[2].Substring(2, 2));
                byte bb6 = (byte)(Int32.Parse(b6, NumberStyles.HexNumber));
                string b7 = (pvt[3].Substring(0, 2));
                byte bb7 = (byte)(Int32.Parse(b7, NumberStyles.HexNumber));
                string b8 = (pvt[3].Substring(2, 2));
                byte bb8 = (byte)(Int32.Parse(b8, NumberStyles.HexNumber));
                byte[] byteArray1 = new byte[] { 0X4D, 0X41, 0X31, 0X23, bb1, bb2, bb3, bb4, bb5, bb6,bb7,bb8};
                serialPort1.PortName = v1;
                serialPort1.BaudRate = int.Parse("115200");
                if (!serialPort1.IsOpen)
                    serialPort1.Open();
               
                serialPort1.BaseStream.Flush();
                serialPort1.DiscardInBuffer();
                serialPort1.DiscardOutBuffer();
                serialPort1.Write(byteArray1, 0, byteArray1.Length);
                System.Threading.Thread.Sleep(200);
                serialPort1.ReadTimeout = 1000;
                int numb1 = serialPort1.BytesToRead;
                chckdata = "";
                while (true)
                {
                    try
                    {
                        int portdata = serialPort1.ReadByte();
                        string data = int.Parse(portdata.ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        chckdata = chckdata + data;
                        if (chckdata.Length/2 == numb1)
                        {
                           // MessageBox.Show("Connect Successfully..!!!!");
                            serialPort1.Close();
                            newline = true;
                            StrInTextBox = "";
                            StrInTextBox = "Connect Successfully..!!!!";
                            this.Invoke(new EventHandler(DisplayText));
                            StrInTextBox = "";
                            break;
                        }
                     
                    }
                    catch
                    {
                       // MessageBox.Show("Please Try Again..!!!!");
                        serialPort1.Close();
                        newline = true;
                        StrInTextBox = "";
                        StrInTextBox = "Connect Failed..!!!!";
                        this.Invoke(new EventHandler(DisplayText));
                        StrInTextBox = "";
                        break;
                    }
                }
            //}
            //else
            //{
                serialPort1.Close();
               // MessageBox.Show("Please Try Again..!!!!!");
           // }
        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox3.SelectedIndex != -1)
            {
                connectrf();
            }
        }

        private void button4_Click(object sender, EventArgs e)
        {
            if (comboBox1.SelectedIndex == 1)
            {
                Thread tid1 = new Thread(new ThreadStart(ListenData));


                tid1.Start();
            }
        }
        public string dtatype(string obsdta, string codeobsis)
        {
            if (datatype11 == "TAG_BOOLEAN")
            {
                FieldData = "";
                //int lln = 4;
                obslen = 4;
                //Int32 dtpelen = (Int32.Parse(obsdta.Substring(2, 2), NumberStyles.HexNumber));
                //for (int qe = 0; qe < dtpelen; qe++)
                //{
                FieldData = FieldData + (obsdta.Substring(2, 2));
                //    VarCountr = VarCountr + 1;
                //    lln = lln + 2;
                //    obslen = obslen + 2;
                //}
                FieldData = "03" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            if (datatype11 == "TAG_BITSTRING")
            {
                FieldData = "";
                int lln = 6;
                obslen = 6;
                Int32 dtpelen = (Int32.Parse(obsdta.Substring(2, 2), NumberStyles.HexNumber));
                dtpelen = 16;
                for (int qe = 0; qe < dtpelen; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(lln, 2));
                    VarCountr = VarCountr + 1;
                    lln = lln + 2;
                    obslen = obslen + 2;
                }
                FieldData = "04" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            if (datatype11 == "TAG_OCTET_STRING")
            {
                FieldData = "";
                int lln = 4;
                obslen = 4;
                Int32 dtpelen = (Int32.Parse(obsdta.Substring(2, 2), NumberStyles.HexNumber));
                for (int qe = 0; qe < dtpelen; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(lln, 2));
                    VarCountr = VarCountr + 1;
                    lln = lln + 2;
                    obslen = obslen + 2;
                }
                FieldData = "09" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            if (datatype11 == "TAG_VISIBLE_STRING")
            {
                FieldData = "";
                int lln = 4;
                obslen = 4;
                Int32 dtpelen = (Int32.Parse(obsdta.Substring(2, 2), NumberStyles.HexNumber));
                for (int qe = 0; qe < dtpelen; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(lln, 2));
                    VarCountr = VarCountr + 1;
                    lln = lln + 2;
                    obslen = obslen + 2;
                }
                FieldData = "0A" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }

            else if (datatype11 == "TAG_INT32")
            {

                FieldData = "";

                obslen = 2;
                for (int qe = 0; qe < 4; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "05" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_UINT32")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 4; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "06" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }

            else if (datatype11 == "TAG_INT8")
            {

                obslen = 2;
                FieldData = "";
                Int32 dtpelen = (Int32.Parse(obsdta.Substring(2, 2), NumberStyles.HexNumber));
                for (int qe = 0; qe < 1; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "0F" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;

            }
            else if (datatype11 == "TAG_INT16")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 2; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "10" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_UINT8")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 1; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "11" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_STRUCTURE")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 1; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "02" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_UINT16")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 2; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "12" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_INT64")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 8; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "14" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_UINT64")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 8; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "15" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_FLOAT32")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 4; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "17" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_FLOAT64")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 8; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "18" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }

            else if (datatype11 == "TAG_DATETIME")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 12; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "19" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_DATE")
            {

                FieldData = "";
                obslen = 2;

                for (int qe = 0; qe < 5; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "1A" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            else if (datatype11 == "TAG_TIME")
            {

                obslen = 2;
                FieldData = "";

                for (int qe = 0; qe < 4; qe++)
                {
                    FieldData = FieldData + (obsdta.Substring(obslen, 2));
                    VarCountr = VarCountr + 1;
                    obslen = obslen + 2;
                }
                FieldData = "1B" + FieldData;
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            codeobsis = dataAscii;
            return codeobsis;
        }
        string rt = "";
        public void ConvertForAllDatatype(string data)
        {
            try
            {
                DatainDec = new string[0];
                string conversion;
                string chtype = FieldData.Substring(0, 2);
                FieldData = FieldData.Remove(0, 2);
                if (chtype == "09")
                {
                    for (int m = 0; m < FieldData.Length; m = m + 2)
                    {
                        conversion = FieldData.Substring(m, 2);
                        if (conversion == "20" && data == "MeterSerialNo")
                        {

                        }
                        else
                        {
                            Array.Resize(ref DatainDec, DatainDec.Length + 1);
                            DatainDec[DatainDec.Length - 1] = (Convert.ToChar(Convert.ToInt32(conversion, 16))).ToString();
                        }
                    }
                    for (int x = 0; x < DatainDec.Length; x++)
                    {
                        dataAscii = dataAscii + DatainDec[x];
                    }

                    if (DataFieldName != "" && dataAscii != "")
                    {
                        //mtrno = dataAscii;
                        //FieldData = "";
                        //DataFieldName = "";

                        //data = "";

                        //conversion = "";

                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                    }
                }
                else if (chtype == "0A")
                {
                    for (int m = 0; m < FieldData.Length; m = m + 2)
                    {
                        conversion = FieldData.Substring(m, 2);
                        if (conversion == "20" && data == "MeterSerialNo")
                        {

                        }
                        else
                        {
                            Array.Resize(ref DatainDec, DatainDec.Length + 1);
                            DatainDec[DatainDec.Length - 1] = (Convert.ToChar(Convert.ToInt32(conversion, 16))).ToString();
                        }
                    }
                    for (int x = 0; x < DatainDec.Length; x++)
                    {
                        dataAscii = dataAscii + DatainDec[x];
                    }

                    if (DataFieldName != "" && dataAscii != "")
                    {
                        //  mtrno = dataAscii;
                        //FieldData = "";
                        //DataFieldName = "";

                        //data = "";

                        //conversion = "";

                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                    }
                }
                else if (chtype == "05")
                {
                    conversion = FieldData;
                    Int32 num = Int32.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    // // float f = BitConverter.ToSingle(floatVals, 0);
                    ////  float g = BitConverter.ToSingle(floatVals, 0);
                    //  Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //  DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    // string datadecomal = DatainDec[0];
                }
                else if (chtype == "06")
                {
                    conversion = FieldData;
                    UInt32 num = UInt32.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    //float f = BitConverter.ToSingle(floatVals, 0);
                    //float g = BitConverter.ToSingle(floatVals, 0);
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    // string datadecomal = DatainDec[0];
                }
                else if (chtype == "0F")
                {
                    conversion = FieldData;
                    int num = int.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    //float f = BitConverter.ToSingle(floatVals, 0);
                    //float g = BitConverter.ToSingle(floatVals, 0);
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    //  string datadecomal = DatainDec[0];
                }
                else if (chtype == "10")
                {
                    conversion = FieldData;
                    Int16 num = Int16.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    //float f = BitConverter.ToSingle(floatVals, 0);
                    //float g = BitConverter.ToSingle(floatVals, 0);
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    // string datadecomal = DatainDec[0];
                }
                else if (chtype == "11")
                {
                    conversion = FieldData;
                    uint num = uint.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    //float f = BitConverter.ToSingle(floatVals, 0);
                    //float g = BitConverter.ToSingle(floatVals, 0);
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    // string datadecomal = DatainDec[0];
                }
                else if (chtype == "03")
                {
                    conversion = FieldData;
                    //uint num = uint.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);
                    dataAscii = conversion.ToString();
                    //byte[] floatVals = BitConverter.GetBytes(num);
                    //float f = BitConverter.ToSingle(floatVals, 0);
                    //float g = BitConverter.ToSingle(floatVals, 0);
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (f).ToString();
                    // dataAscii = (num).ToString();
                    // string datadecomal = DatainDec[0];
                }
                else if (chtype == "12")
                {
                    conversion = FieldData;
                    UInt16 num = UInt16.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    //float f = BitConverter.ToSingle(floatVals, 0);
                    //float g = BitConverter.ToSingle(floatVals, 0);
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    //  string datadecomal = DatainDec[0];
                }
                else if (chtype == "14")
                {
                    conversion = FieldData;
                    Int64 num = Int64.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    //float f = BitConverter.ToSingle(floatVals, 0);
                    //float g = BitConverter.ToSingle(floatVals, 0);
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    //  string datadecomal = DatainDec[0];
                }
                else if (chtype == "15")
                {
                    conversion = FieldData;
                    UInt64 num = UInt64.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    //float f = BitConverter.ToSingle(floatVals, 0);
                    //float g = BitConverter.ToSingle(floatVals, 0);
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    //  string datadecomal = DatainDec[0];
                }
                else if (chtype == "17")
                {
                    conversion = FieldData;
                    UInt64 num = UInt64.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);
                    byte[] floatVals = BitConverter.GetBytes(num);
                    float f = BitConverter.ToSingle(floatVals, 0);
                    float g = BitConverter.ToSingle(floatVals, 0);
                    Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = (num).ToString();
                    dataAscii = (f).ToString();
                    string datadecomal = DatainDec[0];
                }
                else if (chtype == "18")
                {
                    conversion = FieldData;
                    UInt64 num = UInt64.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    float f = BitConverter.ToSingle(floatVals, 0);
                    float g = BitConverter.ToSingle(floatVals, 0);
                    Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    DatainDec[DatainDec.Length - 1] = (f).ToString();
                    // dataAscii = (num).ToString();
                    dataAscii = (f).ToString();
                    string datadecomal = DatainDec[0];
                }
                if ((data == "Real Time Clock (Date and Time)" || data == "BILLING Date" || data == "PUSHRTC") && (chtype == "19" || chtype == "09"))
                {
                    DatainDec = new string[0];
                    for (int j = 0; j < FieldData.Length; j = j + 2)
                    {
                        if (j == 0)
                        {
                            conversion = FieldData.Substring(j, 4);
                            Array.Resize(ref DatainDec, DatainDec.Length + 1);
                            DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                        }
                        else if (j == 4)
                        {

                            conversion = FieldData.Substring(j, 2);
                            Array.Resize(ref DatainDec, DatainDec.Length + 1);
                            DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                        }
                        else
                        {
                            conversion = FieldData.Substring(j, 2);
                            Array.Resize(ref DatainDec, DatainDec.Length + 1);
                            DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                        }
                    }
                    string yearbyt = DatainDec[0];
                    if (yearbyt.Length == 1)
                    { yearbyt = "0" + yearbyt; }
                    if (yearbyt == "255" || yearbyt == "65535")
                    {
                        yearbyt = "00";
                    }
                    string mnthbyt = DatainDec[2];
                    if (mnthbyt.Length == 1)
                    { mnthbyt = "0" + mnthbyt; }
                    if (mnthbyt == "255")
                    {
                        mnthbyt = "00";
                    }
                    string datebyt = DatainDec[3];
                    if (datebyt.Length == 1)
                    { datebyt = "0" + datebyt; }
                    if (datebyt == "255")
                    {
                        datebyt = "00";
                    }
                    string weekdaybyt = DatainDec[4];
                    string hour = DatainDec[5];
                    if (hour.Length == 1)
                    { hour = "0" + hour; }
                    if (hour == "255")
                    {
                        hour = "00";
                    }
                    string minutebyt = DatainDec[6];
                    if (minutebyt.Length == 1)
                    { minutebyt = "0" + minutebyt; }
                    if (minutebyt == "255")
                    {
                        minutebyt = "00";
                    }
                    string secbyt = DatainDec[7];
                    if (secbyt.Length == 1)
                    { secbyt = "0" + secbyt; }
                    if (secbyt == "255")
                    {
                        secbyt = "00";
                    }
                    if (weekdaybyt == "7")
                    {
                        weekdayshow = "";
                    }
                    if (weekdaybyt == "1")
                    {
                        weekdayshow = "";
                    }
                    if (weekdaybyt == "2")
                    {
                        weekdayshow = "";
                    }
                    if (weekdaybyt == "3")
                    {
                        weekdayshow = "";
                    }
                    if (weekdaybyt == "4")
                    {
                        weekdayshow = "";
                    }
                    if (weekdaybyt == "5")
                    {
                        weekdayshow = "";
                    }
                    if (weekdaybyt == "6")
                    {
                        weekdayshow = "";
                    }
                    if (weekdaybyt == "255")
                    {

                    }
                    string RTCtoUpdate = "";
                    if (mnthbyt != "N/A" && minutebyt != "N/A" && datebyt != "N/A" && secbyt != "N/A")
                    {
                        RTCtoUpdate = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + ":" + secbyt + weekdayshow;
                        //dataAscii = RTCtoUpdate;
                        if (datebyt == "00" && mnthbyt == "00")
                        {
                            yearbyt = "0000";
                        }
                        if (RTCtoUpdate != "00/00/2000" || RTCtoUpdate != "00/00/2000 00:00:00")
                        {
                            dataAscii = RTCtoUpdate;
                        }
                        else
                        {
                            dataAscii = "00/00/0000" + " " + "00:00";
                            RTCtoUpdate = dataAscii;
                        }
                    }
                    else
                    {
                        dataAscii = "00/00/0000" + " " + "00:00";
                        RTCtoUpdate = dataAscii;
                    }
                    //string RTCtoUpdate = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + weekdayshow;
                    //dataAscii = RTCtoUpdate;
                    //    sb.Clear();
                    //   sb.Append(RTCtoUpdate);
                    if (DataFieldName != "" && RTCtoUpdate != "")
                    {
                        if (data == "Real Time Clock (Date and Time)")
                        {
                            rt = RTCtoUpdate;
                        }
                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                        yearbyt = "";
                        mnthbyt = "";
                        datebyt = "";
                        weekdayshow = "";
                        hour = "";
                        minutebyt = "";
                        secbyt = "";
                        weekdaybyt = "";
                    }
                }

                else if (data == "Active power" || data == "APPARENT POWER(KVA)" || data == "REACTIVE POWER(Kvar)" || data == "CUMM ENERGY KVARH LEAD" || data == "CUMM ENERGY KVARH LAG" || data == "Avg CURRENT(Ir)" || data == "Avg CURRENT(Iy)" || data == "Avg CURRENT(Ib)" || data == "CURRENT(Ir)" || data == "CURRENT(Iy)" || data == "CURRENT(Ib)" || data == "Avg VOLTAGE(Vr)" || data == "Avg VOLTAGE(Vy)" || data == "Avg VOLTAGE(Vb)" || data == "VOLTAGE(Vr)" || data == "MinVolatge" || data == "VOLTAGE(Vy)" || data == "VOLTAGE(Vb)" || data == "SIGNED PF(B-PHASE)" || data == "SIGNED PF(R-PHASE)" || data == "SIGNED PF(Y-PHASE)" || data == "INSTANT 3-PHASE PF" || data == "Phase Current" || data == "Active ccurrent" || data == "Neutral Current" || data == "Frequency" || data == "Block Kwh" || data == "Block energy Kvarh-lag" || data == "Block energy Kvarh-lead" || data == "kWh" || data == "kWh(Export)" || data == "TZ1 kwh" || data == "TZ2 kwh" || data == "TZ3 kwh" || data == "TZ4 kwh" || data == "TZ5 kwh" || data == "TZ6 kwh" || data == "TZ7 kwh" || data == "TZ8 kwh" || data == "Block Kvah" || data == "kVAh" || data == "kVAh(Export)" || data == "TZ1 kvah" || data == "TZ2 kvah" || data == "TZ3 kvah" || data == "TZ4 kvah" || data == "TZ5 kvah" || data == "TZ6 kvah" || data == "TZ7 kvah" || data == "TZ8 kvah" || data == "Power Factor" || data == "Apparent power" || data == "Voltage" || data == "Average Voltage" || data == "BP Average power factor" || data == "Tamper Count" || data == "Billing Count" || data == "Programing Count" || data == "CURRENT TAMP EVENT" || data == "POWER TAMPER EVENT" || data == "TRANSACTION TAMP EVENT" || data == "OTHER TAMPER EVENT" || data == "NONROLLOVER TAMP EVENT" || data == "VOLTAGE TAMP PROFILE" || data == "POH" || data == "POH(BPh)" || data == "POH(YPh)" || data == "POH(RPh)")
                {
                    if (data == "Power Factor" || data == "Active power" || data == "Apparent power" || data == "APPARENT POWER(KVA)" || data == "REACTIVE POWER(Kvar)" || data == "SIGNED PF(B-PHASE)" || data == "SIGNED PF(R-PHASE)" || data == "SIGNED PF(Y-PHASE)" || data == "INSTANT 3-PHASE PF")
                    {
                        if (data == "Power Factor" || data == "SIGNED PF(B-PHASE)" || data == "SIGNED PF(R-PHASE)" || data == "SIGNED PF(Y-PHASE)" || data == "INSTANT 3-PHASE PF")
                        {

                        }
                    }
                    else
                    {
                        if (data == "POH(BPh)" || data == "POH(YPh)" || data == "POH(RPh)")
                        {
                            //uint num = uint.Parse(FieldData, System.Globalization.NumberStyles.AllowHexSpecifier);


                            //string datpoh = num.ToString();
                            ////  conversion = FieldData;
                            string rphpon = dataAscii;
                            float DayloadPOHValueInDec1 = float.Parse(rphpon);
                            int poHour = (int)DayloadPOHValueInDec1 / 60;
                            int pomin1 = (int)DayloadPOHValueInDec1 % 60;
                            string rpohbill = poHour.ToString("00") + ":" + pomin1.ToString("00");//HghResPOH
                            if (rpohbill == "0:00")
                                rpohbill = "00:00";
                            dataAscii = rpohbill;
                        }
                        else
                        {

                        }
                    }
                }
                else if (data == "CL DEVICE NAME" || data == "Calender" || data == "Week" || data == "MeterSerialNo" || data == "MeterDetail" || data == "DEVICE ID" || data == "ACTIVITY CALENDER" || data == "Logical Device name" || data == "Meter Rating" || data == "Category" || data == "MeterVersion")
                {
                    if (data == "MeterSerialNo" || data == "SERIAL NO" || data == "Calender" || data == "Week" || data == "MeterDetail" || data == "DEVICE ID" || data == "Logical Device name" || data == "Meter Rating" || data == "Category" || data == "MeterVersion")
                    {


                        if (DataFieldName != "" && dataAscii != "")
                        {

                            FieldData = "";
                            DataFieldName = "";
                            //   dataAscii = "";
                            data = "";
                            //se.Clear();
                            //sb.Clear();
                            //c.Close();
                            conversion = "";

                            Array.Clear(DatainDec, 0, DatainDec.Length);
                            DatainDec = new string[0];
                        }
                    }
                    else
                    {

                        if (DataFieldName != "" && dataAscii != "")
                        {

                            FieldData = "";
                            DataFieldName = "";
                            //   dataAscii = "";
                            data = "";
                            //se.Clear();
                            //sb.Clear();
                            //c.Close();
                            conversion = "";
                            Array.Clear(DatainDec, 0, DatainDec.Length);
                            DatainDec = new string[0];
                        }
                    }
                }
                else if (data == "Real Time Clock (Date and Time)" || data == "kW time" || data.Contains("MD kW -Date & Time") || data.Contains("kW -Date & Time") || data.Contains("kVA  -Date & Time") || data.Contains("Maximum Demand - kW") || data.Contains("kVA time") || data.Contains("kVA") || data.Contains("MD kVA  -Date & Time") || data.Contains("Maximum Demand -  kVA") || data == "BILLING PERIOD COUNTER" || data == "Demand Period" || data == "Profile Period" || data == "PROFILE CAPTURE PERIOD" || data == "CT RATIO" || data == "PT RATIO" || data == "Total power on time" || data.Contains("kwh") || data.Contains("kvah") || data.Contains("kwh(Export)") || data.Contains("kvah(Export)") || data.Contains("kW") || data.Contains("kW time") || data.Contains("ENTRY"))
                {
                    //  if (data.Contains("kW time") && FieldData.Length != 8 || data.Contains("kVA") && FieldData.Length != 8 || data == "Real Time Clock (Date and Time)" || data == "kVA time" || data == "Total power on time" && FieldData.Length != 8)

                    if ((data.Contains("kW time") || data.Contains("MD kW -Date & Time") || data.Contains("kW -Date & Time") || data.Contains("kVA  -Date & Time") || data == "Real Time Clock (Date and Time)" || data == "kVA time" || data.Contains("kVA time") || data.Contains("MD kVA  -Date & Time") || data == "kW time") && (chtype == "19" || chtype == "09"))
                    {
                        DatainDec = new string[0];
                        for (int j = 0; j < FieldData.Length; j = j + 2)
                        {

                            if (j == 0)
                            {
                                conversion = FieldData.Substring(j, 4);
                                if (conversion == "FFFF")
                                {
                                    conversion = "FF";
                                }
                                Array.Resize(ref DatainDec, DatainDec.Length + 1);
                                DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                            }
                            else if (j == 4)
                            {
                                conversion = FieldData.Substring(j, 2);
                                Array.Resize(ref DatainDec, DatainDec.Length + 1);
                                DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                            }
                            else
                            {
                                conversion = FieldData.Substring(j, 2);
                                Array.Resize(ref DatainDec, DatainDec.Length + 1);
                                DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                            }
                            //   ConvertedBillingCounter++;
                        }
                        string yearbyt = DatainDec[0];
                        if (yearbyt.Length == 1)
                        { yearbyt = "0" + yearbyt; }
                        if (yearbyt == "255")
                        {
                            yearbyt = "00";
                        }
                        string mnthbyt = DatainDec[2];
                        if (mnthbyt.Length == 1)
                        { mnthbyt = "0" + mnthbyt; }
                        if (mnthbyt == "255")
                        {
                            mnthbyt = "00";
                        }
                        string datebyt = DatainDec[3];
                        if (datebyt.Length == 1)
                        { datebyt = "0" + datebyt; }
                        if (datebyt == "255")
                        {
                            datebyt = "00";
                        }
                        string weekdaybyt = DatainDec[4];
                        string hour = DatainDec[5];
                        if (hour.Length == 1)
                        { hour = "0" + hour; }
                        if (hour == "255")
                        {
                            hour = "00";
                        }
                        string minutebyt = DatainDec[6];
                        if (minutebyt.Length == 1)
                        { minutebyt = "0" + minutebyt; }
                        if (minutebyt == "255")
                        {
                            minutebyt = "00";
                        }
                        string secbyt = DatainDec[7];
                        if (secbyt.Length == 1)
                        { secbyt = "0" + secbyt; }
                        if (secbyt == "255")
                        {
                            secbyt = "00";
                        }
                        if (weekdaybyt == "7")
                        {
                            weekdayshow = "";
                        }
                        if (weekdaybyt == "1")
                        {
                            weekdayshow = "";
                        }
                        if (weekdaybyt == "2")
                        {
                            weekdayshow = "";
                        }
                        if (weekdaybyt == "3")
                        {
                            weekdayshow = "";
                        }
                        if (weekdaybyt == "4")
                        {
                            weekdayshow = "";
                        }

                        if (weekdaybyt == "5")
                        {
                            weekdayshow = "";
                        }
                        if (weekdaybyt == "6")
                        {
                            weekdayshow = "";
                        }
                        //UpToUpdateData = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + ":" + secbyt + " " + weekdayshow;
                        if (mnthbyt != "N/A" && minutebyt != "N/A" && datebyt != "N/A" && secbyt != "N/A")
                        {
                            dataAscii = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + ":" + secbyt + weekdayshow;
                            //   dataAscii = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + weekdayshow;
                            if (datebyt == "00" && mnthbyt == "00")
                            {
                                yearbyt = "0000";
                            }
                            if (dataAscii != "00/00/2000" || dataAscii != "00/00/2000 00:00:00")
                            {
                                dataAscii = dataAscii;
                            }
                            else
                            {
                                dataAscii = "00/00/0000" + " " + "00:00";
                                dataAscii = dataAscii;
                            }
                        }
                        else
                        {
                            dataAscii = "00/00/0000" + " " + "00:00";
                        }
                        yearbyt = "";
                        mnthbyt = "";
                        datebyt = "";
                        weekdaybyt = "";
                        hour = "";
                        minutebyt = "";
                        secbyt = "";
                        weekdayshow = "";
                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        ConvertedBillingCounter = 0;


                    }
                    else
                    {
                        if (data == "Load Limit value, in kW")
                        {
                            pv = "";
                            string datadecomal = dataAscii;

                            pv = (Convert.ToInt32(dataAscii) / 1000).ToString(); ;
                            //  rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };



                            dataAscii = pv;
                            if (DataFieldName != "" && pv != "")
                            {

                                FieldData = "";
                                DataFieldName = "";

                                conversion = "";
                                Array.Clear(DatainDec, 0, DatainDec.Length);
                                DatainDec = new string[0];
                                data = "";
                            }
                        }
                    }



                }
                else if (data == "CP FAILURE DURATION" || data == "PROGRAMING COUNT" || data == "POWER FAILURES COUNT 3P" || data == "CUMULATIVE TAMP COUNT" || data == "BILLING PERIOD COUNTER" || data == "DEMAND INT PERIOD" || data == "PROFILE CAPTURE PERIOD" || data == "CT RATIO" || data == "PT RATIO" || data == "Monthly Tamper Count" || data == "POWER FAILURE DURATION")
                {
                    if (data == "CT RATIO" || data == "PT RATIO")
                    {

                        if (DataFieldName != "")
                        {

                            FieldData = "";
                            DataFieldName = "";
                            data = "";
                            //se.Clear();
                            //sb.Clear();
                            //c.Close();
                            conversion = "";
                            Array.Clear(DatainDec, 0, DatainDec.Length);
                            DatainDec = new string[0];
                        }
                    }
                    else
                    {

                        if (DataFieldName != "")
                        {

                            FieldData = "";
                            DataFieldName = "";
                            data = "";
                            //se.Clear();
                            //sb.Clear();
                            //c.Close();
                            conversion = "";
                            Array.Clear(DatainDec, 0, DatainDec.Length);
                            DatainDec = new string[0];
                        }
                    }
                }
                else if (data == "Load Limit value, in kW")
                {
                    pv = "";
                    string datadecomal = dataAscii;

                    pv = (Convert.ToInt32(dataAscii) / 1000).ToString(); ;
                    //  rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };



                    dataAscii = pv;
                    if (DataFieldName != "" && pv != "")
                    {

                        FieldData = "";
                        DataFieldName = "";

                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                        data = "";
                    }
                }
                else if (data == "Load limit function status")
                {
                    pv = "";
                    Int32 datadecomal = Convert.ToInt32(dataAscii);
                    if (datadecomal == 0)
                    {
                        pv = "Connected";
                        //  rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };

                    }

                    else if (datadecomal == 1)
                    {
                        pv = "Disconnected";
                        //  rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };

                    }

                    dataAscii = pv;
                    if (DataFieldName != "" && pv != "")
                    {

                        FieldData = "";
                        DataFieldName = "";

                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                        data = "";
                    }
                }
                else if (data == "METER TYPE")
                {

                    string datadecomal = dataAscii;
                    if (datadecomal == "4")
                    {
                        pv = "3P-4W";
                       // rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };

                    }

                    else if (datadecomal == "4")
                    {
                        pv = "3P-3W";
                       // rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };

                    }
                    else if (datadecomal == "5" || datadecomal == "6")
                    {
                        pv = "1P-2W";
                    }

                    dataAscii = pv;
                    if (DataFieldName != "" && pv != "")
                    {

                        FieldData = "";
                        DataFieldName = "";

                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                        data = "";
                    }
                }
                else if (data == "MANUFACTURE YEAR")
                {

                    //  dataAscii = ((Convert.ToInt32(FieldData, 16))).ToString();


                    if (DataFieldName != "" && dataAscii != "")
                    {

                        FieldData = "";
                        DataFieldName = "";
                        //se.Clear();
                        //sb.Clear();
                        //c.Close();
                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                        data = "";
                    }
                }
                else if (data == "selfDiagnostic")
                {

                    //  dataAscii = ((Convert.ToInt32(FieldData, 16))).ToString();


                    if (DataFieldName != "" && dataAscii != "")
                    {

                        FieldData = "";
                        DataFieldName = "";
                        //se.Clear();
                        //sb.Clear();
                        //c.Close();
                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                        data = "";
                    }
                }
                else if (data == "Phase Sequence")
                {

                    //  dataAscii = ((Convert.ToInt32(FieldData, 16))).ToString();


                    if (DataFieldName != "" && dataAscii != "")
                    {

                        FieldData = "";
                        DataFieldName = "";
                        //se.Clear();
                        //sb.Clear();
                        //c.Close();
                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                        data = "";
                    }
                }

            }
            catch (Exception o)
            {
                File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                dataAscii = "";
            }

        }
        int ConvertedBillingCounter = 0;
        string Error_TextfileName = "";
        string pv;
        string vl;
        string obb;
        bool checksrn;
        string datatype11;
        Int32 datalnth;
        string FieldData;
        Int32 VarCountr;
        string data;
        string type1;
        string dataAscii;
        string[] DatainDec = new string[0];
        string[] obsisarray = new string[0];
        string DataFieldName; string weekdayshow;
        string DataFieldName1;
        string obsiscode;
        int obslen;
        string dtypeobsis;
        string[] Buffer7 = new string[0];
        string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Ordain_V1.1.11\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        //  string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Terra_V1.0.1\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";

        OleDbConnection con;
        OleDbCommand cmd;
        string logicalnm;
        public void DataTypegsm(string ChkDataType)
        {
            if (ChkDataType == "00")
            { datatype11 = "TAG_NULLDATA"; datalnth = 0; }
            if (ChkDataType == "01")
            { datatype11 = "TAG_ARRAY"; }
            if (ChkDataType == "02")
            { datatype11 = "TAG_STRUCTURE"; }
            if (ChkDataType == "03")
            { datatype11 = "TAG_BOOLEAN"; }
            if (ChkDataType == "04")
            { datatype11 = "TAG_BITSTRING"; }
            if (ChkDataType == "05")
            { datatype11 = "TAG_INT32"; datalnth = 4; }
            if (ChkDataType == "06")
            { datatype11 = "TAG_UINT32"; datalnth = 4; }
            if (ChkDataType == "07")
            { datatype11 = " TAG_FLOATING_POINT"; }
            if (ChkDataType == "09")
            { datatype11 = "TAG_OCTET_STRING"; }
            if (ChkDataType == "0A")
            { datatype11 = "TAG_VISIBLE_STRING"; }
            if (ChkDataType == "0B")
            { datatype11 = "TAG_GENERALIZED_TIME"; }
            if (ChkDataType == "0C")
            { datatype11 = "TAG_OCTET_STRING"; }
            if (ChkDataType == "0D")
            { datatype11 = "TAG_BCD"; }
            if (ChkDataType == "0F")
            { datatype11 = "TAG_INT8"; datalnth = 1; }
            if (ChkDataType == "10")
            { datatype11 = "TAG_INT16"; datalnth = 2; }
            if (ChkDataType == "11")
            { datatype11 = "TAG_UINT8"; datalnth = 1; }
            if (ChkDataType == "12")
            { datatype11 = "TAG_UINT16"; datalnth = 2; }
            if (ChkDataType == "13")
            { datatype11 = "TAG_COMPACT_ARRAY"; }
            if (ChkDataType == "14")
            { datatype11 = "TAG_INT64"; datalnth = 8; }
            if (ChkDataType == "15")
            { datatype11 = "TAG_UINT64"; datalnth = 8; }
            if (ChkDataType == "16")
            { datatype11 = "TAG_ENUM"; datalnth = 1; }
            if (ChkDataType == "17")
            { datatype11 = "TAG_FLOAT32"; datalnth = 4; }
            if (ChkDataType == "18")
            { datatype11 = "TAG_FLOAT64"; datalnth = 8; }
            if (ChkDataType == "19")
            { datatype11 = "TAG_DATETIME"; }
            if (ChkDataType == "1A")
            { datatype11 = "TAG_DATE"; }
            if (ChkDataType == "1B")
            { datatype11 = "TAG_TIME"; }
            if (ChkDataType == "FF")
            { datatype11 = "TAG_DONTCARE"; }
        }
       // TcpClient tc;
       // TcpListener tl;
        TcpClient tcpclnt = new TcpClient();
        bool listendata = false;
        string[] Buffer1 = new string[0];
        Int32 Index;
        void ListenData()
        {

            tcpclnt = new TcpClient(AddressFamily.InterNetworkV6);
            tl = new TcpListener(IPAddress.IPv6Any, 4059);
            //   tl = new TcpListener(ipad, 4059);
            tl.Start();
            newline = true;
            //  String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
            // PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
            StrInTextBox = "Server Start Listening.........";


            this.Invoke(new EventHandler(DisplayText));
            while (!listendata)
            {
                Buffer1 = new string[0];
                //  PCDownloadingDate = PCDownloadingDate.Substring(
                int bytes1 = 0;
                bool dwnldsuccess = true;
                tcpclnt = tl.AcceptTcpClient();
                if (tcpclnt.Connected == true)
                {
                    string[] rcvArray1 = new string[0];
                    try
                    {
                        tcpclnt.Client.ReceiveTimeout = 15000;

                        int hh = tcpclnt.Client.Receive(recivbuf);
                        if (recivbuf.Length != 0)
                        {
                            for (int i = 0; i <= hh; i++)
                            {
                                string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                                if (data.Length == 1)
                                    data = "0" + data;
                                Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                                rcvArray1[rcvArray1.Length - 1] = data;
                            }
                        }
                        if (rcvArray1.Length != 0 && dwnldsuccess == true)
                        {


                            string chckdata = "";
                            string enformat = "";
                            string hexValue = "";
                            string chlastdata = "";
                            Int32 lenn = (Int32.Parse(rcvArray1[7], NumberStyles.HexNumber));
                            if (lenn + 9 == rcvArray1.Length)
                            {
                                Int32 dvlen = (Int32.Parse(rcvArray1[9], NumberStyles.HexNumber));
                                int j = 10;
                                string IV = "";
                                for (int i = 0; i < dvlen; i++)
                                {
                                    IV = IV + rcvArray1[j].ToString();
                                    j++;
                                }
                                string[] rcv = new string[0];
                                Array.Resize(ref rcv, rcvArray1.Length);
                                Array.Copy(rcvArray1, rcv, rcvArray1.Length);
                                // rcvArray1 = new string[0];
                                Int32 ciphrdata = (Int32.Parse(rcvArray1[18], NumberStyles.HexNumber));
                                Array.Resize(ref rcvArray1, ciphrdata);
                                // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                                Array.Copy(rcv, 19, rcvArray1, 0, ciphrdata);
                                for (Int32 i = 0; i < rcvArray1.Length; i++)
                                {
                                    chlastdata = chlastdata + rcvArray1[i].ToString();
                                }
                               
                                enformat = chlastdata.Substring(0, 2);
                                //  string in
                                hexValue = chlastdata.Substring(2, 8);
                                chlastdata = chlastdata.Remove(0, 10);

                                if (hexValue.Length < 8)
                                {
                                    int ln = 8 - hexValue.Length;
                                    for (int y = 0; y < ln; y++)
                                    {
                                        hexValue = "0" + hexValue;
                                    }
                                }
                                //  Invcounter++;
                                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
                                string PT = chlastdata;
                                //if (againdata == false)
                                //{
                                //    PT = chlastdata.Remove(chlastdata.Length - 6, 6);
                                //}

                                Chilkat.Global glob = new Chilkat.Global();
                                bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                                if (success1 != true)
                                {
                                    //Debug.WriteLine(glob.LastErrorText);
                                    //return;
                                }

                                int status = glob.UnlockStatus;


                                Chilkat.Crypt2 crypt = new Chilkat.Crypt2();
                                // Set the encryption algorithm to "AES"	
                                crypt.CryptAlgorithm = "aes";
                                // Indicate that the Galois/Counter Mode (GCM) should be used:
                                crypt.CipherMode = "gcm";
                                // KeyLength may be 128, 192, 256
                                crypt.KeyLength = 128;
                                // This is the 128-bit AES secret key (in hex format)
                                string K = "5245535F556E69636173744173736330";
                                IV = IV + hexValue;///ALL

                                string AAD = enformat + "5245535F556E69636173744173736330";


                                crypt.EncodingMode = "hex";
                                // Set the secret key and IV
                                crypt.SetEncodedIV(IV, "hex");
                                crypt.SetEncodedKey(K, "hex");

                                // Set the additional authenticated data (AAD)
                                bool success = crypt.SetEncodedAad(AAD, "hex");

                                string ctResult = crypt.EncryptEncoded(PT);
                                for (int r = 0; r < ctResult.Length; )
                                {
                                    string PASS11 = (ctResult.Substring(r, 2));
                                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                                    rcvArray1[rcvArray1.Length - 1] = PASS11;
                                    r = r + 2;
                                    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                                }
                                chckdata = chckdata + ctResult;
                                chckdata = chckdata.Remove(0, 10);
                                chckdata = chckdata.Remove(0, 26);
                                int oblnn = 12;
                                lenn = 0;
                                int ll = 0;
                                while (ll < oblnn + 1)
                                {
                                    if (chckdata.Length > 0)
                                    {
                                        dtypeobsis = chckdata.Substring(lenn, 2);
                                        DataTypegsm(dtypeobsis);
                                        dtatype(chckdata, obsiscode);
                                        Array.Resize(ref Buffer1, Buffer1.Length + 1);
                                        Buffer1[Buffer1.Length - 1] = FieldData;
                                        ll = ll + 1;
                                        oblnn = Int32.Parse(Buffer1[0].Substring(2, 2), NumberStyles.HexNumber);
                                        chckdata = chckdata.Remove(lenn, obslen);
                                        if (ll == oblnn + 1)
                                        {

                                            if (chckdata.Length > 0)
                                            {
                                                oblnn = (Int32.Parse(chckdata.Substring(2, 2), NumberStyles.HexNumber));

                                                chckdata = chckdata.Remove(0, 4);
                                                ll = 0;
                                            }
                                            else
                                            {

                                            }
                                        }
                                    }

                                }
                                FieldData = Buffer1[2];
                                DataFieldName = "PUShID";

                                ConvertForAllDatatype(DataFieldName);
                                if (DataFieldName == "PUShID")
                                {
                                    dataAscii = "";
                                    logicalnm = "";
                                    string dtypeobsis = FieldData.Substring(0, 2);
                                    obslen = 0;
                                    //  Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                                    for (int h = 1; h <= 6; h++)
                                    {
                                        string vl = (FieldData.Substring(obslen, 2));
                                        if (vl == "00")
                                        {
                                            // vl = "0";
                                        }
                                        obb = obb + vl;
                                        logicalnm = logicalnm + vl + ".";
                                        obslen = obslen + 2;
                                    }
                                    dataAscii = logicalnm;
                                }
                                if (dataAscii == "00.00.19.09.00.FF.")
                                {
                                    newline = true;
                                    String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                                    PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                                    StrInTextBox = "Received PUSH frame  - ...(OK)" + "          " + PCDownloadingDate;
                                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                                    {


                                        textBox2.ForeColor = Color.Red;

                                    }
                                    checksrn = true;

                                    this.Invoke(new EventHandler(DisplayText));

                                    newline = true;

                                    bytes1 = rcvArray1.Length;
                                    StrInTextBox = "";
                                    this.Invoke(new EventHandler(DisplayText));

                                    newline = true;
                                    string[] comBuffer1 = new string[bytes1];

                                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                                    for (int r = 0; r < comBuffer1.Length; r++)
                                    {
                                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                                    }
                                    textBox2.ForeColor = Color.Red;

                                    this.Invoke(new EventHandler(DisplayText));
                                    string[] param = new string[] { "DeviceID", "PUShID", "PUSHRTC", "PUSHVOLTAGE", "PUSHPHASECURRENT", "PUSHNEUCURRENT", "PUSHPF", "PUSHFRQ", "PUSHKVA", "PUSHKW", "PUSHKWH" };
                                    string[] paramm = new string[] { "0.0.96.1.2.255", "0.0.25.9.0.255", "0.0.1.0.0.255", "1.0.12.7.0.255", "1.0.11.7.0.255", "1.0.91.7.0.255", "1.0.13.7.0.255", "1.0.14.7.0.255", "1.0.9.7.0.255", "1.0.1.7.0.255", "1.0.1.8.0.255" };
                                    int buf8 = 0;
                                    string serialno = "";
                                    con = new OleDbConnection(ConnectionString);
                                    con.Open();
                                    string Indexz = "Select Count(*) from GeneralTbl";
                                    //c.Open();
                                    cmd = new OleDbCommand(Indexz, con);
                                    Index = (Int32)cmd.ExecuteScalar();
                                    Index = Index + 1;
                                    if (Index > 1)
                                    {
                                        string IndexValue11 = "Select [Index] from GeneralTbl order by Index desc";
                                        OleDbDataAdapter tempdaa = new OleDbDataAdapter(IndexValue11, con);
                                        DataTable tempdtt = new DataTable();
                                        tempdaa.Fill(tempdtt);
                                        string g1 = tempdtt.Rows[0][0].ToString();
                                        Index = int.Parse(g1);
                                        Index = Index + 1;
                                    }

                                    string IndexValue = "INSERT INTO GeneralTbl ([Index]) VALUES(" + Index + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    IndexValue = "INSERT INTO Instantaneousprofile ([Index]) VALUES(" + Index + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    DataGridViewColumn column;
                                    dataGridView2.Columns.Add("", "");
                                    column = dataGridView2.Columns[0];
                                    column.Width = 400;
                                    dataGridView2.Columns.Add("", "");
                                    column = dataGridView2.Columns[1];
                                    column.Width = 400;
                                    dataGridView2.Columns.Add("", "");
                                    column = dataGridView2.Columns[2];
                                    column.Width = 300;
                                    dataGridView2.Rows.Add("Parameter" + "  ", "OBSIS", "DATA");
                                    string obss = "";
                                    for (int i = 1; i < Buffer1.Length; i++)
                                    {
                                        dataAscii = "";
                                        FieldData = Buffer1[i];
                                        DataFieldName = param[buf8];
                                        obss=paramm[buf8];
                                        ConvertForAllDatatype(DataFieldName);

                                        if (DataFieldName == "PUShID")
                                        {
                                            dataAscii = "";
                                            logicalnm = "";
                                            string dtypeobsis = FieldData.Substring(0, 2);
                                            obslen = 0;
                                            //  Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                                            for (int h = 1; h <= 6; h++)
                                            {
                                                string vl = (FieldData.Substring(obslen, 2));
                                                if (vl == "00")
                                                {
                                                    // vl = "0";
                                                }
                                                obb = obb + vl;
                                                logicalnm = logicalnm + vl + ".";
                                                obslen = obslen + 2;
                                            }
                                            dataAscii = logicalnm;
                                        }
                                        Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                        Buffer7[Buffer7.Length - 1] = dataAscii;


                                        // rtcc = dataAscii;
                                        //  string col = param[];
                                        string query = "UPDATE Instantaneousprofile SET [" + DataFieldName + "]=('" + dataAscii + "') WHERE [Index]=(" + Index + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                        if (DataFieldName == "DeviceID")
                                        {
                                            serialno = dataAscii;
                                            DataFieldName = "MeterSerialNo";
                                            string queryy = "UPDATE GeneralTbl SET [" + DataFieldName + "]=('" + dataAscii + "') WHERE [Index]=(" + Index + ")";
                                            cmd = new OleDbCommand(queryy, con);
                                            cmd.ExecuteScalar();
                                            DataFieldName = "METER TYPE";
                                            string vlll = "smart";
                                            queryy = "UPDATE GeneralTbl SET [" + DataFieldName + "]=('" + vlll + "') WHERE [Index]=(" + Index + ")";
                                            cmd = new OleDbCommand(queryy, con);
                                            cmd.ExecuteScalar();
                                        }
                                        if (DataFieldName == "PUSHRTC")
                                        {
                                            DataFieldName = "Real Time Clock (Date and Time)";
                                            string queryy = "UPDATE GeneralTbl SET [" + DataFieldName + "]=('" + dataAscii + "') WHERE [Index]=(" + Index + ")";
                                            cmd = new OleDbCommand(queryy, con);
                                            cmd.ExecuteScalar();
                                        }
                                        buf8++;
                                        dataGridView2.Rows.Add(DataFieldName + "  ", obss, dataAscii);

                                    }
                                  
                                  
                                    con.Close();
                                }
                                else if (dataAscii == "00.04.19.09.00.FF.")
                                {

                                    string[] param = new string[] { "DeviceID", "PUShID", "PUSHRTC", "ESW" };
                                    string[] paramm = new string[] { "0.0.96.1.2.255", "0.0.25.9.3.255", "0.0.1.0.0.255", "0.0.94.91.18.255" };
                                    int buf8 = 0;
                                    string serialno = "";
                                    con = new OleDbConnection(ConnectionString);
                                    con.Open();
                                    string Indexz = "Select Count(*) from GeneralTbl";
                                    //c.Open();
                                    cmd = new OleDbCommand(Indexz, con);
                                    Index = (Int32)cmd.ExecuteScalar();
                                    Index = Index + 1;
                                    if (Index > 1)
                                    {
                                        string IndexValue11 = "Select [Index] from GeneralTbl order by Index desc";
                                        OleDbDataAdapter tempdaa = new OleDbDataAdapter(IndexValue11, con);
                                        DataTable tempdtt = new DataTable();
                                        tempdaa.Fill(tempdtt);
                                        string g1 = tempdtt.Rows[0][0].ToString();
                                        Index = int.Parse(g1);
                                        Index = Index + 1;
                                    }

                                    string IndexValue = "INSERT INTO GeneralTbl ([Index]) VALUES(" + Index + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    IndexValue = "INSERT INTO Instantaneousprofile ([Index]) VALUES(" + Index + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    //IndexValue = "INSERT INTO NamePlate_Details ([Index]) VALUES(" + Index + ")";
                                    //cmd = new OleDbCommand(IndexValue,
                                    //cmd.ExecuteScalar();
                                    string IndexValue1 = "Select Max(Temp_Index) from ESW";
                                    //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                                    OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
                                    DataTable tempdtt11 = new DataTable();
                                    tempdaa11.Fill(tempdtt11);
                                    int BillIndex1 = 0;
                                    if (tempdtt11.Rows[0][0].ToString() != "")
                                    {
                                        int[] localIndexArray = new int[tempdtt11.Rows.Count];
                                        for (int b = 0; b < tempdtt11.Rows.Count; b++)
                                            localIndexArray[b] = Convert.ToInt32(tempdtt11.Rows[b][0]);

                                        BillIndex1 = 1;
                                        if (localIndexArray.Length > 0)
                                        {
                                            Array.Sort(localIndexArray);
                                            BillIndex1 = localIndexArray[localIndexArray.Length - 1] + 1;
                                        }
                                    }
                                    else
                                    {
                                        BillIndex1 = 1;
                                    }
                                    IndexValue = "INSERT INTO ESW ([Temp_Index],[Index]) VALUES(" + BillIndex1 + "," + Index + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    DataGridViewColumn column;
                                    dataGridView2.Columns.Add("", "");
                                    column = dataGridView2.Columns[0];
                                    column.Width = 400;
                                    dataGridView2.Columns.Add("", "");
                                    column = dataGridView2.Columns[1];
                                    column.Width = 400;
                                    dataGridView2.Columns.Add("", "");
                                    column = dataGridView2.Columns[2];
                                    column.Width = 300;
                                    dataGridView2.Rows.Add("Parameter" + "  ", "OBSIS", "DATA");
                                    string obss = "";
                                    for (int i = 1; i < Buffer1.Length; i++)
                                    {
                                        dataAscii = "";
                                        FieldData = Buffer1[i];
                                        DataFieldName = param[buf8];

                                        ConvertForAllDatatype(DataFieldName);

                                        if (DataFieldName == "PUShID")
                                        {
                                            dataAscii = "";
                                            logicalnm = "";
                                            string dtypeobsis = FieldData.Substring(0, 2);
                                            obslen = 0;
                                            //  Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                                            for (int h = 1; h <= 6; h++)
                                            {
                                                string vl = (FieldData.Substring(obslen, 2));
                                                if (vl == "00")
                                                {
                                                    // vl = "0";
                                                }
                                                obb = obb + vl;
                                                logicalnm = logicalnm + vl + ".";
                                                obslen = obslen + 2;
                                            }
                                            dataAscii = logicalnm;
                                        }
                                        Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                        Buffer7[Buffer7.Length - 1] = dataAscii;
                                        if (DataFieldName == "ESW")
                                        {
                                            string SupportedParaInBin = "";
                                            for (int i1 = 0; i1 < FieldData.Length; i1 = i1 + 2)
                                            {
                                                SupportedParaInBin = Convert.ToString(Convert.ToInt16(FieldData.Substring(i1, 2), 16), 2);
                                                if (SupportedParaInBin.Length < 8)
                                                {
                                                    int zr = 8 - SupportedParaInBin.Length;
                                                    for (int r = 0; r < zr; r++)
                                                    {
                                                        SupportedParaInBin = "0" + SupportedParaInBin;
                                                    }
                                                }
                                                dataAscii = dataAscii + SupportedParaInBin;

                                            }
                                            // dataAscii = SupportedParaInBin;
                                            string tampers = "";
                                            //for (int u = 0; u < dataAscii.Length; u++)
                                            //{
                                            //    int sat = Int32.Parse(dataAscii.Substring(0, 1));
                                            //    switch(sat)
                                            //    {
                                            //        case 1:


                                            //}
                                            if (dataAscii.Length == 128)
                                            {

                                                if (dataAscii.Substring(0, 1) == "1")
                                                {
                                                    // tampers = tampers + ",";
                                                    DataFieldName = "R-Phase Voltage Missing";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(1, 1) == "1")
                                                {
                                                    DataFieldName = "Y-Phase Voltage Missing";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(2, 1) == "1")
                                                {
                                                    DataFieldName = "B-Phase Voltage Missing";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(3, 1) == "1")
                                                {
                                                    DataFieldName = "Over Voltage";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(4, 1) == "1")
                                                {
                                                    DataFieldName = "Low Voltage";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(5, 1) == "1")
                                                {
                                                    DataFieldName = "Voltage unbalance";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(6, 1) == "1")
                                                {
                                                    DataFieldName = "R-Phase Current Reverse";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(7, 1) == "1")
                                                {
                                                    DataFieldName = "Y-Phase Current Reverse";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(8, 1) == "1")
                                                {
                                                    DataFieldName = "B-Phase Current Reverse";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(9, 1) == "1")
                                                {
                                                    DataFieldName = "Current unbalance";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(10, 1) == "1")
                                                {
                                                    DataFieldName = "Current Short";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(11, 1) == "1")
                                                {
                                                    DataFieldName = "Over Current";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(12, 1) == "1")
                                                {
                                                    DataFieldName = "Very Low PF";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(51, 1) == "1")
                                                {
                                                    DataFieldName = "Earth";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(81, 1) == "1")
                                                {
                                                    DataFieldName = "Magnet";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(82, 1) == "1")
                                                {
                                                    DataFieldName = "Neutral Disturbance";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(83, 1) == "1")
                                                {
                                                    DataFieldName = "Meter C-Open";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(84, 1) == "1")
                                                {
                                                    DataFieldName = "Load Disconnect";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(85, 1) == "1")
                                                {
                                                    newline = true;
                                                    String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                                                    PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                                                    StrInTextBox = "Received Last Gasp frame  - ...(OK)" + "          " + PCDownloadingDate;
                                                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                                                    {


                                                        textBox2.ForeColor = Color.Red;

                                                    }
                                                    checksrn = true;

                                                    this.Invoke(new EventHandler(DisplayText));

                                                    newline = true;

                                                    bytes1 = rcvArray1.Length;
                                                    StrInTextBox = "";
                                                    this.Invoke(new EventHandler(DisplayText));

                                                    newline = true;
                                                    string[] comBuffer1 = new string[bytes1];

                                                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                                                    for (int r = 0; r < comBuffer1.Length; r++)
                                                    {
                                                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                                                    }
                                                    textBox2.ForeColor = Color.Red;

                                                    this.Invoke(new EventHandler(DisplayText));
                                                    DataFieldName = "Last Gasp";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  ESW SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(86, 1) == "1")
                                                {
                                                    newline = true;
                                                    String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                                                    PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                                                    StrInTextBox = "Received First Breath frame  - ...(OK)" + "          " + PCDownloadingDate;
                                                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                                                    {


                                                        textBox2.ForeColor = Color.Red;

                                                    }
                                                    checksrn = true;

                                                    this.Invoke(new EventHandler(DisplayText));

                                                    newline = true;

                                                    bytes1 = rcvArray1.Length;
                                                    StrInTextBox = "";
                                                    this.Invoke(new EventHandler(DisplayText));

                                                    newline = true;
                                                    string[] comBuffer1 = new string[bytes1];

                                                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                                                    for (int r = 0; r < comBuffer1.Length; r++)
                                                    {
                                                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                                                    }
                                                    textBox2.ForeColor = Color.Red;

                                                    this.Invoke(new EventHandler(DisplayText));
                                                    DataFieldName = "First Breath";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  Instforall SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }
                                                if (dataAscii.Substring(87, 1) == "1")
                                                {
                                                    DataFieldName = "MRI Reset";
                                                    vl = "Occur";
                                                    dataGridView2.Rows.Add(DataFieldName + "  ", obss, vl);
                                                    IndexValue = "UPDATE  ESW SET [BILLING Date]=('" + DataFieldName + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();


                                                    IndexValue = "UPDATE  Instforall SET [Cumulative Energy kWh]=('" + vl + "') WHERE [Index]=(" + Index + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                                    // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    BillIndex1++;
                                                    // chh = 0;
                                                    IndexValue = "INSERT INTO ESW ([Index],[Temp_Index]) VALUES(" + Index + "," + BillIndex1 + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                }


                                            }

                                        }

                                        // rtcc = dataAscii;
                                        //  string col = param[];
                                        //string query = "UPDATE Instantaneousprofile SET [" + DataFieldName + "]=('" + dataAscii + "') WHERE [Index]=(" + Index + ")";
                                        //cmd = new OleDbCommand(query, con);
                                        //cmd.ExecuteScalar();
                                        if (DataFieldName == "DeviceID")
                                        {
                                            serialno = dataAscii;
                                            DataFieldName = "MeterSerialNo";
                                            string queryy = "UPDATE GeneralTbl SET [" + DataFieldName + "]=('" + dataAscii + "') WHERE [Index]=(" + Index + ")";
                                            cmd = new OleDbCommand(queryy, con);
                                            cmd.ExecuteScalar();
                                            DataFieldName = "METER TYPE";
                                            string vlll = "smart";
                                            queryy = "UPDATE GeneralTbl SET [" + DataFieldName + "]=('" + vlll + "') WHERE [Index]=(" + Index + ")";
                                            cmd = new OleDbCommand(queryy, con);
                                            cmd.ExecuteScalar();
                                            dataGridView2.Rows.Add(DataFieldName + "  ", obss, dataAscii);
                                        }
                                        if (DataFieldName == "PUSHRTC")
                                        {
                                            DataFieldName = "Real Time Clock (Date and Time)";
                                            string queryy = "UPDATE GeneralTbl SET [" + DataFieldName + "]=('" + dataAscii + "') WHERE [Index]=(" + Index + ")";
                                            cmd = new OleDbCommand(queryy, con);
                                            cmd.ExecuteScalar();
                                            dataGridView2.Rows.Add(DataFieldName + "  ", obss, dataAscii);
                                        }
                                        buf8++;
                                    }
                                    con.Close();
                                }


                            }
                        }
                    }
                    catch (Exception o)
                    {
                        MessageBox.Show("Corrupt Data");
                    }
                }


            }
        }
    }
}

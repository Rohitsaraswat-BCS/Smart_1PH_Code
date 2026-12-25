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
using System.Text.RegularExpressions;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Configuration;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using System.Security.Cryptography;


namespace dlsm
{
    public partial class Main : Form
    {
        public Main( string serial, string ch,string psw,string bytety,string soadd,string cladd)
     //        public Main( )
        {
        //   string serial=""; string ch=""; string psw="";
            InitializeComponent();
            cmdch = ch;
            asspas = psw;
            serialPort1.PortName =serial;
            bytetype = bytety;
            soadd1 = soadd;
            cliadd1 = cladd;

        }
        UInt64[] fcstab = new UInt64[256]{
0x0000, 0x1189, 0x2312, 0x329b, 0x4624, 0x57ad, 0x6536, 0x74bf,
0x8c48, 0x9dc1, 0xaf5a, 0xbed3, 0xca6c, 0xdbe5, 0xe97e, 0xf8f7,
0x1081, 0x0108, 0x3393, 0x221a, 0x56a5, 0x472c, 0x75b7, 0x643e,
0x9cc9, 0x8d40, 0xbfdb, 0xae52, 0xdaed, 0xcb64, 0xf9ff, 0xe876,
0x2102, 0x308b, 0x0210, 0x1399, 0x6726, 0x76af, 0x4434, 0x55bd,
0xad4a, 0xbcc3, 0x8e58, 0x9fd1, 0xeb6e, 0xfae7, 0xc87c, 0xd9f5,
0x3183, 0x200a, 0x1291, 0x0318, 0x77a7, 0x662e, 0x54b5, 0x453c,
0xbdcb, 0xac42, 0x9ed9, 0x8f50, 0xfbef, 0xea66, 0xd8fd, 0xc974,
0x4204, 0x538d, 0x6116, 0x709f, 0x0420, 0x15a9, 0x2732, 0x36bb,
0xce4c, 0xdfc5, 0xed5e, 0xfcd7, 0x8868, 0x99e1, 0xab7a, 0xbaf3,
0x5285, 0x430c, 0x7197, 0x601e, 0x14a1, 0x0528, 0x37b3, 0x263a,
0xdecd, 0xcf44, 0xfddf, 0xec56, 0x98e9, 0x8960, 0xbbfb, 0xaa72,
0x6306, 0x728f, 0x4014, 0x519d, 0x2522, 0x34ab, 0x0630, 0x17b9,
0xef4e, 0xfec7, 0xcc5c, 0xddd5, 0xa96a, 0xb8e3, 0x8a78, 0x9bf1,
0x7387, 0x620e, 0x5095, 0x411c, 0x35a3, 0x242a, 0x16b1, 0x0738,
0xffcf, 0xee46, 0xdcdd, 0xcd54, 0xb9eb, 0xa862, 0x9af9, 0x8b70,
0x8408, 0x9581, 0xa71a, 0xb693, 0xc22c, 0xd3a5, 0xe13e, 0xf0b7,
0x0840, 0x19c9, 0x2b52, 0x3adb, 0x4e64, 0x5fed, 0x6d76, 0x7cff,
0x9489, 0x8500, 0xb79b, 0xa612, 0xd2ad, 0xc324, 0xf1bf, 0xe036,
0x18c1, 0x0948, 0x3bd3, 0x2a5a, 0x5ee5, 0x4f6c, 0x7df7, 0x6c7e,
0xa50a, 0xb483, 0x8618, 0x9791, 0xe32e, 0xf2a7, 0xc03c, 0xd1b5,
0x2942, 0x38cb, 0x0a50, 0x1bd9, 0x6f66, 0x7eef, 0x4c74, 0x5dfd,
0xb58b, 0xa402, 0x9699, 0x8710, 0xf3af, 0xe226, 0xd0bd, 0xc134,
0x39c3, 0x284a, 0x1ad1, 0x0b58, 0x7fe7, 0x6e6e, 0x5cf5, 0x4d7c,
0xc60c, 0xd785, 0xe51e, 0xf497, 0x8028, 0x91a1, 0xa33a, 0xb2b3,
0x4a44, 0x5bcd, 0x6956, 0x78df, 0x0c60, 0x1de9, 0x2f72, 0x3efb,
0xd68d, 0xc704, 0xf59f, 0xe416, 0x90a9, 0x8120, 0xb3bb, 0xa232,
0x5ac5, 0x4b4c, 0x79d7, 0x685e, 0x1ce1, 0x0d68, 0x3ff3, 0x2e7a,
0xe70e, 0xf687, 0xc41c, 0xd595, 0xa12a, 0xb0a3, 0x8238, 0x93b1,
0x6b46, 0x7acf, 0x4854, 0x59dd, 0x2d62, 0x3ceb, 0x0e70, 0x1ff9,
0xf78f, 0xe606, 0xd49d, 0xc514, 0xb1ab, 0xa022, 0x92b9, 0x8330,
0x7bc7, 0x6a4e, 0x58d5, 0x495c, 0x3de3, 0x2c6a, 0x1ef1, 0x0f78
};
        UInt64 PPPINITFCS16 = 0xffff;
        UInt64 PPPGOODFCS16 = 0xf0b8;
        // byte fcs;
        UInt64 fcs;
        byte cp;
        UInt64 len;
        public UInt64 pppfcs16(UInt64 fcs1, byte cp, UInt64 len)
        {


            //  byte cp;
            int len1;
        
            while (len > 0)
            {
                fcs = ((fcs1 >> 8)) ^ fcstab[(fcs1 ^ cp++) & 0xff];
                len--;

            }
            return (fcs);
        }

        //  byte []in_buff = new byte[3]{0x30,0x45,0x34};
        public byte hcs_cal(byte[] in_buff, byte cmd1_response0)
        {

            UInt64 i, j;
            fcs = PPPINITFCS16;
            for (int y = 1; y <= 5; y++)
            {
                //   i = pppfcs16(PPPINITFCS16, in_buff[1], 5);
                fcs = ((fcs >> 8)) ^ fcstab[(fcs ^ in_buff[y]) & 0xff];
            }
            i = fcs;
            i = ~i;
            j = i;
            i = i & 0x00ff;

            j >>= 8;
            j = j & 0x00ff;

            if (cmd1_response0 == 1)
            {
                in_buff[6] = (byte)i;
                in_buff[7] = (byte)j;
            }
            //else if (cmd1_response0 == 0)
            //{

            //    if (in_buff[6] == i && in_buff[7] == j)
            //        return 1;
            //    else

            //}
            return 0;
        }
        public byte fcs_cal(byte[] in_buff, byte cmd1_response0)
        {

            UInt64 i, j, payload_byte;
            payload_byte = in_buff[2];
            fcs = PPPINITFCS16;
            //     i = pppfcs16(PPPINITFCS16, in_buff[1], payload_byte - 2);
            for (UInt64 y = 1; y <= payload_byte - 2; y++)
            {
                fcs = ((fcs >> 8)) ^ fcstab[(fcs ^ in_buff[y]) & 0xff];
            }
            i = fcs;
            i = ~i;
            j = i;
            i = i & 0x00ff;

            j >>= 8;
            j = j & 0x00ff;

            if (cmd1_response0 == 1)
            {
                in_buff[payload_byte - 1] = (byte)i;
                in_buff[payload_byte] = (byte)j;
            }
            //else if (cmd1_response0 == 0)
            //{

            //    if (in_buff[6] == i && in_buff[7] == j)
            //        return 1;
            //    else

            //}
            return 0;
        }
        private void DisplayText(object sender, EventArgs e)
        {
            if (newline)
                textBox1.AppendText(Environment.NewLine);
            textBox1.AppendText(StrInTextBox);

        }
        string cmdch;
        string asspas;
        string bytetype;
        string soadd1;
        string cliadd1;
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
        public void objectlist()
        {
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];
            if (cmdch == "no")
            {
                gncmd = new byte[27] { 0x7E, 0xA0, 0x19, 0x03, 0x21, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x00, 0x00, 0x7E };
            }
            if (cmdch == "low")
            {
                if (bytetype == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    gncmd = new byte[27] { 0x7E, 0xA0, 0x19,b1, b2, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x00, 0x00, 0x7E };
                   // gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytetype == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    gncmd = new byte[28] { 0x7E, 0xA0, 0x1A, b1,b11, b2, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x00, 0x00, 0x7E };
                   // gncmd = new byte[10] { 0x7E, 0xA0, 0x08, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytetype == "4byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                    byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                    byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 4;
                    desadd = 1;
                    gncmd = new byte[30] { 0x7E, 0xA0, 0x1C, b1, b11, b2,b21,b211, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x00, 0x00, 0x7E };
                  //  gncmd = new byte[12] { 0x7E, 0xA0, 0x0A, b1, b11, b2, b21, b211, 0x93, 0x00, 0x00, 0x7E };
                }
              //  gncmd = new byte[27] { 0x7E, 0xA0, 0x19, 0x03, 0x41, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x00, 0x00, 0x7E };
            }
               // gncmd = new byte[27] { 0x7E, 0xA0, 0x19, 0x03, 0x21, 0x32, 0x6F, 0xD8, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x91, 0x53, 0x7E };
            //   }
            //   byte[] gncmd = new byte[10] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00,0x1C };
            //byte[] cmd = new byte[13] { 0x42, 0x53, 0x53, 0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0xF8, 0xFF, 0xFF, 0xFF, 0x00 };
            if (gncmd.Length == 9)
            {
                byte cm = 1;
                fcs_cal(gncmd, cm);
            }
            if (gncmd.Length > 9)
            {
                byte cm = 1;
                hcs_cal(gncmd, cm);
                fcs_cal(gncmd, cm);
            }
            string[] rcvArray = new string[0];
            int payload = 0;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardInBuffer();
            newline = true;
            StrInTextBox = "Sending I - GETRequestNormal...";
            //  textBox2.AppendText(Environment.NewLine);
            this.Invoke(new EventHandler(DisplayText));

            // textBox2.AppendText(Environment.NewLine);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            StrInTextBox = ByteToHex(comBuffer);
            textBox1.ForeColor = Color.Red;
            this.Invoke(new EventHandler(DisplayText));
            while (true)
            {
                try
                {
                    //   con.Open();

                    //string db1 = "insert into DataPorts  ([Port_Data]) values('" + sb + "')";
                    //cmd = new OleDbCommand(db1, con);
                    //cmd.ExecuteScalar();
                    serialPort1.ReadTimeout = 8000;
                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                    rcvArray1[rcvArray1.Length - 1] = data;
                    chckdata = chckdata + data;
                    if (realdata && rcvArray.Length == 3 && data == "FF")
                    {
                        rcvArray = new string[0];
                        chckdata = "";
                        realdata = false;
                    }
                    //if (rcvArray.Length == 3 && data != "FF")
                    //{
                    //    //  rcvArray = new string[0];
                    //    //   chckdata = "";
                    //    realdata = true;
                    //}

                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }

                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {
                        string pay = chckdata.Substring(2, 4);
                        //string g = "A1";
                        //string h = "2E";
                        Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                        //   string SupportedParaInBin = Convert.ToString(Convert.ToInt16(h, 16), 2);
                        string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                        string g1 = SupportedParaInBin1.Remove(0, 5);
                        Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                        Int32 d = ftday1 << 8;
                        payload = ftday | d;
                        Array.Resize(ref rcvArray, rcvArray.Length + 3);
                        //rcvArray[rcvArray.Length - 3] = "42";
                        //rcvArray[rcvArray.Length - 2] = "53";
                        //rcvArray[rcvArray.Length - 1] = "53";
                        //  rcvArray[rcvArray.Length - 3] = "41";
                        //  rcvArray[rcvArray.Length - 4] = chckdata.Substring(chckdata.Length - 8, 2);
                        rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                        rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                        rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                        realdata = true;


                    }

                    if (realdata == true && rcvArray.Length == payload + 1)
                    //  if (rcvArray.Length == payload + 13)
                    {
                        dwnldsuccess = true;
                        //  attemp = 0;
                        break;
                    }


                }
                catch (TimeoutException o)
                {
                    attemp++;
                    dwnldsuccess = false;
                    //MessageBox.Show("Attemp" + attemp.ToString());
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    break;
                }

            }
            byte[] bytesa = new byte[rcvArray1.Length];
            for (int i = 0; i < rcvArray1.Length; i++)
            {
                bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
            }
            int g11 = 3;

            string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11], 16), 2);
            while (SupportedParaInBin.Length < 8)
                SupportedParaInBin = "0" + SupportedParaInBin;
            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            {
                desadd = desadd + 1;
                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11 + 1], 16), 2);
                while (SupportedParaInBin.Length < 8)
                    SupportedParaInBin = "0" + SupportedParaInBin;
                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                {
                    desadd = desadd + 1;
                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11 + 2], 16), 2);
                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;
                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                    {
                        desadd = desadd + 1;
                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11 + 3], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            desadd = desadd + 1;
                        }
                        else
                        {
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11 + 4], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;

                        }
                    }
                }
                else
                {

                }

            }
            else
            {
                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11 + 1], 16), 2);
                while (SupportedParaInBin.Length < 8)
                    SupportedParaInBin = "0" + SupportedParaInBin;
                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                {
                    soradd = soradd + 1;
                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11 + 2], 16), 2);
                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;
                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                    {
                        soradd = soradd + 1;
                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11 + 3], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            soradd = soradd + 1;
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g11 + 4], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                        }
                    }
                }
            }
            //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
            if (dwnldsuccess == true)
            {
                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                hcs_cal(bytesa, cm);
                fcs_cal(bytesa, cm);
                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
            }
            block=false;
            if (rcvArray1.Length != 0)
            {
                newline = true;
                if (rcvArray1[12] == "02")
                {
                    StrInTextBox = "Received I frame  -GetResponseWithDataBlock...(OK)";
                     block=true;
                }
                else
                {
                    StrInTextBox = "Received I frame  - GetResponseNormal...(OK)";
                    block = true;
                }
                //  textBox2.AppendText(Environment.NewLine);
                this.Invoke(new EventHandler(DisplayText));
                // 

                newline = true;

                int bytes1 = rcvArray1.Length;
                StrInTextBox = "";
                //  byte[] comBuffer1 = new byte[bytes1];
                string[] comBuffer1 = new string[bytes1];
                // serialPort1.Read(comBuffer1, 0, bytes1);
                Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                //  StrInTextBox = ByteToHex(comBuffer1);
                for (int r = 0; r < comBuffer1.Length; r++)
                {
                    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                }
                textBox1.ForeColor = Color.Red;
                this.Invoke(new EventHandler(DisplayText));
            }
            if (rcvArray1[11]+rcvArray1[12]=="C402"&&rcvArray1[14] == "00")
            {
                int ln = MasterArray.Length;
                if (rcvArray1[20] == "82")
                {
                    obsisdatalen = (Int32.Parse((rcvArray1[21] + rcvArray1[22]), NumberStyles.HexNumber));
                    noofobisis = (Int32.Parse((rcvArray1[24]), NumberStyles.HexNumber));
                    obsisdatalen = obsisdatalen - 2;
                }
                else
                {
                    obsisdatalen = (Int32.Parse((rcvArray1[20]), NumberStyles.HexNumber));
                }
                //if
                Array.Resize(ref MasterArray, ln + rcvArray1.Length - 28);
                Array.Copy(rcvArray1, 25, MasterArray, ln, rcvArray1.Length - 28);
                if (obsisdatalen == MasterArray.Length)
                {
                    PacketNoo++;
                    PacketNo++;
                    if (PacketNoo == 01)
                    {
                        type = (byte)Int32.Parse("54", System.Globalization.NumberStyles.HexNumber);
                    }
                    getrequest();
                }
                else
                {
                    MessageBox.Show("Corrupted Data");
                   // break;
                }
            }
            if (dwnldsuccess == true&&block==true)
            {
                disconnt();
                  string g="";
                  string[] rcvArray12 = new string[0];
                 string[] rcvArray123 = new string[0];
              for (int r = 16; r < rcvArray.Length; r++)
                 //   for (int r = 16; r <= rcvArray.Length; r++)
                {
                    g = g + rcvArray[r];
                    if (g.Length == 74)
                    {
                        Array.Resize(ref rcvArray12, rcvArray12.Length + 1);
                        rcvArray12[rcvArray12.Length - 1] = g;
                        g = "";

                    }
                }
                string type="";
                for (int y = 0; y < rcvArray12.Length; y++)
                {
                    //////no security//////
                    if (cmdch == "no")
                    {
                        class1 = Int32.Parse(rcvArray12[y].Substring(8, 2), NumberStyles.HexNumber).ToString();
                        ver = Int32.Parse(rcvArray12[y].Substring(12, 2), NumberStyles.HexNumber).ToString();
                        att = Int32.Parse(rcvArray12[y].Substring(36, 2), NumberStyles.HexNumber).ToString();

                        obs = Int32.Parse(rcvArray12[y].Substring(18, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(20, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(22, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(24, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(26, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(28, 2), NumberStyles.HexNumber).ToString();
                    }
                        ///////////////////no security/////
                    //////low security
                    if (cmdch == "low")
                    {
                        class1 = Int32.Parse(rcvArray12[y].Substring(24, 2), NumberStyles.HexNumber).ToString();
                        ver = Int32.Parse(rcvArray12[y].Substring(28, 2), NumberStyles.HexNumber).ToString();
                        att = Int32.Parse(rcvArray12[y].Substring(52, 2), NumberStyles.HexNumber).ToString();

                        obs = Int32.Parse(rcvArray12[y].Substring(34, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(36, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(38, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(40, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(42, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(44, 2), NumberStyles.HexNumber).ToString();
                    }
                       if (class1 == "1")
                    {
                        type = "DATA";
                    }
                    if (class1 == "8")
                    {
                        type = "Clock";
                    }
                    if(obs.Contains("255"))
                    {

                    Array.Resize(ref rcvArray123, rcvArray123.Length + 1);
                        rcvArray123[rcvArray123.Length - 1] = "Class"+class1+"v"+ver+":"+type+"("+obs+")";
                    }
                }

                TreeNode tNode;
               
                for (int y = 0; y < rcvArray123.Length; y++)
                {
                    att1 = new string[0];
                    int start = 5;
                    int end = rcvArray123[y].IndexOf("v", start);
                    classid = rcvArray123[y].Substring(start, end - start);
                    classvalue();
                    tNode = treeView1.Nodes.Add(rcvArray123[y]);
                    for (int t = 0; t < att1.Length; t++)
                    {
                        treeView1.Nodes[y].Nodes.Add(att1[t]);
                        //treeView1.Nodes[0].Nodes[1].Nodes.Add("Excel Tutorial");
                    }
                  //  treeView1.Nodes[0].Nodes.Add("Net-informations.com");
                    //treeView1.Nodes[0].Nodes[0].Nodes.Add("CLR");
                }
           //   dataextract();

                //treeView1.Nodes[0].Nodes.Add("Net-informations.com");
                //treeView1.Nodes[0].Nodes[0].Nodes.Add("CLR");

                //treeView1.Nodes[0].Nodes.Add("Vb.net-informations.com");
                //treeView1.Nodes[0].Nodes[1].Nodes.Add("String Tutorial");
                //treeView1.Nodes[0].Nodes[1].Nodes.Add("Excel Tutorial");

                //treeView1.Nodes[0].Nodes.Add("Csharp.net-informations.com");
                //treeView1.Nodes[0].Nodes[2].Nodes.Add("ADO.NET");
                //treeView1.Nodes[0].Nodes[2].Nodes[0].Nodes.Add("Dataset");
            }
        }
        Int32 obsisdatalen;
        public void getrequestdata()
        {
            compltedwldblock = false;
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
          //  blockdta = "";
            byte checksum = 0;
            string ch;

            byte[] gncmd = new byte[0];
            //if (radioButton1.Checked == true)
            //{
            //     gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x93, 0x0F, 0x01, 0x7E };
            //}
            //if (radioButton2.Checked == true)
            //{
            gncmd = new byte[21] { 0x7E, 0xA0, 0x13, 0x03, 0x41, type, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x02, 0xC1, 0x00, 0x00, 0x00, PacketNoo, 0x00, 0x00, 0x7E };
            // gncmd = new byte[27] { 0x7E, 0xA0, 0x19, 0x03, 0x21, 0x32, 0x6F, 0xD8, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x91, 0x53, 0x7E };
            //   }
            //   byte[] gncmd = new byte[10] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00,0x1C };
            //byte[] cmd = new byte[13] { 0x42, 0x53, 0x53, 0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0xF8, 0xFF, 0xFF, 0xFF, 0x00 };
            if (gncmd.Length == 9)
            {
                byte cm = 1;
                fcs_cal(gncmd, cm);
            }
            if (gncmd.Length > 9)
            {
                byte cm = 1;
                hcs_cal(gncmd, cm);
                fcs_cal(gncmd, cm);
            }
            string[] rcvArray = new string[0];
            int payload = 0;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardInBuffer();
            newline = true;
            StrInTextBox = "Sending I - GETRequestNext........";
            //  textBox2.AppendText(Environment.NewLine);
            this.Invoke(new EventHandler(DisplayText));

            // textBox2.AppendText(Environment.NewLine);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            StrInTextBox = ByteToHex(comBuffer);
            textBox1.ForeColor = Color.Red;
            this.Invoke(new EventHandler(DisplayText));
            while (true)
            {
                try
                {
                    //   con.Open();

                    //string db1 = "insert into DataPorts  ([Port_Data]) values('" + sb + "')";
                    //cmd = new OleDbCommand(db1, con);
                    //cmd.ExecuteScalar();
                    serialPort1.ReadTimeout = 8000;
                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                    rcvArray1[rcvArray1.Length - 1] = data;
                    chckdata = chckdata + data;
                    if (realdata && rcvArray.Length == 3 && data == "FF")
                    {
                        rcvArray = new string[0];
                        chckdata = "";
                        realdata = false;
                    }
                    //if (rcvArray.Length == 3 && data != "FF")
                    //{
                    //    //  rcvArray = new string[0];
                    //    //   chckdata = "";
                    //    realdata = true;
                    //}

                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }
                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {
                        string pay = chckdata.Substring(2, 4);
                        //string g = "A1";
                        //string h = "2E";
                        Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                        //   string SupportedParaInBin = Convert.ToString(Convert.ToInt16(h, 16), 2);
                        string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                        string g1 = SupportedParaInBin1.Remove(0, 5);
                        Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                        Int32 d = ftday1 << 8;
                        payload = ftday | d;
                        Array.Resize(ref rcvArray, rcvArray.Length + 3);
                        //rcvArray[rcvArray.Length - 3] = "42";
                        //rcvArray[rcvArray.Length - 2] = "53";
                        //rcvArray[rcvArray.Length - 1] = "53";
                        //  rcvArray[rcvArray.Length - 3] = "41";
                        //  rcvArray[rcvArray.Length - 4] = chckdata.Substring(chckdata.Length - 8, 2);
                        rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                        rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                        rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                        realdata = true;


                    }
                    //if (chckdata.Length == 30)
                    //{
                    //    blk = (Int32.Parse(chckdata.Substring(29, 2), NumberStyles.HexNumber));
                    //}

                    if (realdata == true && rcvArray.Length == payload + 1)
                    //  if (rcvArray.Length == payload + 13)
                    {
                        dwnldsuccess = true;
                        //  attemp = 0;
                        break;
                    }


                }
                catch (TimeoutException o)
                {
                    attemp++;
                    dwnldsuccess = false;
                    //MessageBox.Show("Attemp" + attemp.ToString());
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    break;
                }

            }
            byte[] bytesa = new byte[rcvArray1.Length];
            for (int i = 0; i < rcvArray1.Length; i++)
            {
                bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
            }
            //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
            if (dwnldsuccess == true)
            {
                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                hcs_cal(bytesa, cm);
                fcs_cal(bytesa, cm);
                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {
                    // PacketNo++;
                }
                else
                {

                }
            }
            if (rcvArray1.Length != 0)
            {
                newline = true;
                //if (rcvArray1[12] == "02")
                //{
                //    StrInTextBox = "GetResponseWithDataBlock...(OK)";
                //    block = true;
                //}
                //else
                //{
                StrInTextBox = "Received I frame  -GetResponseWithDataBlock...(OK)";
                //   }
                //  textBox2.AppendText(Environment.NewLine);
                this.Invoke(new EventHandler(DisplayText));
                // 

                newline = true;

                int bytes1 = rcvArray1.Length;
                StrInTextBox = "";
                //  byte[] comBuffer1 = new byte[bytes1];
                string[] comBuffer1 = new string[bytes1];
                // serialPort1.Read(comBuffer1, 0, bytes1);
                Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                //  StrInTextBox = ByteToHex(comBuffer1);
                for (int r = 0; r < comBuffer1.Length; r++)
                {
                    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                }
                textBox1.ForeColor = Color.Red;
                this.Invoke(new EventHandler(DisplayText));
            }
            Int32 lenn = 0;
            if (rcvArray1[14] == "00")
            //       if (rcvArray1[12] == "02")
            {
                if (rcvArray1[20] == "82")
                {
                    lenn = (Int32.Parse(rcvArray1[21] + rcvArray1[22], NumberStyles.HexNumber));
                    int ln = rcvArray11.Length;

                    Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 26);
                    // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                    Array.Copy(rcvArray1, 23, rcvArray11, ln, rcvArray1.Length - 26);

                    blockdta = blockdta + chckdata.Substring(46, chckdata.Length - 52);
                    chckdata = "";

                }
                if (rcvArray1[20] == "81")
                {
                    lenn = (Int32.Parse(rcvArray1[21], NumberStyles.HexNumber));
                    int ln = rcvArray11.Length;

                    Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 25);
                    // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                    Array.Copy(rcvArray1, 22, rcvArray11, ln, rcvArray1.Length - 25);

                    blockdta = blockdta + chckdata.Substring(44, chckdata.Length - 50);
                    chckdata = "";

                }
                if (rcvArray1[20] != "81" && rcvArray1[20] != "82")
                {
                    
                    lenn = (Int32.Parse(rcvArray1[21], NumberStyles.HexNumber));
                    int ln = rcvArray11.Length;

                    Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 24);

                    Array.Copy(rcvArray1, 21, rcvArray11, ln, rcvArray1.Length - 24);
                    blockdta = blockdta + chckdata.Substring(42, chckdata.Length - 48);
                    chckdata = "";

                }
                //int ln = MasterArray.Length;

                //Array.Resize(ref MasterArray, ln + rcvArray1.Length - 26);
                //// Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                //Array.Copy(rcvArray1, 23, MasterArray, ln, rcvArray1.Length - 26);
              
                //blockdta = blockdta + chckdata.Substring(42, chckdata.Length - 48);
                //chckdata = "";
                PacketNo++;
                PacketNoo++;
                if (PacketNo == 01)
                {
                    type = (byte)Int32.Parse("54", System.Globalization.NumberStyles.HexNumber);
                }
                if (PacketNo == 02)
                {
                    type = (byte)Int32.Parse("76", System.Globalization.NumberStyles.HexNumber);
                }
                if (PacketNo == 03)
                {
                    type = (byte)Int32.Parse("98", System.Globalization.NumberStyles.HexNumber);
                }
                if (PacketNo == 04)
                {
                    type = (byte)Int32.Parse("BA", System.Globalization.NumberStyles.HexNumber);
                }
                if (PacketNo == 05)
                {
                    type = (byte)Int32.Parse("DC", System.Globalization.NumberStyles.HexNumber);
                }
                if (PacketNo == 06)
                {
                    type = (byte)Int32.Parse("FE", System.Globalization.NumberStyles.HexNumber);
                }
                if (PacketNo == 07)
                {
                    type = (byte)Int32.Parse("10", System.Globalization.NumberStyles.HexNumber);

                }
                if (PacketNo == 08)
                {
                    PacketNo = 00;
                    type = 0x32;
                }
                getrequestdata();
            }
            if (rcvArray1[14] == "01")
            {
                if (rcvArray1[20] == "82")
                {
                    lenn = (Int32.Parse(rcvArray1[21] + rcvArray1[22], NumberStyles.HexNumber));
                    int ln = rcvArray11.Length;

                    Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 26);
                    // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                    Array.Copy(rcvArray1, 23, rcvArray11, ln, rcvArray1.Length - 26);

                    blockdta = blockdta + chckdata.Substring(46, chckdata.Length - 52);
                    chckdata = "";

                }
                if (rcvArray1[20] == "81")
                {
                    lenn = (Int32.Parse(rcvArray1[21], NumberStyles.HexNumber));
                    int ln = rcvArray11.Length;

                    Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 25);
                    // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                    Array.Copy(rcvArray1, 22, rcvArray11, ln, rcvArray1.Length - 25);

                    blockdta = blockdta + chckdata.Substring(44, chckdata.Length - 50);
                    chckdata = "";

                }
                if (rcvArray1[20] != "81" && rcvArray1[20] != "82")
                {

                    lenn = (Int32.Parse(rcvArray1[20], NumberStyles.HexNumber));
                    int ln = rcvArray11.Length;
                    Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 24);

                    Array.Copy(rcvArray1, 21, rcvArray11, ln, rcvArray1.Length - 24);
                    blockdta = blockdta + chckdata.Substring(42, chckdata.Length - 48);
                    chckdata = "";

                }
                compltedwldblock = true;
                // break;
            }
        }
        byte PacketNo = 0x00;
        byte PacketNoo = 0x00;
        byte type = 0x32;
        bool compltedwldblock = false;
        Int32 blk;
        public void getrequest()
        {
            compltedwldblock = false;
            string[] rcvArray1 = new string[0];
            string[] MasterArrayy = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
           
            byte[] gncmd = new byte[0];
            //if (radioButton1.Checked == true)
            //{
            //     gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x93, 0x0F, 0x01, 0x7E };
            //}
            //if (radioButton2.Checked == true)
            //{
            if (bytetype == "1byte")
            {
                byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
               // gncmd = new byte[27] { 0x7E, 0xA0, 0x19, b1, b2, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x00, 0x00, 0x7E };
                // gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                gncmd = new byte[21] { 0x7E, 0xA0, 0x13, b1, b2, type, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x02, 0xC1, 0x00, 0x00, 0x00, PacketNoo, 0x00, 0x00, 0x7E };
            }
            if (bytetype == "2byte")
            {
                byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
              //  gncmd = new byte[28] { 0x7E, 0xA0, 0x1A, b1, b11, b2, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x00, 0x00, 0x7E };
                // gncmd = new byte[10] { 0x7E, 0xA0, 0x08, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                gncmd = new byte[22] { 0x7E, 0xA0, 0x14, b1,b11, b2, type, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x02, 0xC1, 0x00, 0x00, 0x00, PacketNoo, 0x00, 0x00, 0x7E };
            }
            if (bytetype == "4byte")
            {
                byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                soradd = 4;
                desadd = 1;
              //  gncmd = new byte[30] { 0x7E, 0xA0, 0x1C, b1, b11, b2, b21, b211, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x0F, 0x00, 0x00, 0x28, 0x00, 0x00, 0xFF, 0x02, 0x00, 0x00, 0x00, 0x7E };
                //  gncmd = new byte[12] { 0x7E, 0xA0, 0x0A, b1, b11, b2, b21, b211, 0x93, 0x00, 0x00, 0x7E };
                gncmd = new byte[24] { 0x7E, 0xA0, 0x16, b1, b11, b2,b21,b211, type, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x02, 0xC1, 0x00, 0x00, 0x00, PacketNoo, 0x00, 0x00, 0x7E };
            }
          //  gncmd = new byte[21] { 0x7E, 0xA0, 0x13, 0x03, 0x41, type, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x02, 0xC1, 0x00, 0x00, 0x00, PacketNoo, 0x00, 0x00, 0x7E };
        
            if (gncmd.Length == 9)
            {
                byte cm = 1;
                fcs_cal(gncmd, cm);
            }
            if (gncmd.Length > 9)
            {
                byte cm = 1;
                hcs_cal(gncmd, cm);
                fcs_cal(gncmd, cm);
            }
            string[] rcvArray = new string[0];
            int payload = 0;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardInBuffer();
            newline = true;
            StrInTextBox = "Sending I - GETRequestNext........";
            //  textBox2.AppendText(Environment.NewLine);
            this.Invoke(new EventHandler(DisplayText));

            // textBox2.AppendText(Environment.NewLine);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            StrInTextBox = ByteToHex(comBuffer);
            textBox1.ForeColor = Color.Red;
            this.Invoke(new EventHandler(DisplayText));
            while (true)
            {
                try
                {
                    //   con.Open();

                    //string db1 = "insert into DataPorts  ([Port_Data]) values('" + sb + "')";
                    //cmd = new OleDbCommand(db1, con);
                    //cmd.ExecuteScalar();
                    serialPort1.ReadTimeout = 8000;
                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                    rcvArray1[rcvArray1.Length - 1] = data;
                    chckdata = chckdata + data;
                    if (realdata && rcvArray.Length == 3 && data == "FF")
                    {
                        rcvArray = new string[0];
                        chckdata = "";
                        realdata = false;
                    }
                    //if (rcvArray.Length == 3 && data != "FF")
                    //{
                    //    //  rcvArray = new string[0];
                    //    //   chckdata = "";
                    //    realdata = true;
                    //}

                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }
                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {
                        string pay = chckdata.Substring(2, 4);
                        //string g = "A1";
                        //string h = "2E";
                        Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                        //   string SupportedParaInBin = Convert.ToString(Convert.ToInt16(h, 16), 2);
                        string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                        string g1 = SupportedParaInBin1.Remove(0, 5);
                        Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                        Int32 d = ftday1 << 8;
                        payload = ftday | d;
                        Array.Resize(ref rcvArray, rcvArray.Length + 3);
                        //rcvArray[rcvArray.Length - 3] = "42";
                        //rcvArray[rcvArray.Length - 2] = "53";
                        //rcvArray[rcvArray.Length - 1] = "53";
                        //  rcvArray[rcvArray.Length - 3] = "41";
                        //  rcvArray[rcvArray.Length - 4] = chckdata.Substring(chckdata.Length - 8, 2);
                        rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                        rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                        rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                        realdata = true;


                    }
                    //if (chckdata.Length == 30)
                    //{
                    //    blk = (Int32.Parse(chckdata.Substring(29, 2), NumberStyles.HexNumber));
                    //}

                    if (realdata == true && rcvArray.Length == payload + 1)
                    //  if (rcvArray.Length == payload + 13)
                    {
                        dwnldsuccess = true;
                        //  attemp = 0;
                        break;
                    }


                }
                catch (TimeoutException o)
                {
                    attemp++;
                    dwnldsuccess = false;
                    //MessageBox.Show("Attemp" + attemp.ToString());
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    break;
                }

            }
            byte[] bytesa = new byte[rcvArray1.Length];
            for (int i = 0; i < rcvArray1.Length; i++)
            {
                bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
            }
            //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
            if (dwnldsuccess == true)
            {
                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                hcs_cal(bytesa, cm);
                fcs_cal(bytesa, cm);
                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {
                   // PacketNo++;
                }
                else
                {

                }
            }
            if (rcvArray1.Length != 0)
            {
                newline = true;
                //if (rcvArray1[12] == "02")
                //{
                //    StrInTextBox = "GetResponseWithDataBlock...(OK)";
                //    block = true;
                //}
                //else
                //{
                StrInTextBox = "Received I frame  -GetResponseWithDataBlock...(OK)";
             //   }
                //  textBox2.AppendText(Environment.NewLine);
                this.Invoke(new EventHandler(DisplayText));
                // 

                newline = true;

                int bytes1 = rcvArray1.Length;
                StrInTextBox = "";
                //  byte[] comBuffer1 = new byte[bytes1];
                string[] comBuffer1 = new string[bytes1];
                // serialPort1.Read(comBuffer1, 0, bytes1);
                Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                //  StrInTextBox = ByteToHex(comBuffer1);
                for (int r = 0; r < comBuffer1.Length; r++)
                {
                    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                }
                textBox1.ForeColor = Color.Red;
                this.Invoke(new EventHandler(DisplayText));
            }
            if (rcvArray1[11]+rcvArray1[12]=="C402"&&rcvArray1[14] == "00")
         //       if (rcvArray1[12] == "02")
            {
               
                int ln = MasterArray.Length;
                int lln = MasterArrayy.Length;
                if (rcvArray1[20] == "82")
                {
                    obsisdatalen = (Int32.Parse((rcvArray1[21] + rcvArray1[22]), NumberStyles.HexNumber));
                    noofobisis = (Int32.Parse((rcvArray1[24]), NumberStyles.HexNumber));
                  //  obsisdatalen = obsisdatalen - 2;
                }
                else
                {
                    obsisdatalen = (Int32.Parse((rcvArray1[20]), NumberStyles.HexNumber));
                }
                Array.Resize(ref MasterArray, ln + rcvArray1.Length - 26);
                // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                Array.Copy(rcvArray1, 23, MasterArray, ln, rcvArray1.Length - 26);

                Array.Resize(ref MasterArrayy, lln + rcvArray1.Length - 26);
                Array.Copy(rcvArray1, 23, MasterArrayy, lln, rcvArray1.Length - 26);
                if (obsisdatalen == MasterArrayy.Length)
                {
                    PacketNo++;
                    PacketNoo++;
                    if (PacketNo == 01)
                    {
                        type = (byte)Int32.Parse("54", System.Globalization.NumberStyles.HexNumber);
                    }
                    if (PacketNo == 02)
                    {
                        type = (byte)Int32.Parse("76", System.Globalization.NumberStyles.HexNumber);
                    }
                    if (PacketNo == 03)
                    {
                        type = (byte)Int32.Parse("98", System.Globalization.NumberStyles.HexNumber);
                    }
                    if (PacketNo == 04)
                    {
                        type = (byte)Int32.Parse("BA", System.Globalization.NumberStyles.HexNumber);
                    }
                    if (PacketNo == 05)
                    {
                        type = (byte)Int32.Parse("DC", System.Globalization.NumberStyles.HexNumber);
                    }
                    if (PacketNo == 06)
                    {
                        type = (byte)Int32.Parse("FE", System.Globalization.NumberStyles.HexNumber);
                    }
                    if (PacketNo == 07)
                    {
                        type = (byte)Int32.Parse("10", System.Globalization.NumberStyles.HexNumber);

                    }
                    if (PacketNo == 08)
                    {
                        PacketNo = 00;
                        type = 0x32;
                    }
                    getrequest();
                }
                else
                {
                    MessageBox.Show("Courrpted Data");

                }
            }
            if (rcvArray1[11]+rcvArray1[12]=="C402"&&rcvArray1[14] == "01")
            {
                if (rcvArray1[20] == "82")
                {
                    obsisdatalen = (Int32.Parse((rcvArray1[21] + rcvArray1[22]), NumberStyles.HexNumber));
                    noofobisis = (Int32.Parse((rcvArray1[24]), NumberStyles.HexNumber));
                   // obsisdatalen = obsisdatalen - 2;
                }
                else
                {
                    obsisdatalen = (Int32.Parse((rcvArray1[20]), NumberStyles.HexNumber));
                }
                int ln = MasterArray.Length;
                int lln = MasterArrayy.Length;
                Array.Resize(ref MasterArray, ln + rcvArray1.Length - 26);
                // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                Array.Copy(rcvArray1, 23, MasterArray, ln, rcvArray1.Length - 26);

                Array.Resize(ref MasterArrayy, lln + rcvArray1.Length - 26);
                Array.Copy(rcvArray1, 23, MasterArrayy, lln, rcvArray1.Length - 26);
                if (obsisdatalen == MasterArrayy.Length)
                {
                    compltedwldblock = true;
                }
                else
                {
                    compltedwldblock = false;
                    MessageBox.Show("Courrpted Data");
                }
               // break;
            }
            if (compltedwldblock == true)
            {
                compltedwldblock = false;
               // disconnt();
                string g = "";
                string[] rcvArray12 = new string[0];
                string[] rcvArray123 = new string[0];
                for (int r = 0; r < MasterArray.Length; r++)
                {
                    g = g + MasterArray[r];
                    if (g.Length == 38)
                     //   if (g.Length == 36)
                    {
                        Array.Resize(ref rcvArray12, rcvArray12.Length + 1);
                        rcvArray12[rcvArray12.Length - 1] = g;
                        string h = g.Substring(g.Length - 2, 2);
                        string at = g.Substring(8, 2);
                        if (rcvArray12.Length == 64)
                        {

                        }
                        if (h == "02")
                        {
                            Int32 att12 = Int32.Parse(h, NumberStyles.HexNumber)*8;
                            r = r + att12 + 2;
                            Int32 sub = Convert.ToInt32(MasterArray[r])*6;
                            r = r + sub;
                        }
                        if (h == "03")
                        {
                            Int32 att12 = Int32.Parse(h, NumberStyles.HexNumber) * 8;
                            r = r + att12 + 2;
                            Int32 sub = Convert.ToInt32(MasterArray[r]) * 6;
                            r = r + sub;
                        }
                        if (h == "05")
                        {
                            Int32 att12 = Int32.Parse(h, NumberStyles.HexNumber) * 8;
                            r = r + att12 + 2;
                            Int32 sub = Convert.ToInt32(MasterArray[r]) * 6;
                            r = r + sub;
                        }
                        if (h == "08")
                        {
                            Int32 att12 = Int32.Parse(h, NumberStyles.HexNumber) * 8;
                            r = r + att12 + 2;
                            Int32 sub = Convert.ToInt32(MasterArray[r]) * 6;
                            r = r + sub;
                        }
                      //  if (h == "09"&&at=="08")
                         if (h == "09")
                        {
                            Int32 att12 = Int32.Parse(h, NumberStyles.HexNumber) * 8;
                            r = r + att12 + 2;
                            Int32 sub = Convert.ToInt32(MasterArray[r]) * 6;
                            r = r + sub;
                        }
                      //  if (h == "09"&&at=="0F")
                        //    if (h == "09")
                        //{
                        //    Int32 att12 = Int32.Parse(h, NumberStyles.HexNumber) * 8;
                        //    r = r + att12 + 2;
                        //    Int32 sub = Convert.ToInt32(MasterArray[r]) * 6;
                        //    r = r + sub;
                        //}
                        if (h == "0A")
                        {
                            Int32 att12 = Int32.Parse(h, NumberStyles.HexNumber) * 8;
                            r = r + att12 + 2;
                            Int32 sub = Convert.ToInt32(MasterArray[r]) * 6;
                            r = r + sub;
                        }
                      //  if (h == "04" && at == "16")
                            if (h == "04")
                        {
                            Int32 att12 = Int32.Parse(h, NumberStyles.HexNumber) * 8;
                            r = r + att12 + 2;
                            Int32 sub = Convert.ToInt32(MasterArray[r]) * 6;
                            r = r + sub;
                        }
                        g = "";

                    }
                }
                string type1 = "";
                string type2 = "";
                for (int y = 0; y < rcvArray12.Length; y++)
                {
                    //////no security////////////////////////
                    //if (cmdch == "no")
                    //{
                        class1 = Int32.Parse(rcvArray12[y].Substring(8, 2), NumberStyles.HexNumber).ToString();
                        ver = Int32.Parse(rcvArray12[y].Substring(12, 2), NumberStyles.HexNumber).ToString();
                        att = Int32.Parse(rcvArray12[y].Substring(36, 2), NumberStyles.HexNumber).ToString();
                        obs = Int32.Parse(rcvArray12[y].Substring(18, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(20, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(22, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(24, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(26, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(28, 2), NumberStyles.HexNumber).ToString();
                 //   }
                    ///////////////////no security////////////
                    //////low security////////////////////////
                    //if (cmdch == "low")
                    //{
                    //    class1 = Int32.Parse(rcvArray12[y].Substring(24, 2), NumberStyles.HexNumber).ToString();
                    //    ver = Int32.Parse(rcvArray12[y].Substring(28, 2), NumberStyles.HexNumber).ToString();
                    //    att = Int32.Parse(rcvArray12[y].Substring(52, 2), NumberStyles.HexNumber).ToString();
                    //    obs = Int32.Parse(rcvArray12[y].Substring(34, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(36, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(38, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(40, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(42, 2), NumberStyles.HexNumber).ToString() + "." + Int32.Parse(rcvArray12[y].Substring(44, 2), NumberStyles.HexNumber).ToString();
                    //}
                   //////////////low security/////////////////
                    if (class1 == "1")
                    {
                        type1 = "DATA";
                    }
                    if (class1 == "8")
                    {
                        type1 = "Clock";
                        type2 = "with Action";
                    }
                    if (class1 == "3")
                    {
                        type1 = "Register";
                        type2 = "with Action";
                    }
                    if (class1 == "4")
                    {
                        type1 = "Extended register";
                        type2 = "with Action";
                    }
                    if (class1 == "7")
                    {
                        type1 = "Proflie generic";
                        type2 = "with Action";
                    }
                    if (class1 == "22")
                    {
                        type1 = "Single action schedule";
                        type2 = "with Action";
                    }
                    if (class1 == "15")
                    {
                        type1 = "Association LN";
                        type2 = "with Action";
                    }
                    if (class1 == "20")
                    {
                        type1 = "Active Calender";
                        type2 = "with Action";
                    }
                    if (obs.Contains("255"))
                    {

                        Array.Resize(ref rcvArray123, rcvArray123.Length + 1);
                        if (type1 == "DATA")
                        {
                            rcvArray123[rcvArray123.Length - 1] = "Class" + class1 + "v" + ver + ":" + type1 + "(" + obs + ")";
                        }
                        if (type1 != "DATA")
                        {
                            rcvArray123[rcvArray123.Length - 1] = "Class" + class1 + "v" + ver + ":" + type1 + "(" + obs + ")"+"("+type2+")";
                        }
                    }
                }
                TreeNode tNode;
                int len = rcvArray123.Length;
                obsarray = new string[len];
                Array.Copy(rcvArray123, obsarray, rcvArray123.Length);

                for (int y = 0; y < rcvArray123.Length; y++)
                {
                    att1 = new string[0];
                    int start = 5;
                    int end = rcvArray123[y].IndexOf("v", start);
                    classid = rcvArray123[y].Substring(start, end - start);
                    classvalue();
                    tNode = treeView1.Nodes.Add(rcvArray123[y]);
                    for (int t = 0; t < att1.Length; t++)
                    {
                        treeView1.Nodes[y].Nodes.Add(att1[t]);
                        //treeView1.Nodes[0].Nodes[1].Nodes.Add("Excel Tutorial");
                    }
                    //  treeView1.Nodes[0].Nodes.Add("Net-informations.com");
                    //treeView1.Nodes[0].Nodes[0].Nodes.Add("CLR");
                }


                MessageBox.Show("");
            }
           

        }
        string [] obsarray = new string[0];
        public void classvalue()
        {
            if (classid == "1")
            {
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "1.logical name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "2.Value(R)";

            }
            if (classid == "3")
            {
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "1.logical name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "2.Value(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "3.Scaler unit(R)";
            }
            if (classid == "22")
            {
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "1.logical name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "2.Executed Script(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "3.Type(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "4.Execution Time(R)";
            }
            if (classid == "4")
            {
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "1.logical name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "2.Value(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "3.Scaler unit(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "4.Status(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "5.Capture Time(R)";
            }
            if (classid == "7")
            {
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "1.logical name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "2.Buffer(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "3.Capture object(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "4.Capture period(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "5.Sort method(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "6.Sort object(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "7.Entries in use(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "8.Proflic entries(R)";

            }
            if (classid == "8")
            {
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "1.logical name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "2.Time(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "3.Time zone(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "4.Status(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "5.Daylight saving begin(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "6.Daylight saving end(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "7.Daylight saving deviation(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "8.Daylight saving enabled(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "9.Clock base(R)";

            }
            if (classid == "15")
            {
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "1.logical name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "2.Object list(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "3.Associated partners(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "4.Application context name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "5.DLMS context info(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "6.Authentication mechanism name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "7.Secret(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "8.Association name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "9.Security setup(R)";

            }
            if (classid == "20")
            {
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "1.logical name(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "2.Calender name active(R) ";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "3.Season proflie active(R) ";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "4.Week profile table active(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "5.Day profile table active(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "6.Calender name passive(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "7.Season proflie passive(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "8.Week profile table passive(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "9.Day profile table passive(R)";
                Array.Resize(ref att1, att1.Length + 1);
                att1[att1.Length - 1] = "10.Active passive calender Time(R)";

            }


        }
        private void button1_Click(object sender, EventArgs e)
        {
            SNRM();
            CSOEM();
            objectlist();
         //   int g = rcvArray123.Length;
           disconnt();
           //workbook.SaveAs(excelpath, ConflictResolution: Excel.XlSaveConflictResolution.xlLocalSessionChanges);
           //workbook = appExl.Workbooks.Open(excelpath, Missing.Value, Missing.Value,
           //   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value,
           //   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value);
           //appExl.Visible = true;
           //appExl.UserControl = true;
            }
        private string ByteToHex(byte[] comByte)
        {

            //create a new StringBuilder object

            StringBuilder builder = new StringBuilder(comByte.Length * 3);

            //loop through each byte in the array

            foreach (byte data in comByte)

                //convert the byte to a string and add to the stringbuilder

                builder.Append(Convert.ToString(data, 16).PadLeft(2, '0').PadRight(3, ' '));

            //return the converted value

            return builder.ToString().ToUpper();

        }
        float Ir = 0; string fltData;
      
        public void Point(string Dat)
        {
            string PointDat = FieldData.Substring(2, 2);
            if (PointDat == "00")
            { 
               // fltData = DatainDec[0];
                fltData = "10^0";
            }
            if (PointDat == "01")
            {
                // fltData = DatainDec[0];
                fltData = "10^1";
            }
            if (PointDat == "02")
            {
                // fltData = DatainDec[0];
                fltData = "10^2";
            }
            if (PointDat == "03")
            {
                // fltData = DatainDec[0];
                fltData = "10^3";
            }
            if (PointDat == "04")
            {
                // fltData = DatainDec[0];
                fltData = "10^4";
            }
            if (PointDat == "FF")
            {
               // Ir = float.Parse(DatainDec[0]) / 10;
              //  fltData = Ir.ToString();
                fltData = "10^-1";
            }
            if (PointDat == "FE")
            {
              //  Ir = float.Parse(DatainDec[0]) / 100;
                //fltData = Ir.ToString();
                fltData = "10^-2";
            }
            if (PointDat == "FD")
            {
                //Ir = float.Parse(DatainDec[0]) / 1000;
                //fltData = Ir.ToString();
                fltData = "10^-3";
                   
            }
            if (PointDat == "FC")
            {
                //Ir = float.Parse(DatainDec[0]) / 10000;
                //fltData = Ir.ToString();
                fltData = "10^-4";
            }
            if (PointDat == "FB")
            {
                //Ir = float.Parse(DatainDec[0]) / 100000;
                //fltData = Ir.ToString();
                fltData = "10^-5";
            }
            if (PointDat == "FA")
            {
                //Ir = float.Parse(DatainDec[0]) / 1000000;
                //fltData = Ir.ToString();
                fltData = "10^-6";
            }
            string unitDat = FieldData.Substring(6, 2);
            unit(unitDat);
            fltData = fltData + unitdata ;
        }
        public void SNRM()
        {
            newline = false;
            int bytes1 = 0;
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];
            if (cmdch=="no")
            {
                if (bytetype == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);

                    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytetype == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 2;
                    desadd = 1;
                    gncmd = new byte[10] { 0x7E, 0xA0, 0x08, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytetype == "4byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                    byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                    byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 4;
                    desadd = 1;
                    gncmd = new byte[12] { 0x7E, 0xA0, 0x09, b1, b11, b2, b21, b211, 0x93, 0x00, 0x00, 0x7E };
                }
              //  gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x93, 0x00, 0x00, 0x7E };
            }
            if (cmdch == "low")
            {
                if (bytetype == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);

                    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytetype == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);

                    gncmd = new byte[10] { 0x7E, 0xA0, 0x08, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytetype == "4byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                    byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                    byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 4;
                    desadd = 1;
                    gncmd = new byte[12] { 0x7E, 0xA0, 0x0A, b1, b11, b2, b21, b211, 0x93, 0x00, 0x00, 0x7E };
                }
               // gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x41, 0x93, 0x00, 0x00, 0x7E };
            }
            //   byte[] gncmd = new byte[10] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00,0x1C };
            //byte[] cmd = new byte[13] { 0x42, 0x53, 0x53, 0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0xF8, 0xFF, 0xFF, 0xFF, 0x00 };
            if (gncmd.Length == 9)
            {
                byte cm = 1;
                fcs_cal(gncmd, cm);
            }
            if (gncmd.Length > 9)
            {
                byte cm = 1;
                hcs_cal(gncmd, cm);
                fcs_cal(gncmd, cm);
            }
            string[] rcvArray = new string[0];
            string[] rcvArray1 = new string[0];
            Int32 payload = 0;

            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);

            textBox1.Text = "Sending SNRM...";
            textBox1.ForeColor = Color.Red;
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            StrInTextBox = ByteToHex(comBuffer);
            textBox1.ForeColor = Color.Red;
            this.Invoke(new EventHandler(DisplayText));

            // newline = true;
            // StrInTextBox = "Received UA frame  - ...(OK)";
            // //  textBox2.AppendText(Environment.NewLine);
            // this.Invoke(new EventHandler(DisplayText));
            //// 

            // newline = true;

            //bytes1 = serialPort1.BytesToRead;

            // byte[] comBuffer1 = new byte[bytes1];

            // serialPort1.Read(comBuffer1, 0, bytes1);
            // //  Array.Copy(gncmd, comBuffer1, gncmd.Length);
            // StrInTextBox = ByteToHex(comBuffer1);
            // textBox2.ForeColor = Color.Red;
            // this.Invoke(new EventHandler(DisplayText));
            while (true)
            {
                try
                {
                    //   con.Open();

                    //string db1 = "insert into DataPorts  ([Port_Data]) values('" + sb + "')";
                    //cmd = new OleDbCommand(db1, con);
                    //cmd.ExecuteScalar();

                    serialPort1.ReadTimeout = 8000;
                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                    rcvArray1[rcvArray1.Length - 1] = data;
                    chckdata = chckdata + data;
                    if (realdata && rcvArray.Length == 3 && data == "FF")
                    {
                        rcvArray = new string[0];
                        chckdata = "";
                        realdata = false;
                    }
                    //if (rcvArray.Length == 3 && data != "FF")
                    //{
                    //    //  rcvArray = new string[0];
                    //    //   chckdata = "";
                    //    realdata = true;
                    //}

                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }
                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {
                        string pay = chckdata.Substring(2, 4);
                        //string g = "A1";
                        //string h = "2E";
                        Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                        //   string SupportedParaInBin = Convert.ToString(Convert.ToInt16(h, 16), 2);
                        string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                        string g1 = SupportedParaInBin1.Remove(0, 5);
                        Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                        Int32 d = ftday1 << 8;
                        payload = ftday | d;
                        Array.Resize(ref rcvArray, rcvArray.Length + 3);
                        //rcvArray[rcvArray.Length - 3] = "42";
                        //rcvArray[rcvArray.Length - 2] = "53";
                        //rcvArray[rcvArray.Length - 1] = "53";
                        //  rcvArray[rcvArray.Length - 3] = "41";
                        //  rcvArray[rcvArray.Length - 4] = chckdata.Substring(chckdata.Length - 8, 2);
                        rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                        rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                        rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                        realdata = true;


                    }
                    //else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    //{
                    //    string pay = chckdata.Substring(2, 4);
                    //    realdata = true;


                    if (realdata == true && rcvArray.Length == payload + 1)
                    //  if (rcvArray.Length == payload + 13)
                    {
                        dwnldsuccess = true;
                        //  attemp = 0;
                        break;
                    }
                    //else if (chckdata.Length >= 8 && chckdata.Contains("016FEF7E"))
                    //{

                    //  //  realdata = true;
                    //  //  dwnldsuccess = true;
                    //    break;
                    //}


                }
                catch (TimeoutException o)
                {
                    //  attemp++;
                    dwnldsuccess = false;
                    //MessageBox.Show("Attemp" + attemp.ToString());
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    newline = true;
                    StrInTextBox = "Received UA frame  - ..";
                    this.Invoke(new EventHandler(DisplayText));
                    StrInTextBox = "......NOT OK";
                    this.Invoke(new EventHandler(DisplayText));
                    break;
                }

            }
            if (dwnldsuccess == true)
            {
                byte[] bytesa = new byte[rcvArray1.Length];
                for (int i = 0; i < rcvArray1.Length; i++)
                {
                    bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
                }
                int g = 3;

                string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g], 16), 2);
                while (SupportedParaInBin.Length < 8)
                    SupportedParaInBin = "0" + SupportedParaInBin;
                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                {
                    desadd = desadd + 1;
                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;
                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                    {
                        desadd = desadd + 1;
                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            desadd = desadd + 1;
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                            {
                                desadd = desadd + 1;
                            }
                            else
                            {
                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;

                            }
                        }
                    }
                    else
                    {

                    }

                }
                else
                {
                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;
                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                    {
                        soradd = soradd + 1;
                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            soradd = soradd + 1;
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                            {
                                soradd = soradd + 1;
                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;
                            }
                        }
                    }
                }
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                //if (dwnldsuccess == true)
                //{
                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                hcs_cal(bytesa, cm);
                fcs_cal(bytesa, cm);
                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    textBox1.ForeColor = Color.Blue;
                    //  textBox2.AppendText(Environment.NewLine);
                    this.Invoke(new EventHandler(DisplayText));
                    // 

                    newline = true;

                    bytes1 = rcvArray1.Length;
                    StrInTextBox = "";
                    //  byte[] comBuffer1 = new byte[bytes1];
                    string[] comBuffer1 = new string[bytes1];
                    // serialPort1.Read(comBuffer1, 0, bytes1);
                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                    //  StrInTextBox = ByteToHex(comBuffer1);
                    for (int r = 0; r < comBuffer1.Length; r++)
                    {
                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    }
                    textBox1.ForeColor = Color.Blue;
                    this.Invoke(new EventHandler(DisplayText));
                }
            }
        }

        public void CSOEM()
        {
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];
            if (cmdch == "no")
            {
              //  gncmd = new byte[57] { 0x7E, 0xA0, 0x37, 0x03, 0x21, 0x10, 0x6E, 0xFB, 0xE6, 0xE6, 0x00, 0x60, 0x29, 0xA1, 0x09, 0x06, 0x07, 0x60, 0x85, 0x74, 0x05, 0x08, 0x01, 0x01, 0xA6, 0x0A, 0x04, 0x08, 0x52, 0x45, 0x4E, 0x30, 0x30, 0x30, 0x30, 0x30, 0xBE, 0x10, 0x04, 0x0E, 0x01, 0x00, 0x00, 0x00, 0x06, 0x5F, 0x1F, 0x04, 0x00, 0x00, 0xB8, 0x1F, 0xFF, 0xFF, 0x8E, 0x99, 0x7E };
                gncmd = new byte[57] { 0x7E, 0xA0, 0x37, 0x03, 0x21, 0x10, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0x60, 0x29, 0xA1, 0x09, 0x06, 0x07, 0x60, 0x85, 0x74, 0x05, 0x08, 0x01, 0x01, 0xA6, 0x0A, 0x04, 0x08, 0x52, 0x45, 0x4E, 0x30, 0x30, 0x30, 0x30, 0x30, 0xBE, 0x10, 0x04, 0x0E, 0x01, 0x00, 0x00, 0x00, 0x06, 0x5F, 0x1F, 0x04, 0x00, 0x00, 0xB8, 0x1F, 0xFF, 0xFF, 0x00, 0x00, 0x7E };
            }
            if (cmdch == "low")
            {
                byte PASS1 = Convert.ToByte(Convert.ToChar(asspas.Substring(0, 1)));
                byte PASS2 = Convert.ToByte(Convert.ToChar(asspas.Substring(1, 1)));
                byte PASS3 = Convert.ToByte(Convert.ToChar(asspas.Substring(2, 1)));
                byte PASS4 = Convert.ToByte(Convert.ToChar(asspas.Substring(3, 1)));
                byte PASS5 = Convert.ToByte(Convert.ToChar(asspas.Substring(4, 1)));
                byte PASS6 = Convert.ToByte(Convert.ToChar(asspas.Substring(5, 1)));
                byte PASS7 = Convert.ToByte(Convert.ToChar(asspas.Substring(6, 1)));
                byte PASS8 = Convert.ToByte(Convert.ToChar(asspas.Substring(7, 1)));
              //  gncmd = new byte[82] { 126, 160, 080, 003, 065, 016, 254, 080, 230, 230, 000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, 008, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                if (bytetype == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    gncmd = new byte[82] { 126, 160, 080, b1, b2, 016, 254, 080, 230, 230, 000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, 008, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                    // gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytetype == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    gncmd = new byte[83] { 126, 160, 081, b1, b11, b2, 016, 254, 080, 230, 230, 000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, 008, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                    //  gncmd = new byte[10] { 0x7E, 0xA0, 0x07, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytetype == "4byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                    byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                    byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 4;
                    desadd = 1;
                    gncmd = new byte[85] { 126, 160, 083, b1, b11, b2, b21, b211, 016, 254, 080, 230, 230, 000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, 008, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                    //  gncmd = new byte[12] { 0x7E, 0xA0, 0x09, b1, b11, b2, b21, b211, 0x93, 0x00, 0x00, 0x7E };
                }
            }
            //   byte[] gncmd = new byte[10] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00,0x1C };
            //byte[] cmd = new byte[13] { 0x42, 0x53, 0x53, 0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0xF8, 0xFF, 0xFF, 0xFF, 0x00 };
            if (gncmd.Length == 9)
            {
                byte cm = 1;
                fcs_cal(gncmd, cm);
            }
            if (gncmd.Length > 9)
            {
                byte cm = 1;
                hcs_cal(gncmd, cm);
                fcs_cal(gncmd, cm);
            }
            string[] rcvArray = new string[0];

            int payload = 0;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            newline = true;
            StrInTextBox = "Sending I - COSEMOpenRequest...";
            //  textBox2.AppendText(Environment.NewLine);
            textBox1.ForeColor = Color.Red;
            this.Invoke(new EventHandler(DisplayText));

            // textBox2.AppendText(Environment.NewLine);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            StrInTextBox = ByteToHex(comBuffer);
            textBox1.ForeColor = Color.Red;
            this.Invoke(new EventHandler(DisplayText));
            //newline = true;
            //StrInTextBox = "Received I frame  - COSEMOpenResponse...(OK)";
            ////  textBox2.AppendText(Environment.NewLine);
            //this.Invoke(new EventHandler(DisplayText));
            //// serialPort1.ReadTimeout = 8000;

            //newline = true;

            //int bytes1 = serialPort1.BytesToRead;

            //byte[] comBuffer1 = new byte[bytes1];

            //serialPort1.Read(comBuffer1, 0, bytes1);
            ////  Array.Copy(gncmd, comBuffer1, gncmd.Length);
            //StrInTextBox = ByteToHex(comBuffer1);
            //textBox2.ForeColor = Color.Red;
            //this.Invoke(new EventHandler(DisplayText));
            while (true)
            {
                try
                {
                    //   con.Open();

                    //string db1 = "insert into DataPorts  ([Port_Data]) values('" + sb + "')";
                    //cmd = new OleDbCommand(db1, con);
                    //cmd.ExecuteScalar();
                    serialPort1.ReadTimeout = 8000;
                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                    rcvArray1[rcvArray1.Length - 1] = data;
                    chckdata = chckdata + data;
                    if (realdata && rcvArray.Length == 3 && data == "FF")
                    {
                        rcvArray = new string[0];
                        chckdata = "";
                        realdata = false;
                    }
                    //if (rcvArray.Length == 3 && data != "FF")
                    //{
                    //    //  rcvArray = new string[0];
                    //    //   chckdata = "";
                    //    realdata = true;
                    //}

                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }
                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {
                        string pay = chckdata.Substring(2, 4);
                        //string g = "A1";
                        //string h = "2E";
                        Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                        //   string SupportedParaInBin = Convert.ToString(Convert.ToInt16(h, 16), 2);
                        string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                        string g1 = SupportedParaInBin1.Remove(0, 5);
                        Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                        Int32 d = ftday1 << 8;
                        payload = ftday | d;
                        Array.Resize(ref rcvArray, rcvArray.Length + 3);
                        //rcvArray[rcvArray.Length - 3] = "42";
                        //rcvArray[rcvArray.Length - 2] = "53";
                        //rcvArray[rcvArray.Length - 1] = "53";
                        //  rcvArray[rcvArray.Length - 3] = "41";
                        //  rcvArray[rcvArray.Length - 4] = chckdata.Substring(chckdata.Length - 8, 2);
                        rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                        rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                        rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                        realdata = true;


                    }
                    if (realdata == true && rcvArray.Length == payload + 1)
                    //  if (rcvArray.Length == payload + 13)
                    {
                        dwnldsuccess = true;
                        //  attemp = 0;
                        break;
                    }
                    //else if (chckdata.Length >= 8 && chckdata.Contains("071CEA7E"))
                    //{

                    //    //  realdata = true;
                    //    //  dwnldsuccess = true;
                    //    break;
                    //}
                    //else if (chckdata.Length >= 8 && chckdata.Contains("079CDF7E"))
                    //{

                    //    //  realdata = true;
                    //    //  dwnldsuccess = true;
                    //    break;
                    //}

                }
                catch (TimeoutException o)
                {
                    attemp++;
                    dwnldsuccess = false;
                    //MessageBox.Show("Attemp" + attemp.ToString());
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    newline = true;
                    StrInTextBox = "Received UA frame  - ..";
                    this.Invoke(new EventHandler(DisplayText));
                    StrInTextBox = "......NOT OK";
                    this.Invoke(new EventHandler(DisplayText));
                    break;
                }

            }
            if (dwnldsuccess == true)
            {
                byte[] bytesa = new byte[rcvArray1.Length];
                for (int i = 0; i < rcvArray1.Length; i++)
                {
                    bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
                }
                int g = 3;

                string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g], 16), 2);
                while (SupportedParaInBin.Length < 8)
                    SupportedParaInBin = "0" + SupportedParaInBin;
                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                {
                    desadd = desadd + 1;
                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;
                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                    {
                        desadd = desadd + 1;
                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            desadd = desadd + 1;
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                            {
                                desadd = desadd + 1;
                            }
                            else
                            {
                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;

                            }
                        }
                    }
                    else
                    {

                    }

                }
                else
                {
                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
                    while (SupportedParaInBin.Length < 8)
                        SupportedParaInBin = "0" + SupportedParaInBin;
                    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                    {
                        soradd = soradd + 1;
                        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
                        while (SupportedParaInBin.Length < 8)
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                        {
                            soradd = soradd + 1;
                            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
                            while (SupportedParaInBin.Length < 8)
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
                            {
                                soradd = soradd + 1;
                                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;
                            }
                        }
                    }
                }
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                //if (dwnldsuccess == true)
                //{
                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                hcs_cal(bytesa, cm);
                fcs_cal(bytesa, cm);
                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                //  }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    //  textBox2.AppendText(Environment.NewLine);
                    textBox1.ForeColor = Color.Blue;
                    this.Invoke(new EventHandler(DisplayText));
                    // 

                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";
                    //  byte[] comBuffer1 = new byte[bytes1];
                    string[] comBuffer1 = new string[bytes1];
                    // serialPort1.Read(comBuffer1, 0, bytes1);
                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                    //  StrInTextBox = ByteToHex(comBuffer1);
                    for (int r = 0; r < comBuffer1.Length; r++)
                    {
                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    }
                    textBox1.ForeColor = Color.Blue;
                    this.Invoke(new EventHandler(DisplayText));
                }
            }
        }
        public void disconnt()
        {
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];
            
       
             //   gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x53, 0x03, 0xC7, 0x7E };
                gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x53, 0x00, 0x00, 0x7E };
            
            //   byte[] gncmd = new byte[10] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00,0x1C };
            //byte[] cmd = new byte[13] { 0x42, 0x53, 0x53, 0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0xF8, 0xFF, 0xFF, 0xFF, 0x00 };
                if (gncmd.Length == 9)
                {
                    byte cm = 1;
                    fcs_cal(gncmd, cm);
                }
                if (gncmd.Length > 9)
                {
                    byte cm = 1;
                    hcs_cal(gncmd, cm);
                    fcs_cal(gncmd, cm);
                }
            string[] rcvArray = new string[0];

            int payload = 0;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);
            newline = true;
            StrInTextBox = "Sending DISC...";
            //  textBox2.AppendText(Environment.NewLine);
            this.Invoke(new EventHandler(DisplayText));

            // textBox2.AppendText(Environment.NewLine);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            StrInTextBox = ByteToHex(comBuffer);
            textBox1.ForeColor = Color.Red;
            this.Invoke(new EventHandler(DisplayText));
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();

            while (true)
            {
                try
                {
                    //   con.Open();

                    //string db1 = "insert into DataPorts  ([Port_Data]) values('" + sb + "')";
                    //cmd = new OleDbCommand(db1, con);
                    //cmd.ExecuteScalar();
                    serialPort1.ReadTimeout = 8000;
                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                    rcvArray1[rcvArray1.Length - 1] = data;
                    chckdata = chckdata + data;
                    if (realdata && rcvArray.Length == 3 && data == "FF")
                    {
                        rcvArray = new string[0];
                        chckdata = "";
                        realdata = false;
                    }
                    //if (rcvArray.Length == 3 && data != "FF")
                    //{
                    //    //  rcvArray = new string[0];
                    //    //   chckdata = "";
                    //    realdata = true;
                    //}

                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }
                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {
                        string pay = chckdata.Substring(2, 4);
                        //string g = "A1";
                        //string h = "2E";
                        Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                        //   string SupportedParaInBin = Convert.ToString(Convert.ToInt16(h, 16), 2);
                        string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                        string g1 = SupportedParaInBin1.Remove(0, 5);
                        Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                        Int32 d = ftday1 << 8;
                        payload = ftday | d;
                        Array.Resize(ref rcvArray, rcvArray.Length + 3);
                        //rcvArray[rcvArray.Length - 3] = "42";
                        //rcvArray[rcvArray.Length - 2] = "53";
                        //rcvArray[rcvArray.Length - 1] = "53";
                        //  rcvArray[rcvArray.Length - 3] = "41";
                        //  rcvArray[rcvArray.Length - 4] = chckdata.Substring(chckdata.Length - 8, 2);
                        rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                        rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                        rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                        realdata = true;


                    }

                    if (realdata == true && rcvArray.Length == payload + 1)
                    //  if (rcvArray.Length == payload + 13)
                    {
                        dwnldsuccess = true;
                        //  attemp = 0;
                        break;
                    }

                }
                catch (TimeoutException o)
                {
                    attemp++;
                    dwnldsuccess = false;
                    //MessageBox.Show("Attemp" + attemp.ToString());
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    newline = true;
                    StrInTextBox = "Received UA frame  - ..";
                    this.Invoke(new EventHandler(DisplayText));
                    StrInTextBox = "......NOT OK";
                    this.Invoke(new EventHandler(DisplayText));
                    break;
                }

            }
            if (dwnldsuccess == true)
            {
                byte[] bytesa = new byte[rcvArray1.Length];
                for (int i = 0; i < rcvArray1.Length; i++)
                {
                    bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
                }
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                //if (dwnldsuccess == true)
                //{
                    byte cm = 1;
                    //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                    hcs_cal(bytesa, cm);
                    fcs_cal(bytesa, cm);
                    if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                    {

                    }
                    else
                    {

                    }
             //   }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    //  textBox2.AppendText(Environment.NewLine);
                    this.Invoke(new EventHandler(DisplayText));
                    // 

                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";
                    //  byte[] comBuffer1 = new byte[bytes1];
                    string[] comBuffer1 = new string[bytes1];
                    // serialPort1.Read(comBuffer1, 0, bytes1);
                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                    //  StrInTextBox = ByteToHex(comBuffer1);
                    for (int r = 0; r < comBuffer1.Length; r++)
                    {
                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    }
                    textBox1.ForeColor = Color.Red;
                    this.Invoke(new EventHandler(DisplayText));
                }
            }
        }
        private void Main_Load(object sender, EventArgs e)
        {
            string obsisdata = "0101020C02020FFF162302020FFE162102020FFE162102020FFD16FF02020FFF162C02020F00161C02020F00161B02020F01161E02020F01161F02020F01161B02020F01161C02020F0016067DC77E";
           
        }
        byte atbyte;
        string clid = "";
        Excel.Application appExl;
        Excel.Workbook workbook;
        Excel.Worksheet NwSheet;
        Excel.Range ShtRange;
        int rw;
        int col;
        string excelpath;
        string blockdta = "";
        string[] rcvArray11 = new string[0];
        public void dataextract()
        {
            PacketNo = 0x00;
            PacketNoo = 0x00;
            string path;
            string datetimestamp = string.Format("{0:yyyy-MM-dd_hh-mm-ss-tt}.txt", DateTime.Now);
           
            //Excel.Application appExl;
            //Excel.Workbook workbook;
            //Excel.Worksheet NwSheet;
            //Excel.Range ShtRange;

            excelpath = @"D:\" + datetimestamp + " OBSISCODE .xlsx";

            appExl = new Excel.Application();
            workbook = appExl.Workbooks.Add(Missing.Value);
            NwSheet = (Excel.Worksheet)workbook.ActiveSheet;
            NwSheet.Cells[1, 1] = "OBSIS_CODE ";
            //NwSheet.Cells[1, 2] = " Logical Name";
            //NwSheet.Cells[1, 1] = " ";
            //NwSheet.Cells[1, 2] = " REMARK ";
            ((Excel.Range)NwSheet.Cells[1, 1]).EntireRow.Font.Bold = true;
            ((Excel.Range)NwSheet.Cells[1, 1]).EntireRow.Font.Color = Color.Pink;
            ((Excel.Range)NwSheet.Cells[1, 1]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 2]).EntireRow.Font.Bold = true;
            //((Excel.Range)NwSheet.Cells[1, 2]).EntireRow.Font.Color = Color.Pink;
            //((Excel.Range)NwSheet.Cells[1, 2]).Interior.Color = Color.Green;
          //  Int32 at =2;
            string g ="";
          
            //if (treeView1.SelectedNode.Parent != null)
            //{int rw=
          rw = 2;
             col = 1;
             string chckdata = "";
                for (int yy = 0; yy < obsarray.Length; yy++)
                {
                    PacketNo = 0x00;
                    PacketNoo = 0x00;
                    Buffer1 = new string[0];
                  Buffer7 = new string[0];
                Buffer8 = new string[0];
                rcvArray11 = new string[0];
                blockdta = "";
                chckdata = "";
                if (yy >= 65)
                {
                }
                //    workbook.SaveAs(excelpath, ConflictResolution: Excel.XlSaveConflictResolution.xlLocalSessionChanges);
                //    workbook = appExl.Workbooks.Open(excelpath, Missing.Value, Missing.Value,
                //       Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                //       Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value);
                //    appExl.Visible = true;
                //    appExl.UserControl = true;
                //}
                   
                    string ff = obsarray[yy].ToString();
                    if (ff.Contains("Class1v0"))
                    {
                        g = "2";
                        clid = "1";
                    }
                    if (ff.Contains("Class3v0"))
                    {
                        g = "3";
                        clid = "3";
                    }
                    if (ff.Contains("Class4v0"))
                    {
                        g = "5";
                        clid = "4";
                    }
                    if (ff.Contains("Class7v1"))
                    {
                        g = "8";
                        clid = "7";
                    }
                    if (ff.Contains("Class8v1"))
                    {
                        g = "9";
                        clid = "8";
                    }
                    if (ff.Contains("Class20v0"))
                    {
                        g = "10";
                        clid = "20";
                    }
                    if (ff.Contains("Class22v0"))
                    {
                        g = "4";
                        clid = "22";
                    }
                    
                    if (!(ff.Contains("Class22v0")) && (!(ff.Contains("Class20v0"))) && (!(ff.Contains("Class8v0"))) && (!(ff.Contains("Class15v0"))) && (!(ff.Contains("Class15v1"))) && (!(ff.Contains("Class23v1"))) && (!(ff.Contains("Class18v1"))))
                    {
                    for (Int32 at = 1; at <= Int32.Parse(g); at++)
                    {

                        SNRM();
                        CSOEM();
                        string gg = at.ToString();
                     //   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
                        atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
                        byte clsv = (byte)(Int32.Parse(clid, NumberStyles.HexNumber));
                        int sat = ff.IndexOf("(", 0) + 1;
                        int end = ff.IndexOf(")", sat);
                        string val = ff.Substring(sat, end - sat);
                        int ind = val.IndexOf(".");
                        // string s = val.Substring(0, ind).ToString("X");
                        string s = int.Parse(val.Substring(0, ind)).ToString("X");
                        byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));
                        //byte[] array = Encoding.ASCII.GetBytes(s);
                        //byte obsb = Convert.ToByte(s);
                        val = val.Remove(0, ind + 1);
                        int ind1 = val.IndexOf(".");
                        string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
                        byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));
                        // Int32 obs1 = (Int32.Parse(s1, NumberStyles.HexNumber));
                        // byte[] array1 = Encoding.ASCII.GetBytes(s1);
                        //byte obsb1 = Convert.ToByte(s1);ght
                        val = val.Remove(0, ind1 + 1);
                        int ind2 = val.IndexOf(".");
                        string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
                        byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));
                        // byte[] array2 = Encoding.ASCII.GetBytes(s2);
                        //byte obsb2 = Convert.ToByte(s2);
                        val = val.Remove(0, ind2 + 1);
                        int ind3 = val.IndexOf(".");
                        string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
                        byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));
                        // byte[] array3 = Encoding.ASCII.GetBytes(s3);
                        //byte obsb3 = Convert.ToByte(s3);
                        val = val.Remove(0, ind3 + 1);
                        int ind4 = val.IndexOf(".");
                        string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
                        byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));
                        //   byte[] array4 = Encoding.ASCII.GetBytes(s4);
                        //byte obsb4 = Convert.ToByte(s4);
                        val = val.Remove(0, ind4 + 1);
                        string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
                        byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
                        // byte[] array5 = Encoding.ASCII.GetBytes(s5);
                        //byte obsb5 = Convert.ToByte(s5);
                        if (at == 1)
                        {
                            col = 1;
                            rw++;
                            rw++;
                           // NwSheet.Cells[rw, col] = "OBSIS_CODE ";
                            NwSheet.Cells[rw, col] = ff;
                        }
                        string[] rcvArray1 = new string[0];
                        int attemp = 0;
                        bool dwnldsuccess = false, realdata = false;
                    
                        byte checksum = 0;
                        string ch;
                        byte[] gncmd = new byte[0];


                        gncmd = new byte[27] { 0x7E, 0xA0, 0x19, 0x03, 0x41, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, clsv, obs, obs1, obs2, obs3, obs4, obs5, atbyte, 0x00, 0x00, 0x00, 0x7E };

                        //   byte[] gncmd = new byte[10] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00,0x1C };
                        //byte[] cmd = new byte[13] { 0x42, 0x53, 0x53, 0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0xF8, 0xFF, 0xFF, 0xFF, 0x00 };
                        string[] rcvArray = new string[0];
                        if (gncmd.Length == 9)
                        {
                            byte cm = 1;
                            fcs_cal(gncmd, cm);
                        }
                        if (gncmd.Length > 9)
                        {
                            byte cm = 1;
                            hcs_cal(gncmd, cm);
                            fcs_cal(gncmd, cm);
                        }
                        int payload = 0;
                        if (!serialPort1.IsOpen)
                            serialPort1.Open();
                        serialPort1.BaseStream.Flush();
                        serialPort1.DiscardInBuffer();
                        serialPort1.DiscardOutBuffer();
                        //Thread.Sleep(1000);
                        serialPort1.Write(gncmd, 0, gncmd.Length);
                        newline = true;
                        StrInTextBox = "Sending DISC...";
                        //  textBox2.AppendText(Environment.NewLine);
                        this.Invoke(new EventHandler(DisplayText));

                        // textBox2.AppendText(Environment.NewLine);
                        newline = true;
                        int bytes = gncmd.Length;

                        byte[] comBuffer = new byte[bytes];

                        // serialPort1.Read(comBuffer, 0, bytes);
                        Array.Copy(gncmd, comBuffer, gncmd.Length);
                        StrInTextBox = ByteToHex(comBuffer);
                        textBox1.ForeColor = Color.Red;
                        this.Invoke(new EventHandler(DisplayText));
                        //serialPort1.BaseStream.Flush();
                        //serialPort1.DiscardInBuffer();

                        while (true)
                        {
                            try
                            {
                                //   con.Open();

                                //string db1 = "insert into DataPorts  ([Port_Data]) values('" + sb + "')";
                                //cmd = new OleDbCommand(db1, con);
                                //cmd.ExecuteScalar();
                                serialPort1.ReadTimeout = 8000;
                                int portdata = serialPort1.ReadByte();
                                string data = int.Parse(portdata.ToString()).ToString("X");
                                if (data.Length == 1)
                                    data = "0" + data;
                                Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                                rcvArray1[rcvArray1.Length - 1] = data;
                                chckdata = chckdata + data;
                                if (realdata && rcvArray.Length == 3 && data == "FF")
                                {
                                    rcvArray = new string[0];
                                    chckdata = "";
                                    realdata = false;
                                }
                                //if (rcvArray.Length == 3 && data != "FF")
                                //{
                                //    //  rcvArray = new string[0];
                                //    //   chckdata = "";
                                //    realdata = true;
                                //}

                                if (realdata)
                                {
                                    Array.Resize(ref rcvArray, rcvArray.Length + 1);
                                    rcvArray[rcvArray.Length - 1] = data;
                                }
                                else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                                {
                                    string pay = chckdata.Substring(2, 4);
                                    //string g = "A1";
                                    //string h = "2E";
                                    Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                                    //   string SupportedParaInBin = Convert.ToString(Convert.ToInt16(h, 16), 2);
                                    string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                                    string g1 = SupportedParaInBin1.Remove(0, 5);
                                    Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                                    Int32 d = ftday1 << 8;
                                    payload = ftday | d;
                                    Array.Resize(ref rcvArray, rcvArray.Length + 3);
                                    //rcvArray[rcvArray.Length - 3] = "42";
                                    //rcvArray[rcvArray.Length - 2] = "53";
                                    //rcvArray[rcvArray.Length - 1] = "53";
                                    //  rcvArray[rcvArray.Length - 3] = "41";
                                    //  rcvArray[rcvArray.Length - 4] = chckdata.Substring(chckdata.Length - 8, 2);
                                    rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                                    rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                                    rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                                    realdata = true;


                                }
                         if (realdata == true && rcvArray.Length == payload + 1)
                              //  if (compltedwldblock == true && rcvArray.Length == payload + 1)
                                //  if (rcvArray.Length == payload + 13)
                                {

                                 //   exctdata(chckdata.Substring(30, chckdata.Length - 36));
                                    dwnldsuccess = true;
                                    //  attemp = 0;
                                    break;
                                }
                             

                            }
                            catch (TimeoutException o)
                            {
                                attemp++;
                                dwnldsuccess = false;
                                //MessageBox.Show("Attemp" + attemp.ToString());
                                serialPort1.BaseStream.Flush();
                                serialPort1.DiscardInBuffer();
                                serialPort1.DiscardOutBuffer();
                                newline = true;
                                StrInTextBox = "Received UA frame  - ..";
                                this.Invoke(new EventHandler(DisplayText));
                                StrInTextBox = "......NOT OK";
                                this.Invoke(new EventHandler(DisplayText));
                                break;
                            }

                        }
                  
                        byte[] bytesa = new byte[rcvArray1.Length];
                        for (int i = 0; i < rcvArray1.Length; i++)
                        {
                            bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
                        }
                        //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                        if (dwnldsuccess == true)
                        {
                            byte cm = 1;
                            //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                            hcs_cal(bytesa, cm);
                            fcs_cal(bytesa, cm);
                            if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                            {

                            }
                            else
                            {

                            }
                        }
                        if (rcvArray1.Length != 0 && dwnldsuccess == true)
                        {
                            newline = true;
                            StrInTextBox = "Received UA frame  - ...(OK)";
                            //  textBox2.AppendText(Environment.NewLine);
                            this.Invoke(new EventHandler(DisplayText));
                            // 

                            newline = true;

                            int bytes1 = rcvArray1.Length;
                            StrInTextBox = "";
                            //  byte[] comBuffer1 = new byte[bytes1];
                            string[] comBuffer1 = new string[bytes1];
                            // serialPort1.Read(comBuffer1, 0, bytes1);
                            Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                            //  StrInTextBox = ByteToHex(comBuffer1);
                            for (int r = 0; r < comBuffer1.Length; r++)
                            {
                                StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                            }
                            textBox1.ForeColor = Color.Red;
                            this.Invoke(new EventHandler(DisplayText));
                        }
                        if (dwnldsuccess == true)
                        {
                            if (rcvArray1[11] + rcvArray1[12] == "C402")
                            {
                                int startlen = 0;
                                Int32 obsislenn = 0;
                                if (rcvArray1[14] == "00")
                                //       if (rcvArray1[12] == "02")
                                {
                                    if (rcvArray1[20] == "82")
                                    {
                                        startlen = (Int32.Parse(rcvArray1[21] + rcvArray1[22], NumberStyles.HexNumber));
                                        int ln = rcvArray11.Length;

                                        Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 26);
                                        // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                                        Array.Copy(rcvArray1, 23, rcvArray11, ln, rcvArray1.Length - 26);

                                        blockdta = blockdta + chckdata.Substring(46, chckdata.Length - 52);
                                        chckdata = "";

                                    }
                                    if (rcvArray1[20] == "81")
                                    {
                                        startlen = (Int32.Parse(rcvArray1[21], NumberStyles.HexNumber));
                                        int ln = rcvArray11.Length;

                                        Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 25);
                                        // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                                        Array.Copy(rcvArray1, 22, rcvArray11, ln, rcvArray1.Length - 25);

                                        blockdta = blockdta + chckdata.Substring(44, chckdata.Length - 50);
                                        chckdata = "";

                                    }
                                    if (rcvArray1[20] != "81" && rcvArray1[20] != "82")
                                    {

                                        startlen = (Int32.Parse(rcvArray1[20], NumberStyles.HexNumber));
                                        int ln = rcvArray11.Length;

                                        Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 24);

                                        Array.Copy(rcvArray1, 21, rcvArray11, ln, rcvArray1.Length - 24);
                                        blockdta = blockdta + chckdata.Substring(42, chckdata.Length - 48);
                                        chckdata = "";

                                    }
                                    //int ln = rcvArray11.Length;

                                    //Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 26);

                                    //Array.Copy(rcvArray1, 23, rcvArray11, ln, rcvArray1.Length - 26);
                                    //blockdta = blockdta + chckdata.Substring(42, chckdata.Length - 48);
                                     chckdata = "";
                                    PacketNo++;
                                    PacketNoo++;
                                    if (PacketNo == 01)
                                    {
                                        type = (byte)Int32.Parse("54", System.Globalization.NumberStyles.HexNumber);
                                    }
                                    if (PacketNo == 02)
                                    {
                                        type = (byte)Int32.Parse("76", System.Globalization.NumberStyles.HexNumber);
                                    }
                                    if (PacketNo == 03)
                                    {
                                        type = (byte)Int32.Parse("98", System.Globalization.NumberStyles.HexNumber);
                                    }
                                    if (PacketNo == 04)
                                    {
                                        type = (byte)Int32.Parse("BA", System.Globalization.NumberStyles.HexNumber);
                                    }
                                    if (PacketNo == 05)
                                    {
                                        type = (byte)Int32.Parse("DC", System.Globalization.NumberStyles.HexNumber);
                                    }
                                    if (PacketNo == 06)
                                    {
                                        type = (byte)Int32.Parse("FE", System.Globalization.NumberStyles.HexNumber);
                                    }
                                    if (PacketNo == 07)
                                    {
                                        type = (byte)Int32.Parse("10", System.Globalization.NumberStyles.HexNumber);

                                    }
                                    if (PacketNo == 08)
                                    {
                                        PacketNo = 00;
                                        type = 0x32;
                                    }
                                    getrequestdata();
                                }
                                if (rcvArray1[14] == "01")
                                {
                                    if (rcvArray1[20] == "82")
                                    {
                                        startlen = (Int32.Parse(rcvArray1[21] + rcvArray1[22], NumberStyles.HexNumber));
                                        int ln = rcvArray11.Length;

                                        Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 26);
                                        // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                                        Array.Copy(rcvArray1, 23, rcvArray11, ln, rcvArray1.Length - 26);

                                        blockdta = blockdta + chckdata.Substring(46, chckdata.Length - 52);
                                        chckdata = "";

                                    }
                                    if (rcvArray1[20] == "81")
                                    {
                                        startlen = (Int32.Parse(rcvArray1[21], NumberStyles.HexNumber));
                                        int ln = rcvArray11.Length;

                                        Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 25);
                                        // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                                        Array.Copy(rcvArray1, 22, rcvArray11, ln, rcvArray1.Length - 25);

                                        blockdta = blockdta + chckdata.Substring(44, chckdata.Length - 50);
                                        chckdata = "";

                                    }
                                    if (rcvArray1[20] != "81" && rcvArray1[20] != "82")
                                    {

                                        startlen = (Int32.Parse(rcvArray1[21], NumberStyles.HexNumber));
                                        int ln = rcvArray11.Length;

                                        Array.Resize(ref rcvArray11, ln + rcvArray1.Length - 24);

                                        Array.Copy(rcvArray1, 21, rcvArray11, ln, rcvArray1.Length - 24);
                                        blockdta = blockdta + chckdata.Substring(42, chckdata.Length - 48);
                                        chckdata = "";

                                    }
                                    compltedwldblock = true;
                                    // break;
                                }
                                //   if (realdata == true && rcvArray.Length == payload + 1)
                                if (compltedwldblock == true && rcvArray.Length == payload + 1)
                                //  if (rcvArray.Length == payload + 13)
                                {
                                    exctdata(blockdta);
                                 //   exctdata(blockdta.Substring(40, blockdta.Length - 46));
                                    dwnldsuccess = true;
                                    //  attemp = 0;
                                    blockdta = "";
                               //     break;
                                }
                            }
                            else
                            {
                                compltedwldblock = true;
                                if (compltedwldblock == true && rcvArray.Length == payload + 1)
                                //  if (rcvArray.Length == payload + 13)
                                {

                                    exctdata(chckdata.Substring(30, chckdata.Length - 36));
                                    dwnldsuccess = true;
                                    //  attemp = 0;
                                     chckdata = "";
                                 //   break;
                                }
                            }
                        }
                    }
                }
                    //if (yy == 51)
                    //{
                    //    yy = 55;
                    //}
                }
                disconnt();
            //}
        }
        string logicalnm;
        string obb;
        string valueobsis;
          int obslen ;
          string dtypeobsis;
          string[] Buffer1 = new string[0];
          string[] Buffer7 = new string[0];
          string[] Buffer8 = new string[0];
          string obsiscode;
          string obsiscodedatafilename;
        public void exctdata(string obsisdata)
        {
          
            logicalnm = "";
            obb = "";
            if (atbyte == 1)
            {
                int obslen=4;
                string dtypeobsis = obsisdata.Substring(0,2);
                Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                for (int h = 1; h <= 6; h++)
                {
                    string vl = (obsisdata.Substring(obslen, 2));
                    if (vl == "00")
                    {
                      // vl = "0";
                    }
                    obb = obb + vl;
                    logicalnm = logicalnm + vl +".";
                    obslen=obslen + 2;
                }
                //string hh = logicalnm.Replace(".", "");
                //string obb = logicalnm.Remove(0, logicalnm.Length);
                ObisCode(obb);
                DataFieldName = data;
                valueobsis = DataFieldName;
                obsiscodedatafilename = DataFieldName;
                rw++;
                col++;
                NwSheet.Cells[rw, col] = "Logical_Name";
                NwSheet.Cells[rw, col + 1] = DataFieldName;
            }
            if (atbyte == 2)
            {
                if (clid == "7")
                {
                   Buffer1= new string[0];
                    
                    if (obsiscodedatafilename == "Instantaneous profile" || obsiscodedatafilename == "Day load PROFILE" || obsiscodedatafilename == "LOAD PROFILE" || obsiscodedatafilename == "BILLING PROFILE" || obsiscodedatafilename == "TAMPER PROFILE" || obsiscodedatafilename == " NONROLLOVER TAMPER LOG" || obsiscodedatafilename == " OTHER TAMPER LOG" || obsiscodedatafilename == "TRANSACTION TAMPER LOG" || obsiscodedatafilename == "POWER TAMPER LOG" || obsiscodedatafilename == "CURRENT TAMPER LOG" || obsiscodedatafilename == "VOLTAGE TAMPER LOG"|| obsiscodedatafilename == "NONROLLOVER TAMP EVENT" || obsiscodedatafilename == "OTHER TAMPER EVENT" || obsiscodedatafilename == "TRANSACTION TAMP EVENT " || obsiscodedatafilename == "POWER TAMPER EVENT"|| obsiscodedatafilename == "CURRENT TAMP EVENT" || obsiscodedatafilename == "VOLTAGE TAMP PROFILE")
                    {
                        if (obsiscodedatafilename == "LOAD PROFILE")
                        {

                        }
                        if (obsiscodedatafilename == "BILLING PROFILE")
                        {

                        }
                        if (obsiscodedatafilename == "CURRENT TAMPER LOG")
                        {

                        }
                        if (obsiscodedatafilename == "POWER TAMPER LOG")
                        {

                        }
                        if (obsiscodedatafilename == "Instantaneous profile")
                        {

                        }
                        obslen = 4;
                        Int32 oblnn=0;
                       string obhis = "";
                        Int32 totalevent = 0;
                        if (obsisdata.Length > 10)
                        {
                          //  oblnn = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber)) * (Int32.Parse(obsisdata.Substring(6, 2), NumberStyles.HexNumber));
                           
                            obhis = ((obsisdata.Substring(2, 2)));
                            if (obhis == "81")
                            {
                                oblnn = (Int32.Parse(obsisdata.Substring(8, 2), NumberStyles.HexNumber));
                                totalevent = (Int32.Parse(obsisdata.Substring(4, 2), NumberStyles.HexNumber));
                                obsisdata = obsisdata.Remove(0, 10);
                            }
                            if (obhis == "82")
                            {
                                oblnn = (Int32.Parse(obsisdata.Substring(10, 2), NumberStyles.HexNumber));
                                totalevent = (Int32.Parse(obsisdata.Substring(4, 2) + obsisdata.Substring(6, 2), NumberStyles.HexNumber));
                                obsisdata = obsisdata.Remove(0, 12);
                            }
                            if (obhis != "82" && obhis != "81")
                            {
                               
                                oblnn = (Int32.Parse(obsisdata.Substring(6, 2), NumberStyles.HexNumber));
                                obsisdata = obsisdata.Remove(0, 8);
                            }
                          //  obsisdata = obsisdata.Remove(0, 8);

                            dtypeobsis = obsisdata.Substring(0, 2);
                            DataType(dtypeobsis);
                        }
                        else
                        {
                            oblnn = 0;
                        }

                        //   obsisdata = obsisdata.Substring(8, obsisdata.Length);
                        int lenn = 0;
                    //    Int32 oblnn = obsisdata.Length;
                        for (int ll = 0; ll < oblnn; )
                        {
                            if (obsisdata.Length > 0)
                            {
                                dtypeobsis = obsisdata.Substring(lenn, 2);
                                DataType(dtypeobsis);
                                dtatype(obsisdata, obsiscode);
                                Array.Resize(ref Buffer1, Buffer1.Length + 1);
                                Buffer1[Buffer1.Length - 1] = FieldData;
                                ll = ll + 1;
                                obsisdata = obsisdata.Remove(lenn, obslen);
                                if (ll == oblnn)
                                {
                                    if (obsisdata.Length > 0)
                                    {
                                        oblnn = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                                    //    obhis = (Int32.Parse(obsisdata.Substring(0, 2), NumberStyles.HexNumber));
                                        obsisdata = obsisdata.Remove(0, 4);
                                        ll = 0;
                                    }
                                    else
                                    {

                                    }
                                }
                            }
                           
                            //   lenn = ll;

                        }
                    }
                    if (obsiscodedatafilename == "Instantaneous scaler profile" || obsiscodedatafilename == "Day load SCALER" || obsiscodedatafilename == "LOAD SCALER" || obsiscodedatafilename == "BILLING SCALER" || obsiscodedatafilename == "TAMPER SCALER")
                   
                    {
                        int obslen = 12;

                        //   FieldData = obsisdata.Substring(obslen, 8);
                        int lenn = 0;
                        Int32 oblnn = (Int32.Parse(obsisdata.Substring(6, 2), NumberStyles.HexNumber));
                        obsisdata = obsisdata.Remove(0, 8);
                        //ConvertForAllData(data);
                        for (int ll = 0; ll < oblnn; )
                        {
                            FieldData = obsisdata.Substring(4, 8);
                            Point(fltData);
                            dataAscii = fltData;
                            valueobsis = dataAscii;
                            Array.Resize(ref Buffer7, Buffer7.Length + 1);
                            Buffer7[Buffer7.Length - 1] = dataAscii;

                            obsisdata = obsisdata.Remove(lenn, obslen);
                            ll = ll + 1;
                        }
                    }

                }
                else
                {
                    obslen = 4;
                    dtypeobsis = obsisdata.Substring(0, 2);
                    DataType(dtypeobsis);

                    dtatype(obsisdata, obsiscode);
                    ConvertForAllData(data);
                    data = "";
                    valueobsis = dataAscii;
                    rw++;
                    //  col++;
                    NwSheet.Cells[rw, col] = "Value";
                    NwSheet.Cells[rw, col + 1] = dataAscii;
                }
               
            }
            dataAscii = "";
            if (atbyte == 3)
            {                                                                                      
                if (clid == "3")
                {
                    int obslen = 4;
                    FieldData = obsisdata.Substring(obslen, 8);

                    //ConvertForAllData(data);
                    Point(fltData);
                    dataAscii = fltData;
                    valueobsis = dataAscii;
                    rw++;
                  //  col++;
                    NwSheet.Cells[rw, col] = "Scaler_Unit";
                    NwSheet.Cells[rw, col + 1] = dataAscii;
                    data = "";
                }
                if (clid == "7")
                {
                    Int32 noofobsis = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                    int bufflen = 0;
                    for (int t = 12; t < obsisdata.Length; )
                    {
                        string obclid = obsisdata.Substring(t, 2);
                        string obdata = obsisdata.Substring(t + 6, 2) + "." + obsisdata.Substring(t + 8, 2) + "." + obsisdata.Substring(t + 10, 2) + "." + obsisdata.Substring(t + 12, 2) + "." + obsisdata.Substring(t + 14, 2) + "." + obsisdata.Substring(t + 16, 2);
                        string obdata1 = obsisdata.Substring(t + 6, 2)  + obsisdata.Substring(t + 8, 2)  + obsisdata.Substring(t + 10, 2)  + obsisdata.Substring(t + 12, 2)  + obsisdata.Substring(t + 14, 2)  + obsisdata.Substring(t + 16, 2);
                        if (obdata.Length == 17 && obsisdata.Substring(t + 18, 2) == "0F")
                        {
                            Array.Resize(ref obsisarray, obsisarray.Length + 1);
                            obsisarray[obsisarray.Length - 1] = obclid + obdata;
                            ObisCode(obdata1);
                            DataFieldName = data;
                            valueobsis = DataFieldName;
                            Array.Resize(ref Buffer8, Buffer8.Length + 1);
                            Buffer8[Buffer8.Length - 1] = DataFieldName;
                            if (obsiscodedatafilename == "Instantaneous scaler profile" || obsiscodedatafilename == "Day load PROFILE SCALER" || obsiscodedatafilename == "LOAD SURVEY SCALER" || obsiscodedatafilename == "BILLING SCALER" || obsiscodedatafilename == "TAMPER SCALER")
                            {
                                t = t + 36;
                              //  bufflen++;
                                dataAscii = "";
                            }
                            else
                            {
                              
                                t = t + 36;
                                bufflen++;
                                dataAscii = "";
                            }
                        }
                        if (obsisarray.Length == noofobsis)
                        {
                            t = obsisdata.Length;
                        }
           }
                    if(obsiscodedatafilename == "Instantaneous profile" || obsiscodedatafilename == "Day load PROFILE" || obsiscodedatafilename == "LOAD PROFILE" || obsiscodedatafilename == "BILLING PROFILE" || obsiscodedatafilename == "TAMPER PROFILE" || obsiscodedatafilename == " NONROLLOVER TAMPER LOG" || obsiscodedatafilename == " OTHER TAMPER LOG" || obsiscodedatafilename == "TRANSACTION TAMPER LOG" || obsiscodedatafilename == "POWER TAMPER LOG" || obsiscodedatafilename == "CURRENT TAMPER LOG" || obsiscodedatafilename == "VOLTAGE TAMPER LOG"|| obsiscodedatafilename == "NONROLLOVER TAMP EVENT" || obsiscodedatafilename == "OTHER TAMPER EVENT" || obsiscodedatafilename == "TRANSACTION TAMP EVENT " || obsiscodedatafilename == "POWER TAMPER EVENT"|| obsiscodedatafilename == "CURRENT TAMP EVENT" || obsiscodedatafilename == "VOLTAGE TAMP PROFILE")
                    {
                        if (Buffer1.Length != 0)
                        {
                         int buf8=0;
                         if (obsiscodedatafilename == "CURRENT TAMPER LOG")
                         {

                         }
                    for (bufflen = 0; bufflen < Buffer1.Length; bufflen++)
                    {
                       
                            FieldData = Buffer1[bufflen];
                            DataFieldName = Buffer8[buf8];
                            ConvertForAllData(DataFieldName);
                            Array.Resize(ref Buffer7, Buffer7.Length + 1);
                            Buffer7[Buffer7.Length - 1] = dataAscii;
                            if (buf8 == Buffer8.Length-1)
                            {
                                buf8 = 0;
                            }
                            else
                            {
                                buf8++;
                            }
                    }
                        }
                     else
                     {
                         Array.Resize(ref Buffer7, Buffer7.Length + 1);
                         Buffer7[Buffer7.Length - 1] = "NA";
                     }
                }
                    rw++;
                    // col++;
                    NwSheet.Cells[rw, col] = "Capture Object";

                    for (int y = 0; y < obsisarray.Length; y++)
                    {
                        NwSheet.Cells[rw, col + 1] = obsisarray[y];
                        col++;
                    }
                    rw++;
                    // col++;
                    col = 2;
                    NwSheet.Cells[rw, col] = "Capture data";
                    int hisch=0;
                    int add = 0;
                    for (int y = 0; y < Buffer7.Length;)
                    {
                        NwSheet.Cells[rw, col + 1] = Buffer7[y];
                        col++;
                        hisch++;
                        y++;
                        if (hisch == obsisarray.Length  && y < Buffer7.Length)
                        {
                            add++;
                            col = 2;
                            rw++;
                            hisch = 0;
                            if (obsiscodedatafilename == "BILLING PROFILE")
                            {
                                NwSheet.Cells[rw, col] = "H" + add;
                            }
                            else
                            {
                                NwSheet.Cells[rw, col] = "Event" + add;
                            }
                        }
                    }
                    Buffer1 = new string[0];
                    Buffer7 = new string[0];
                    obsisarray = new string[0];

                }
            }
            if (atbyte == 4)
            {
                if (clid == "4")
                {
                    string dtypeobsis = obsisdata.Substring(0, 2);
                    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                    // string logicalnm = "4F";
                       int obslen = 4;
               //     Int32 hh = Convert.ToInt32(logicalnm,16);
                    for (int qe = 0; qe < dtpelen; qe++)
                    {
                        Int32 stat = Convert.ToInt32(obsisdata.Substring(obslen, 2),16);
                        string nm = (Convert.ToChar(stat)).ToString();
                        dataAscii = dataAscii + nm;
                        obslen = obslen + 2;
                    }
                    rw++;
                   // col++;
                    NwSheet.Cells[rw, col] = "Status";
                    NwSheet.Cells[rw, col + 1] = dataAscii;
                }
                if (clid == "7")
                {

                }

            }
            if (atbyte == 5)
            {
                if (clid == "4")
                {
                    ObisCode(obb);
                    DataFieldName = data;
                string dweek="";
                string ddhrsec = "";
                string dtypeobsis = obsisdata.Substring(0, 2);
                Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                if (dtpelen == 12)
                {
                    //string 
                    string dyy = (Convert.ToInt32(obsisdata.Substring(4,4), 16)).ToString();
                    if(dyy.Length==1)
                    {
                        dyy ="0"+dyy;
                    }
                    if (dyy == "255")
                    {
                        dyy = "N/A";
                    }
                    string mn = (Convert.ToInt32(obsisdata.Substring(8, 2), 16)).ToString();
                    if(mn.Length==1)
                    {
                        mn ="0"+mn;
                    }
                    string dmn = (Convert.ToInt32(obsisdata.Substring(10, 2), 16)).ToString();
                    if(dmn.Length==1)
                    {
                        dmn ="0"+dmn;
                    }
                    if (dmn == "255")
                    {
                        dmn = "N/A";
                    }
                    if (obsisdata.Substring(12, 2) != "FF")
                    {
                         dweek = (Convert.ToInt32(obsisdata.Substring(12, 2), 16)).ToString();
                    }
                    else
                    {
                        dweek = "N/A";
                    }
                    string dhr = (Convert.ToInt32(obsisdata.Substring(14, 2), 16)).ToString();
                    if(dhr.Length==1)
                    {
                        dhr ="0"+dhr;
                    }
                    if (dhr == "255")
                    {
                        dhr = "N/A";
                    }
                    string dmin = (Convert.ToInt32(obsisdata.Substring(16, 2), 16)).ToString();
                     if(dmin.Length==1)
                    {
                        dmin ="0"+dmin;
                    }
                     if (dmin == "255")
                     {
                         dmin = "N/A";
                     }
                    string dsec = (Convert.ToInt32(obsisdata.Substring(18, 2), 16)).ToString();
                     if(dsec.Length==1)
                    {
                        dsec ="0"+dsec;
                    }
                     if (dsec == "255")
                     {
                         dsec = "N/A";
                     }
                    if (obsisdata.Substring(20, 2) != "FF")
                    {
                        ddhrsec = (Convert.ToInt32(obsisdata.Substring(20, 2), 16)).ToString();
                       
                    }
                    else
                    {
                        ddhrsec = "N/A";
                    }
                    Int32 highbyt = (Convert.ToInt32(obsisdata.Substring(22, 2), 16));
                    Int32 lowbyt = (Convert.ToInt32(obsisdata.Substring(24, 2), 16));
                    Int32 clsat = (Convert.ToInt32(obsisdata.Substring(26, 2), 16));

                    dataAscii = "(HH:MM:SS)" + dhr + ":" + dmin + ":" + dsec + ":" + "(Day,DD/MM/YY)" + dweek + "," + dyy + "/" + mn + "/" + dmn;
                }
                rw++;
           //     col++;
                NwSheet.Cells[rw, col] = "Capture_Time";
                NwSheet.Cells[rw, col + 1] = dataAscii;
            }
            } 
           

        }
        public  string dtatype( string obsdta , string codeobsis)
        {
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
                //ConvertForAllData(data);
                //data = "";
                //valueobsis = dataAscii;
            }
            codeobsis = dataAscii;
            return codeobsis;
        }
        string dataAscii;
        string[] DatainDec = new string[0];
        string[] obsisarray = new string[0];
        string DataFieldName; string weekdayshow;
        string datatype;
        string pv;
        int ConvertedBillingCounter = 0;
        public void ConvertForAllData(string data)
        {
        DatainDec = new string[0];
            string conversion;
            if (data == "Real Time Clock (Date and Time)" || data == "BILLING PERIOD")
            {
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
                if (yearbyt == "255")
                {
                    yearbyt = "N/A";
                }
                string mnthbyt = DatainDec[2];
                if (mnthbyt.Length == 1)
                { mnthbyt = "0" + mnthbyt; }
                if (mnthbyt == "255")
                {
                    mnthbyt = "N/A";
                }
                string datebyt = DatainDec[3];
                if (datebyt.Length == 1)
                { datebyt = "0" + datebyt; }
                if (datebyt == "255")
                {
                    datebyt = "N/A";
                }
                string weekdaybyt = DatainDec[4];
                string hour = DatainDec[5];
                if (hour.Length == 1)
                { hour = "0" + hour; }
                if (hour == "255")
                {
                    hour = "N/A";
                }
                string minutebyt = DatainDec[6];
                if (minutebyt.Length == 1)
                { minutebyt = "0" + minutebyt; }
                if (minutebyt == "255")
                {
                    minutebyt = "N/A";
                }
                string secbyt = DatainDec[7];
                if (secbyt.Length == 1)
                { secbyt = "0" + secbyt; }
                if (secbyt == "255")
                {
                    secbyt = "N/A";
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
                // string RTCtoUpdate = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + ":" + secbyt + " " + weekdayshow;
                string RTCtoUpdate = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + weekdayshow;
                dataAscii = RTCtoUpdate;
                //    sb.Clear();
             //   sb.Append(RTCtoUpdate);
                if (DataFieldName != "" && RTCtoUpdate != "")
                {
                    //c.Open();
                    //Tempindex = Tempindex + 1;
                    //dbQuery = "insert into Extraction values('" + Tempindex + "','" + index + "','" + DataFieldName + "','" + sb + "')";
                    //cmd = new OleDbCommand(dbQuery, c);
                    //dr = cmd.ExecuteReader();
                    //sb.Length = 0;
                    //SerialNoCounter = serialno;
                    //FieldData = "";
                    //DataFieldName = "";
                    //data = "";
                    //se.Clear();
                    //sb.Clear();
                    //c.Close();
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

            else if (data == "Active power" || data == "Phase Current" || data == "Active ccurrent" || data == "Neutral Current" || data == "Frequency" || data == "Block Kwh" || data == "kWh" || data == "TZ1 kwh" || data == "TZ2 kwh" || data == "TZ3 kwh" || data == "TZ4 kwh" || data == "TZ5 kwh" || data == "TZ6 kwh" || data == "TZ7 kwh" || data == "TZ8 kwh" || data == "Block Kvah" || data == "kVAh" || data == "TZ1 kvah" || data == "TZ2 kvah" || data == "TZ3 kvah" || data == "TZ4 kvah" || data == "TZ5 kvah" || data == "TZ6 kvah" || data == "TZ7 kvah" || data == "TZ8 kvah" || data == "Power Factor" || data == "Apparent power" || data == "Voltage" || data == "Average Voltage" || data == "BP Average power factor" || data == "Tamper Count" || data == "Billing Count" || data == "Programing Count" || data == "CURRENT TAMP EVENT" || data == "POWER TAMPER EVENT" || data == "TRANSACTION TAMP EVENT " || data == "OTHER TAMPER EVENT" || data == "NONROLLOVER TAMP EVENT" || data == "POH")
            {
                conversion = FieldData;
                uint num = uint.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                byte[] floatVals = BitConverter.GetBytes(num);
                float f = BitConverter.ToSingle(floatVals, 0);
                float g = BitConverter.ToSingle(floatVals, 0);
                Array.Resize(ref DatainDec, DatainDec.Length + 1);
                DatainDec[DatainDec.Length - 1] = (f).ToString();
                dataAscii = (num).ToString(); 
                string datadecomal = DatainDec[0];
            }
            else if (data == "CL DEVICE NAME" || data == "SERIAL NO" || data == "MANUFACTURER NAME" || data == "DEVICE ID" || data == "ACTIVITY CALENDER" || data == "METER Make" || data == "Meter Rating" || data == "Category" || data == "FIRMWARE VERSION NO")
            {
                if (data == "SERIAL NO" || data == "MANUFACTURER NAME" || data == "DEVICE ID" || data == "METER Make" || data == "Meter Rating" || data == "Category" || data == "FIRMWARE VERSION NO")
                {
                    for (int m = 0; m < FieldData.Length; m = m + 2)
                    {
                        conversion = FieldData.Substring(m, 2);
                        Array.Resize(ref DatainDec, DatainDec.Length + 1);
                        DatainDec[DatainDec.Length - 1] = (Convert.ToChar(Convert.ToInt32(conversion, 16))).ToString();
                    }
                    for (int x = 0; x < DatainDec.Length; x++)
                    {
                        dataAscii = dataAscii + DatainDec[x];
                    }
                    //c = new OleDbConnection();
                    //c.ConnectionString = BCSConnectionString;
                    //sb.Append(dataAscii);
                    if (DataFieldName != "" && dataAscii != "")
                    {
                        //c.Open();
                        //TempindexNmPlatDetails = TempindexNmPlatDetails + 1;
                        //dbQuery = "UPDATE NamePlate_Details SET [" + data + "]=('" + sb + "') WHERE [Index]=(" + index + ")";
                        //cmd = new OleDbCommand(dbQuery, c);
                        //cmd.ExecuteScalar();
                        ////dbQuery = "insert into NamePlate_Details values('" + TempindexNmPlatDetails + "','" + index + "','" + DataFieldName + "','" + sb + "')";
                        ////cmd = new OleDbCommand(dbQuery, c);
                        ////dr = cmd.ExecuteReader();
                        //sb.Length = 0;
                        //SerialNoCounter = serialno;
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
                    for (int m = 0; m < FieldData.Length; m = m + 2)
                    {
                        conversion = FieldData.Substring(m, 2);
                        Array.Resize(ref DatainDec, DatainDec.Length + 1);
                        DatainDec[DatainDec.Length - 1] = (Convert.ToChar(Convert.ToInt32(conversion, 16))).ToString();
                    }
                    for (int x = 0; x < DatainDec.Length; x++)
                    {
                        dataAscii = dataAscii + DatainDec[x];
                    }
                    //c = new OleDbConnection();
                    //c.ConnectionString = BCSConnectionString;
                    //sb.Append(dataAscii);
                    if (DataFieldName != "" && dataAscii != "")
                    {
                        //c.Open();
                        //Tempindex = Tempindex + 1;
                        //dbQuery = "insert into Extraction values('" + Tempindex + "','" + index + "','" + DataFieldName + "','" + sb + "')";
                        //cmd = new OleDbCommand(dbQuery, c);
                        //dr = cmd.ExecuteReader();
                        //sb.Length = 0;
                        //SerialNoCounter = serialno;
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
            else if (data == "Real Time Clock (Date and Time)" || data == "kW time" || data == "kVA time" || data == "kVA" || data == "BILLING PERIOD COUNTER" || data == "DEMAND INT. PERIOD" || data == "DEMAND INT PERIOD" || data == "PROFILE CAPTURE PERIOD" || data == "CT RATIO" || data == "PT RATIO" || data == "Total power on time")
            {
                if (data == "kW time" && FieldData.Length != 8 || data == "kVA" && FieldData.Length != 8 || data == "Real Time Clock (Date and Time)" || data == "kVA time" || data == "Total power on time" && FieldData.Length != 8)
                {
                    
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
                     //   ConvertedBillingCounter++;
                    }
                    string yearbyt = DatainDec[0];
                    if (yearbyt.Length == 1)
                    { yearbyt = "0" + yearbyt; }
                    if (yearbyt == "255")
                    {
                        yearbyt = "N/A";
                    }
                    string mnthbyt = DatainDec[2];
                    if (mnthbyt.Length == 1)
                    { mnthbyt = "0" + mnthbyt; }
                    if (mnthbyt == "255")
                    {
                        mnthbyt = "N/A";
                    }
                    string datebyt = DatainDec[3];
                    if (datebyt.Length == 1)
                    { datebyt = "0" + datebyt; }
                    if (datebyt == "255")
                    {
                        datebyt = "N/A";
                    }
                    string weekdaybyt = DatainDec[4];
                    string hour = DatainDec[5];
                    if (hour.Length == 1)
                    { hour = "0" + hour; }
                    if (hour == "255")
                    {
                        hour = "N/A";
                    }
                    string minutebyt = DatainDec[6];
                    if (minutebyt.Length == 1)
                    { minutebyt = "0" + minutebyt; }
                    if (minutebyt == "255")
                    {
                        minutebyt = "N/A";
                    }
                    string secbyt = DatainDec[7];
                    if (secbyt.Length == 1)
                    { secbyt = "0" + secbyt; }
                    if (secbyt == "255")
                    {
                        secbyt = "N/A";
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
                    dataAscii = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + weekdayshow;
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

                    //conversion = FieldData;
                    //Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    //DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                    //string datadecomal = DatainDec[0];
                }
                else
                {
                    conversion = FieldData;
                    uint num = uint.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                    byte[] floatVals = BitConverter.GetBytes(num);
                    float f = BitConverter.ToSingle(floatVals, 0);
                    Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    DatainDec[DatainDec.Length - 1] = (f).ToString();
                    dataAscii = num.ToString();
                }
              
                // sb.Append(datadecomal);
                //if (DataFieldName != "" && datadecomal != "")
                //{
                //    c.Open();
                //    Tempindex = Tempindex + 1;
                //    dbQuery = "insert into Extraction values('" + Tempindex + "','" + index + "','" + DataFieldName + "','" + sb + "')";
                //    cmd = new OleDbCommand(dbQuery, c);
                //    dr = cmd.ExecuteReader();
                //    sb.Length = 0;
                //    SerialNoCounter = serialno;
                //    FieldData = "";
                //    DataFieldName = "";
                //    data = "";
                //    se.Clear();
                //    sb.Clear();
                //    c.Close();
                //    conversion = "";
                //    Array.Clear(DatainDec, 0, DatainDec.Length);
                //    DatainDec = new string[0];
                //}

            }
            else if (data == "CP FAILURE DURATION" || data == "PROGRAMING COUNT" || data == "POWER FAILURES;IN 3P" || data == "CUMULATIVE TAMP COUNT" || data == "BILLING PERIOD COUNTER" || data == "DEMAND INT PERIOD" || data == "PROFILE CAPTURE PERIOD" || data == "CT RATIO" || data == "PT RATIO")
            {
                if (data == "CT RATIO" || data == "PT RATIO")
                {
                    conversion = FieldData;
                    Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                    string datadecomal = DatainDec[0];
                    //c = new OleDbConnection();
                    //c.ConnectionString = BCSConnectionString;
                    //sb.Append(datadecomal);
                    if (DataFieldName != "" && datadecomal != "")
                    {
                        //c.Open();
                        //TempindexNmPlatDetails = TempindexNmPlatDetails + 1;
                        //dbQuery = "UPDATE NamePlate_Details SET [" + data + "]=('" + sb + "') WHERE [Index]=(" + index + ")";
                        //cmd = new OleDbCommand(dbQuery, c);
                        //cmd.ExecuteScalar();
                        //dbQuery = "insert into NamePlate_Details values('" + TempindexNmPlatDetails + "','" + index + "','" + DataFieldName + "','" + sb + "')";
                        //cmd = new OleDbCommand(dbQuery, c);
                        //dr = cmd.ExecuteReader();
                        //sb.Length = 0;
                        //SerialNoCounter = serialno;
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
                    conversion = FieldData;
                    Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                    string datadecomal = DatainDec[0];
                    //c = new OleDbConnection();
                    //c.ConnectionString = BCSConnectionString;
                    //sb.Append(datadecomal);
                    if (DataFieldName != "" && datadecomal != "")
                    {
                        //c.Open();
                        //Tempindex = Tempindex + 1;
                        //dbQuery = "UPDATE NamePlate_Details SET [" + data + "]=('" + sb + "') WHERE [Index]=(" + index + ")";
                        //cmd = new OleDbCommand(dbQuery, c);
                        //cmd.ExecuteScalar();
                        //dbQuery = "insert into Extraction values('" + Tempindex + "','" + index + "','" + DataFieldName + "','" + sb + "')";
                        //cmd = new OleDbCommand(dbQuery, c);
                        //dr = cmd.ExecuteReader();
                        //sb.Length = 0;
                        //SerialNoCounter = serialno;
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
            else if (data == "METER TYPE")
            {
                conversion = FieldData;
                Array.Resize(ref DatainDec, DatainDec.Length + 1);
                DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                string datadecomal = DatainDec[0];
                if (datadecomal == "1")
                {
                    pv = "3P-4W";
                }

                else if (datadecomal == "0")
                {
                    pv = "3P-3W";
                }
                else if (datadecomal == "5")
                {
                    pv = "1P-2W";
                }
                //c = new OleDbConnection();
                //c.ConnectionString = BCSConnectionString;
                //sb.Append(pv);
                dataAscii = pv;
                if (DataFieldName != "" && pv != "")
                {
                    //c.Open();
                    //TempindexNmPlatDetails = TempindexNmPlatDetails + 1;
                    //dbQuery = "UPDATE NamePlate_Details SET [" + data + "]=('" + sb + "') WHERE [Index]=(" + index + ")";
                    //cmd = new OleDbCommand(dbQuery, c);
                    //cmd.ExecuteScalar();
                    ////dbQuery = "insert into NamePlate_Details values('" + TempindexNmPlatDetails + "','" + index + "','" + DataFieldName + "','" + sb + "')";
                    ////cmd = new OleDbCommand(dbQuery, c);
                    ////dr = cmd.ExecuteReader();
                    //sb.Length = 0;
                    //SerialNoCounter = serialno;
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
            else if (data == "MANUFACTURE YEAR")
            {
                //for (int m = 0; m < FieldData.Length; m = m + 2)
                //{
                //    conversion = FieldData.Substring(m, 2);
                //    Array.Resize(ref DatainDec, DatainDec.Length + 1);
                //    DatainDec[DatainDec.Length - 1] = ((Convert.ToInt32(conversion, 16))).ToString();
                //}
                //for (int x = 0; x < DatainDec.Length; x++)
                //{
                //    dataAscii = dataAscii + DatainDec[x];
                //}
                dataAscii = ((Convert.ToInt32(FieldData, 16))).ToString();

                //c = new OleDbConnection();
                //c.ConnectionString = BCSConnectionString;
                //sb.Append(dataAscii);
                if (DataFieldName != "" && dataAscii != "")
                {
                    //c.Open();
                    //TempindexNmPlatDetails = TempindexNmPlatDetails + 1;
                    //dbQuery = "UPDATE NamePlate_Details SET [" + data + "]=('" + sb + "') WHERE [Index]=(" + index + ")";
                    //cmd = new OleDbCommand(dbQuery, c);
                    //cmd.ExecuteScalar();
                    //dbQuery = "insert into NamePlate_Details values('" + TempindexNmPlatDetails + "','" + index + "','" + DataFieldName + "','" + sb + "')";
                    //cmd = new OleDbCommand(dbQuery, c);
                    //dr = cmd.ExecuteReader();
                    //sb.Length = 0;
                    //SerialNoCounter = serialno;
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
        string unitdata;
        public void unit(string unitcode)
        {
            unitdata = "";
            if (unitcode == "23")
            { unitdata = "Volt"; }
            if (unitcode == "21")
            { unitdata = "Ampere"; }
            if (unitcode == "2C")
            { unitdata = "hertz"; }
            if (unitcode == "39")
            { unitdata = "Ampere-hour"; }

            if (unitcode == "20")
            { unitdata = "varh"; }
            if (unitcode == "1F")
            { unitdata = "VAh"; }

            //if (obiscode == "00000d0000ff")
            //{ data = "ACTIVITY CALENDER"; }

            if (unitcode == "1E")
            { unitdata = "Wh"; }

            if (unitcode == "1C")
            { unitdata = "VA"; }

            if (unitcode == "1B")
            { unitdata = "W"; }

        }
        public void ObisCode(string obiscode)
        {
            data = "";
            if (obiscode == "00005E5B0BFF")
            { data = "Category"; }
            if (obiscode == "00005E5B0CFF")
            { data = "Meter Rating"; }
            if (obiscode == "0000000100FF")
            { data = "BILLING PERIOD COUNTER"; }
            if (obiscode == "0000000101FF")
            { data = "AVAILABLE BILLINGPERIOD"; }

            if (obiscode == "0000000102FF")
            { data = "BILLING PERIOD"; }
            if (obiscode == "0000010000FF")
            { data = "Real Time Clock (Date and Time)"; }

            //if (obiscode == "00000d0000ff")
            //{ data = "ACTIVITY CALENDER"; }

            if (obiscode == "00000F0000FF")
            { data = "END BILLING PERIOD"; }

            if (obiscode == "0000160000FF")
            { data = "IEC HDLC setup"; }

            if (obiscode == "0000280000FF")
            { data = "CURRENT ASSOCIATION"; }

            if (obiscode == "0000280002FF")
            { data = "ASSOCIATION LS"; }

            //if (obiscode == "00002a0000ff")
            //{ data = "CL DEVICE NAME"; }

            if (obiscode == "00005E5B00FF")
            { data = "CUMULATIVE TAMP COUNT"; }

            if (obiscode == "00005E5B08FF")
            { data = "CP FAILURE DURATION"; }

            if (obiscode == "00005E5B09FF")
            { data = "METER TYPE"; }
            if (obiscode == "00002A0000FF")
            { data = "METER Make"; }
            if (obiscode == "0000600100FF")
            { data = "SERIAL NO"; }

            if (obiscode == "0000600101FF")
            { data = "MANUFACTURER NAME"; }

            if (obiscode == "0000600104FF")
            { data = "MANUFACTURE YEAR"; }

            if (obiscode == "0000600200FF")
            { data = "PROGRAMING COUNT"; }
            if (obiscode == "0000600700FF")
            { data = "POWER FAILURES;IN 3P"; }
            if (obiscode == "0000600B00FF")
            { data = "VOLTAGE TAMP PROFILE"; }
            if (obiscode == "0000600B01FF")
            { data = "CURRENT TAMP EVENT"; }
            if (obiscode == "0000600B02FF")
            { data = "POWER TAMPER EVENT"; }
            if (obiscode == "0000600B03FF")
            { data = "TRANSACTION TAMP EVENT "; }
            if (obiscode == "0000600B04FF")
            { data = "OTHER TAMPER EVENT"; }
            if (obiscode == "0000600B05FF")
            { data = "NONROLLOVER TAMP EVENT"; }
            if (obiscode == "0000636200FF")
            { data = "VOLTAGE TAMPER LOG"; }
            if (obiscode == "0000636201FF")
            { data = "CURRENT TAMPER LOG"; }
            if (obiscode == "0000636202FF")
            { data = "POWER TAMPER LOG"; }
            if (obiscode == "0000636203FF")
            { data = "TRANSACTION TAMPER LOG"; }
            if (obiscode == "0000636204FF")
            { data = " OTHER TAMPER LOG"; }
            if (obiscode == "0000636205FF")
            { data = " NONROLLOVER TAMPER LOG"; }
            if (obiscode == "0100000200FF")
            { data = "FIRMWARE VERSION NO"; }
            if (obiscode == "0100000402FF")
            { data = "CT RATIO"; }
            if (obiscode == "0100000403FF")
            { data = "PT RATIO"; }
            if (obiscode == "0100000800FF")
            { data = "DEMAND INT PERIOD"; }
            if (obiscode == "0100000804FF")
            { data = "PROFILE CAPTURE PERIOD"; }
            if (obiscode == "0100010700FF")
            { data = "Active Power (kW)"; }
            if (obiscode == "0100010800FF")
            { data = "CUMMULATIVE KWH"; }
            if (obiscode == "0100030700FF")
            { data = "SUM LI REACTIVE POWER + (QI+QII); INST. VALUE"; }
            if (obiscode == "0100050800FF")
            { data = "CUMMULATIVE KVARH"; }
            if (obiscode == "0100080800FF")
            { data = "CUMM ENERGY KVARH LEAD"; }
            if (obiscode == "0100090700FF")
            { data = "APPARENT POWER(KVA)"; }
            if (obiscode == "0100090800FF")
            { data = "CUMM ENERGY KVARH LAG"; }
            if (obiscode == "01000D0700FF")
            { data = "INSTANT 3-PHASE PF"; }
            if (obiscode == "01000E0700FF")
            { data = "INSTANT FREQUENCY"; }
            if (obiscode == "01001F0700FF")
            { data = "CURRENT(Ir)"; }
            if (obiscode == "0100200700FF")
            { data = "VOLTAGE(Vr)"; }
            if (obiscode == "0100210700FF")
            { data = "SIGNED PF(R-PHASE)"; }
            if (obiscode == "0100330700FF")
            { data = "CURRENT(Iy)"; }
            if (obiscode == "0100340700FF")
            { data = "VOLTAGE(Vy)"; }
            if (obiscode == "0100350700FF")
            { data = "SIGNED PF(Y-PHASE)"; }
            if (obiscode == "0100470700FF")
            { data = "CURRENT(Ib)"; }
            if (obiscode == "0100480700FF")
            { data = "VOLTAGE(Vb) "; }
            if (obiscode == "0100490700FF")
            { data = "SIGNED PF(B-PHASE)"; }
            if (obiscode == "01005E5B00FF")
            { data = "Instantaneous profile"; }
            if (obiscode == "01005E5B03FF")
            { data = "Instantaneous scaler profile"; }
            if (obiscode == "01005E5B04FF")
            { data = "LOAD SURVEY SCALER"; }
            if (obiscode == "01005E5B05FF")
            { data = "Day load PROFILE SCALER"; }
            if (obiscode == "01005E5B06FF")
            { data = "BILLING SCALER"; }
            if (obiscode == "01005E5B07FF")
            { data = "TAMPER SCALER"; }
            if (obiscode == "0100620100FF")
            { data = "BILLING PROFILE"; }
            if (obiscode == "0100630100FF")
            { data = "LOAD PROFILE"; }
            if (obiscode == "0100630200FF")
            { data = "Day load PROFILE"; }
            if (obiscode == "0000280001FF")
            { data = "ASSOCIATION"; }
            if (obiscode == "0000600102FF")
            { data = "DEVICE ID"; }
            if (obiscode == "0000290000FF")
            { data = "SAP ASSIGNMENT"; }
            if (obiscode == "0000010000FF")
            { data = "Real Time Clock (Date and Time)"; }
            if (obiscode == "01000C0700FF")
            { data = "Voltage"; }
            if (obiscode == "01000C1B00FF")
            { data = "Average Voltage"; }
         
            if (obiscode == "01000B0700FF")
            { data = "Phase Current"; }
            if (obiscode == "01005B0700FF")
            { data = "Neutral Current"; }
            if (obiscode == "01000D0700FF")
            { data = "Power Factor"; }
            if (obiscode == "01000E0700FF")
            { data = "Frequency"; }
            if (obiscode == "0100090700FF")
            { data = "Apparent power"; }
            if (obiscode == "0100010700FF")
            { data = "Active power"; }
            if (obiscode == "0100010800FF")
            { data = "kWh"; }
            if (obiscode == "0100010801FF")
            { data = "TZ1 kwh"; }
            if (obiscode == "0100010802FF")
            { data = "TZ2 kwh"; }
            if (obiscode == "0100010803FF")
            { data = "TZ3 kwh"; }
            if (obiscode == "0100010804FF")
            { data = "TZ4 kwh"; }
            if (obiscode == "0100010805FF")
            { data = "TZ5 kwh"; }
            if (obiscode == "0100010806FF")
            { data = "TZ6 kwh"; }
            if (obiscode == "0100010807FF")
            { data = "TZ7 kwh"; }
            if (obiscode == "0100010808FF")
            { data = "TZ8 kwh"; }
            if (obiscode == "0100090800FF")
            { data = "kVAh"; }
            if (obiscode == "0100090801FF")
            { data = "TZ1 kvah"; }
            if (obiscode == "0100090802FF")
            { data = "TZ2 kvah"; }
            if (obiscode == "0100090803FF")
            { data = "TZ3 kvah"; }
            if (obiscode == "0100090804FF")
            { data = "TZ4 kvah"; }
            if (obiscode == "0100090805FF")
            { data = "TZ5 kvah"; }
            if (obiscode == "0100090806FF")
            { data = "TZ6 kvah"; }
            if (obiscode == "0100090807FF")
            { data = "TZ7 kvah"; }
            if (obiscode == "0100090808FF")
            { data = "TZ8 kvah"; }
            if (obiscode == "0100010600FF")
            { data = "kW"; }
            if (obiscode == "0100010600FF")
            { data = "kW time"; }
            if (obiscode == "0100090600FF")
            { data = "kVA"; }
            if (obiscode == "0100090600FF")
            {
                if (atbyte == 2)
                {
                    data = "kVA MD";
                }
                else if (atbyte == 4)
                {
                    data = "kVA time";
                }
                }
            if (obiscode == "00005E5B0EFF")
            { data = "POH"; }
            if (obiscode == "00005E5B00FF")
            { data = "Tamper Count"; }
            if (obiscode == "0000000100FF")
            { data = "Billing Count"; }
            if (obiscode == "0000600200FF")
            { data = "Programing Count"; }
            if (obiscode == "0100011D00FF")
            { data = "Block Kwh"; }
            if (obiscode == "0100091D00FF")
            { data = "Block Kvah"; }
            if (obiscode == "01000D0000FF")
            { data = "BP Average power factor"; }
            if (obiscode == "01005E5B0EFF")
            { data = "Active ccurrent"; }
            if (obiscode == "00005E5B0DFF")
            { data = "Total power on time"; }
        }
        string datatype11;
        Int32 datalnth;
        public void DataType(string ChkDataType)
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
            if (ChkDataType == "0a")
            { datatype11 = "TAG_VISIBLE_STRING"; }
            if (ChkDataType == "0b")
            { datatype11 = "TAG_GENERALIZED_TIME"; }
            if (ChkDataType == "0d")
            { datatype11 = "TAG_BCD"; }
            if (ChkDataType == "0f")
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
            if (ChkDataType == "1a")
            { datatype11 = "TAG_DATE"; }
            if (ChkDataType == "1b")
            { datatype11 = "TAG_TIME"; }
            if (ChkDataType == "ff")
            { datatype11 = "TAG_DONTCARE"; }
        }
        string[] ExtractedData = new string[0];
        string[] chars = new string[] { "," };
        private void treeView1_NodeMouseDoubleClick(object sender, TreeNodeMouseClickEventArgs e)
        {
            SNRM();
            CSOEM();
           // objectlist();

            if (treeView1.SelectedNode.Parent != null)
            {
                string ff = treeView1.SelectedNode.Parent.Text.ToString();
                string g = (treeView1.SelectedNode.Index.ToString());
                byte atbyte = (byte)(int.Parse(g, NumberStyles.HexNumber) + 1);
                int sat = ff.IndexOf("(", 0) + 1;
                int end = ff.IndexOf(")", sat);
                string val = ff.Substring(sat, end - sat);
                int ind = val.IndexOf(".");
                // string s = val.Substring(0, ind).ToString("X");
                string s = int.Parse(val.Substring(0, ind)).ToString("X");
                byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));
                //byte[] array = Encoding.ASCII.GetBytes(s);
                //byte obsb = Convert.ToByte(s);
                val = val.Remove(0, ind + 1);
                int ind1 = val.IndexOf(".");
                string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
                byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));
                // Int32 obs1 = (Int32.Parse(s1, NumberStyles.HexNumber));
                // byte[] array1 = Encoding.ASCII.GetBytes(s1);
                //byte obsb1 = Convert.ToByte(s1);ght
                val = val.Remove(0, ind1 + 1);
                int ind2 = val.IndexOf(".");
                string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
                byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));
                // byte[] array2 = Encoding.ASCII.GetBytes(s2);
                //byte obsb2 = Convert.ToByte(s2);
                val = val.Remove(0, ind2 + 1);
                int ind3 = val.IndexOf(".");
                string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
                byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));
                // byte[] array3 = Encoding.ASCII.GetBytes(s3);
                //byte obsb3 = Convert.ToByte(s3);
                val = val.Remove(0, ind3 + 1);
                int ind4 = val.IndexOf(".");
                string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
                byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));
                //   byte[] array4 = Encoding.ASCII.GetBytes(s4);
                //byte obsb4 = Convert.ToByte(s4);
                val = val.Remove(0, ind4 + 1);
                string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
                byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
                // byte[] array5 = Encoding.ASCII.GetBytes(s5);
                //byte obsb5 = Convert.ToByte(s5);

                string[] rcvArray1 = new string[0];
                int attemp = 0;
                bool dwnldsuccess = false, realdata = false;
                string chckdata = "";
                byte checksum = 0;
                string ch;
                byte[] gncmd = new byte[0];


                gncmd = new byte[27] { 0x7E, 0xA0, 0x19, 0x03, 0x41, 0x32, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x01, obs, obs1, obs2, obs3, obs4, obs5, atbyte, 0x00, 0x00, 0x00, 0x7E };

                //   byte[] gncmd = new byte[10] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00,0x1C };
                //byte[] cmd = new byte[13] { 0x42, 0x53, 0x53, 0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0xF8, 0xFF, 0xFF, 0xFF, 0x00 };
                string[] rcvArray = new string[0];
                if (gncmd.Length == 9)
                {
                    byte cm = 1;
                    fcs_cal(gncmd, cm);
                }
                if (gncmd.Length > 9)
                {
                    byte cm = 1;
                    hcs_cal(gncmd, cm);
                    fcs_cal(gncmd, cm);
                }
                int payload = 0;
                if (!serialPort1.IsOpen)
                    serialPort1.Open();
                serialPort1.BaseStream.Flush();
                serialPort1.DiscardInBuffer();
                serialPort1.DiscardOutBuffer();
                //Thread.Sleep(1000);
                serialPort1.Write(gncmd, 0, gncmd.Length);
                newline = true;
                StrInTextBox = "Sending DISC...";
                //  textBox2.AppendText(Environment.NewLine);
                this.Invoke(new EventHandler(DisplayText));

                // textBox2.AppendText(Environment.NewLine);
                newline = true;
                int bytes = gncmd.Length;

                byte[] comBuffer = new byte[bytes];

                // serialPort1.Read(comBuffer, 0, bytes);
                Array.Copy(gncmd, comBuffer, gncmd.Length);
                StrInTextBox = ByteToHex(comBuffer);
                textBox1.ForeColor = Color.Red;
                this.Invoke(new EventHandler(DisplayText));
                //serialPort1.BaseStream.Flush();
                //serialPort1.DiscardInBuffer();

                while (true)
                {
                    try
                    {
                        //   con.Open();

                        //string db1 = "insert into DataPorts  ([Port_Data]) values('" + sb + "')";
                        //cmd = new OleDbCommand(db1, con);
                        //cmd.ExecuteScalar();
                        serialPort1.ReadTimeout = 8000;
                        int portdata = serialPort1.ReadByte();
                        string data = int.Parse(portdata.ToString()).ToString("X");
                        if (data.Length == 1)
                            data = "0" + data;
                        Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                        rcvArray1[rcvArray1.Length - 1] = data;
                        chckdata = chckdata + data;
                        if (realdata && rcvArray.Length == 3 && data == "FF")
                        {
                            rcvArray = new string[0];
                            chckdata = "";
                            realdata = false;
                        }
                        //if (rcvArray.Length == 3 && data != "FF")
                        //{
                        //    //  rcvArray = new string[0];
                        //    //   chckdata = "";
                        //    realdata = true;
                        //}

                        if (realdata)
                        {
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                        {
                            string pay = chckdata.Substring(2, 4);
                            //string g = "A1";
                            //string h = "2E";
                            Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                            //   string SupportedParaInBin = Convert.ToString(Convert.ToInt16(h, 16), 2);
                            string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                            string g1 = SupportedParaInBin1.Remove(0, 5);
                            Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                            Int32 d = ftday1 << 8;
                            payload = ftday | d;
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);
                            //rcvArray[rcvArray.Length - 3] = "42";
                            //rcvArray[rcvArray.Length - 2] = "53";
                            //rcvArray[rcvArray.Length - 1] = "53";
                            //  rcvArray[rcvArray.Length - 3] = "41";
                            //  rcvArray[rcvArray.Length - 4] = chckdata.Substring(chckdata.Length - 8, 2);
                            rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                            rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                            rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                            realdata = true;


                        }

                        if (realdata == true && rcvArray.Length == payload + 1)
                        //  if (rcvArray.Length == payload + 13)
                        {
                            dwnldsuccess = true;
                            //  attemp = 0;
                           
                            break;
                        }

                    }
                    catch (TimeoutException o)
                    {
                        attemp++;
                        dwnldsuccess = false;
                        //MessageBox.Show("Attemp" + attemp.ToString());
                        serialPort1.BaseStream.Flush();
                        serialPort1.DiscardInBuffer();
                        serialPort1.DiscardOutBuffer();
                        newline = true;
                        StrInTextBox = "Received UA frame  - ..";
                        this.Invoke(new EventHandler(DisplayText));
                        StrInTextBox = "......NOT OK";
                        this.Invoke(new EventHandler(DisplayText));
                        break;
                    }

                }
                byte[] bytesa = new byte[rcvArray1.Length];
                for (int i = 0; i < rcvArray1.Length; i++)
                {
                    bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
                }
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                if (dwnldsuccess == true)
                {
                    byte cm = 1;
                    //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                    hcs_cal(bytesa, cm);
                    fcs_cal(bytesa, cm);
                    if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                    {

                    }
                    else
                    {

                    }
                    datatypefunc(rcvArray);
                }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    //  textBox2.AppendText(Environment.NewLine);
                    this.Invoke(new EventHandler(DisplayText));
                    // 

                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";
                    //  byte[] comBuffer1 = new byte[bytes1];
                    string[] comBuffer1 = new string[bytes1];
                    // serialPort1.Read(comBuffer1, 0, bytes1);
                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                    //  StrInTextBox = ByteToHex(comBuffer1);
                    for (int r = 0; r < comBuffer1.Length; r++)
                    {
                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    }
                    textBox1.ForeColor = Color.Red;
                    this.Invoke(new EventHandler(DisplayText));
                }

                disconnt();
            }
        }
        string FieldData;
        Int32 VarCountr;
        string data;
        string type1;
        public void datatypefunc( string [] obsiss)
        {
            VarCountr = 14;
            if (obsiss[VarCountr] == "09")
            {
                type1 = "Octal_string";
                FieldData = "";
                VarCountr = VarCountr + 1;
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                int re = Convert.ToInt32(typeOfData2, 16);
                for (int qe = 0; qe < re; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
              //  ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }


            else if (obsiss[VarCountr] == "15")
            {
                type1 = "TAG_INT32";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                for (int qe = 0; qe < 4; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
               // ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "17")
            {
                type1 = "TAG_UINT32";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                for (int qe = 0; qe < 4; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
               // ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }

            else if (obsiss[VarCountr] == "15")
            {
                type1 = "TAG_INT8";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 1; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
             //   ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";

            }
            else if (obsiss[VarCountr] == "16")
            {
                type1 = "TAG_INT16";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                for (int qe = 0; qe < 2; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
               // ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "18")
            {
                type1 = "TAG_UINT8";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 1; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
              //  ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "18")
            {
                type1 = "TAG_UINT16";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                for (int qe = 0; qe < 2; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
              //  ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "20")
            {
                type1 = "TAG_INT64";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 8; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
              //  ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "21")
            {
                type1 = "TAG_UINT64";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 8; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
             //   ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "23")
            {
                type1 = "TAG_FLOAT32";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 4; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
             //   ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "24")
            {
                type1 = "TAG_FLOAT64";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 8; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
             //   ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }

            else if (obsiss[VarCountr] == "25")
            {
                type1 = "TAG_DATETIME";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 12; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
             //   ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "26")
            {
                type1 = "TAG_DATE";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 5; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
            //    ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
            else if (obsiss[VarCountr] == "27")
            {
                type1 = "TAG_TIME";
                FieldData = "";
                string typeOfData2 = obsiss[VarCountr];
                VarCountr = VarCountr + 1;
                for (int qe = 0; qe < 4; qe++)
                {
                    FieldData = FieldData + obsiss[VarCountr];
                    VarCountr = VarCountr + 1;
                }
             //   ConvertForAllData(data, MasterByteArray, VarCountr);
                data = "";
            }
        }
        private void treeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {

        }

        private void button3_Click(object sender, EventArgs e)
        {

        }
        }
    }


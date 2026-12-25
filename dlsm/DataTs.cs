using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Globalization;
using System.IO.Ports;
using System.IO;
using System.Configuration;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Modes;
using Org.BouncyCastle.Crypto.Parameters;

namespace dlsm
{
    public partial class Data1 : Form
    {
        public Data1(string password, string mtmake, string mode, string port, int buad,string ekey)
        {
            hlspass = password;
            mttmake = mtmake;
            modee = mode;
            portt = port;
            buadd = buad;
            encykey = ekey;
            InitializeComponent();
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
            // assert(sizeof (u16)==2);
            // assert(((u16)-1)>0);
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
            int lenn = soradd + desadd + 3;
            UInt64 i, j;
            fcs = PPPINITFCS16;
            for (int y = 1; y <= lenn; y++)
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
                //in_buff[6] = (byte)i;
                //in_buff[7] = (byte)j;
                in_buff[lenn + 1] = (byte)i;
                in_buff[lenn + 2] = (byte)j;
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
            //   payload_byte = in_buff[2];
            string s1 = in_buff[1].ToString("X");

            string s2 = in_buff[2].ToString("X");
            if (s2.Length == 1)
            {
                s2 = "0" + s2;
            }
            string chckdata = s1 + s2;
            string pay = chckdata.Substring(0, 4);
            payload_byte = (UInt64.Parse(pay.Substring(1, 3), NumberStyles.HexNumber));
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

        byte[] sbox = new byte[]{
  //0     1    2      3     4    5     6     7      8    9     A      B    C     D     E     F
  0x63, 0x7c, 0x77, 0x7b, 0xf2, 0x6b, 0x6f, 0xc5, 0x30, 0x01, 0x67, 0x2b, 0xfe, 0xd7, 0xab, 0x76,
  0xca, 0x82, 0xc9, 0x7d, 0xfa, 0x59, 0x47, 0xf0, 0xad, 0xd4, 0xa2, 0xaf, 0x9c, 0xa4, 0x72, 0xc0,
  0xb7, 0xfd, 0x93, 0x26, 0x36, 0x3f, 0xf7, 0xcc, 0x34, 0xa5, 0xe5, 0xf1, 0x71, 0xd8, 0x31, 0x15,
  0x04, 0xc7, 0x23, 0xc3, 0x18, 0x96, 0x05, 0x9a, 0x07, 0x12, 0x80, 0xe2, 0xeb, 0x27, 0xb2, 0x75,
  0x09, 0x83, 0x2c, 0x1a, 0x1b, 0x6e, 0x5a, 0xa0, 0x52, 0x3b, 0xd6, 0xb3, 0x29, 0xe3, 0x2f, 0x84,
  0x53, 0xd1, 0x00, 0xed, 0x20, 0xfc, 0xb1, 0x5b, 0x6a, 0xcb, 0xbe, 0x39, 0x4a, 0x4c, 0x58, 0xcf,
  0xd0, 0xef, 0xaa, 0xfb, 0x43, 0x4d, 0x33, 0x85, 0x45, 0xf9, 0x02, 0x7f, 0x50, 0x3c, 0x9f, 0xa8,
  0x51, 0xa3, 0x40, 0x8f, 0x92, 0x9d, 0x38, 0xf5, 0xbc, 0xb6, 0xda, 0x21, 0x10, 0xff, 0xf3, 0xd2,
  0xcd, 0x0c, 0x13, 0xec, 0x5f, 0x97, 0x44, 0x17, 0xc4, 0xa7, 0x7e, 0x3d, 0x64, 0x5d, 0x19, 0x73,
  0x60, 0x81, 0x4f, 0xdc, 0x22, 0x2a, 0x90, 0x88, 0x46, 0xee, 0xb8, 0x14, 0xde, 0x5e, 0x0b, 0xdb,
  0xe0, 0x32, 0x3a, 0x0a, 0x49, 0x06, 0x24, 0x5c, 0xc2, 0xd3, 0xac, 0x62, 0x91, 0x95, 0xe4, 0x79,
  0xe7, 0xc8, 0x37, 0x6d, 0x8d, 0xd5, 0x4e, 0xa9, 0x6c, 0x56, 0xf4, 0xea, 0x65, 0x7a, 0xae, 0x08,
  0xba, 0x78, 0x25, 0x2e, 0x1c, 0xa6, 0xb4, 0xc6, 0xe8, 0xdd, 0x74, 0x1f, 0x4b, 0xbd, 0x8b, 0x8a,
  0x70, 0x3e, 0xb5, 0x66, 0x48, 0x03, 0xf6, 0x0e, 0x61, 0x35, 0x57, 0xb9, 0x86, 0xc1, 0x1d, 0x9e,
  0xe1, 0xf8, 0x98, 0x11, 0x69, 0xd9, 0x8e, 0x94, 0x9b, 0x1e, 0x87, 0xe9, 0xce, 0x55, 0x28, 0xdf,
  0x8c, 0xa1, 0x89, 0x0d, 0xbf, 0xe6, 0x42, 0x68, 0x41, 0x99, 0x2d, 0x0f, 0xb0, 0x54, 0xbb, 0x16 };
        byte[] rsbox = new byte[] {
  0x52, 0x09, 0x6a, 0xd5, 0x30, 0x36, 0xa5, 0x38, 0xbf, 0x40, 0xa3, 0x9e, 0x81, 0xf3, 0xd7, 0xfb,
  0x7c, 0xe3, 0x39, 0x82, 0x9b, 0x2f, 0xff, 0x87, 0x34, 0x8e, 0x43, 0x44, 0xc4, 0xde, 0xe9, 0xcb,
  0x54, 0x7b, 0x94, 0x32, 0xa6, 0xc2, 0x23, 0x3d, 0xee, 0x4c, 0x95, 0x0b, 0x42, 0xfa, 0xc3, 0x4e,
  0x08, 0x2e, 0xa1, 0x66, 0x28, 0xd9, 0x24, 0xb2, 0x76, 0x5b, 0xa2, 0x49, 0x6d, 0x8b, 0xd1, 0x25,
  0x72, 0xf8, 0xf6, 0x64, 0x86, 0x68, 0x98, 0x16, 0xd4, 0xa4, 0x5c, 0xcc, 0x5d, 0x65, 0xb6, 0x92,
  0x6c, 0x70, 0x48, 0x50, 0xfd, 0xed, 0xb9, 0xda, 0x5e, 0x15, 0x46, 0x57, 0xa7, 0x8d, 0x9d, 0x84,
  0x90, 0xd8, 0xab, 0x00, 0x8c, 0xbc, 0xd3, 0x0a, 0xf7, 0xe4, 0x58, 0x05, 0xb8, 0xb3, 0x45, 0x06,
  0xd0, 0x2c, 0x1e, 0x8f, 0xca, 0x3f, 0x0f, 0x02, 0xc1, 0xaf, 0xbd, 0x03, 0x01, 0x13, 0x8a, 0x6b,
  0x3a, 0x91, 0x11, 0x41, 0x4f, 0x67, 0xdc, 0xea, 0x97, 0xf2, 0xcf, 0xce, 0xf0, 0xb4, 0xe6, 0x73,
  0x96, 0xac, 0x74, 0x22, 0xe7, 0xad, 0x35, 0x85, 0xe2, 0xf9, 0x37, 0xe8, 0x1c, 0x75, 0xdf, 0x6e,
  0x47, 0xf1, 0x1a, 0x71, 0x1d, 0x29, 0xc5, 0x89, 0x6f, 0xb7, 0x62, 0x0e, 0xaa, 0x18, 0xbe, 0x1b,
  0xfc, 0x56, 0x3e, 0x4b, 0xc6, 0xd2, 0x79, 0x20, 0x9a, 0xdb, 0xc0, 0xfe, 0x78, 0xcd, 0x5a, 0xf4,
  0x1f, 0xdd, 0xa8, 0x33, 0x88, 0x07, 0xc7, 0x31, 0xb1, 0x12, 0x10, 0x59, 0x27, 0x80, 0xec, 0x5f,
  0x60, 0x51, 0x7f, 0xa9, 0x19, 0xb5, 0x4a, 0x0d, 0x2d, 0xe5, 0x7a, 0x9f, 0x93, 0xc9, 0x9c, 0xef,
  0xa0, 0xe0, 0x3b, 0x4d, 0xae, 0x2a, 0xf5, 0xb0, 0xc8, 0xeb, 0xbb, 0x3c, 0x83, 0x53, 0x99, 0x61,
  0x17, 0x2b, 0x04, 0x7e, 0xba, 0x77, 0xd6, 0x26, 0xe1, 0x69, 0x14, 0x63, 0x55, 0x21, 0x0c, 0x7d };
        byte[] Rcon = new byte[]{
  0x8d, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1b, 0x36, 0x6c, 0xd8, 0xab, 0x4d, 0x9a,
  0x2f, 0x5e, 0xbc, 0x63, 0xc6, 0x97, 0x35, 0x6a, 0xd4, 0xb3, 0x7d, 0xfa, 0xef, 0xc5, 0x91, 0x39,
  0x72, 0xe4, 0xd3, 0xbd, 0x61, 0xc2, 0x9f, 0x25, 0x4a, 0x94, 0x33, 0x66, 0xcc, 0x83, 0x1d, 0x3a,
  0x74, 0xe8, 0xcb, 0x8d, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1b, 0x36, 0x6c, 0xd8,
  0xab, 0x4d, 0x9a, 0x2f, 0x5e, 0xbc, 0x63, 0xc6, 0x97, 0x35, 0x6a, 0xd4, 0xb3, 0x7d, 0xfa, 0xef,
  0xc5, 0x91, 0x39, 0x72, 0xe4, 0xd3, 0xbd, 0x61, 0xc2, 0x9f, 0x25, 0x4a, 0x94, 0x33, 0x66, 0xcc,
  0x83, 0x1d, 0x3a, 0x74, 0xe8, 0xcb, 0x8d, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20, 0x40, 0x80, 0x1b,
  0x36, 0x6c, 0xd8, 0xab, 0x4d, 0x9a, 0x2f, 0x5e, 0xbc, 0x63, 0xc6, 0x97, 0x35, 0x6a, 0xd4, 0xb3,
  0x7d, 0xfa, 0xef, 0xc5, 0x91, 0x39, 0x72, 0xe4, 0xd3, 0xbd, 0x61, 0xc2, 0x9f, 0x25, 0x4a, 0x94,
  0x33, 0x66, 0xcc, 0x83, 0x1d, 0x3a, 0x74, 0xe8, 0xcb, 0x8d, 0x01, 0x02, 0x04, 0x08, 0x10, 0x20,
  0x40, 0x80, 0x1b, 0x36, 0x6c, 0xd8, 0xab, 0x4d, 0x9a, 0x2f, 0x5e, 0xbc, 0x63, 0xc6, 0x97, 0x35,
  0x6a, 0xd4, 0xb3, 0x7d, 0xfa, 0xef, 0xc5, 0x91, 0x39, 0x72, 0xe4, 0xd3, 0xbd, 0x61, 0xc2, 0x9f,
  0x25, 0x4a, 0x94, 0x33, 0x66, 0xcc, 0x83, 0x1d, 0x3a, 0x74, 0xe8, 0xcb, 0x8d, 0x01, 0x02, 0x04,
  0x08, 0x10, 0x20, 0x40, 0x80, 0x1b, 0x36, 0x6c, 0xd8, 0xab, 0x4d, 0x9a, 0x2f, 0x5e, 0xbc, 0x63,
  0xc6, 0x97, 0x35, 0x6a, 0xd4, 0xb3, 0x7d, 0xfa, 0xef, 0xc5, 0x91, 0x39, 0x72, 0xe4, 0xd3, 0xbd,
  0x61, 0xc2, 0x9f, 0x25, 0x4a, 0x94, 0x33, 0x66, 0xcc, 0x83, 0x1d, 0x3a, 0x74, 0xe8, 0xcb, 0x8d };
        public byte getSBoxValue(byte num)
        {
            return sbox[num];
        }
        public byte getSBoxInvert(byte num)
        {
            return rsbox[num];
        }
        public void test_encrypt_ecb()
        {
            UInt16 i;

            //41 65 77 5F 4D 31 31 5F 44 4C 4D 53 32 30 31 37
            // 52 45 4E 45 53 41 53 5F 50 36 77 52 4A 32 31 46
            string passs = hlspass;
            byte PASS1 = Convert.ToByte(Convert.ToChar(passs.Substring(0, 1)));
            byte PASS2 = Convert.ToByte(Convert.ToChar(passs.Substring(1, 1)));
            byte PASS3 = Convert.ToByte(Convert.ToChar(passs.Substring(2, 1)));
            byte PASS4 = Convert.ToByte(Convert.ToChar(passs.Substring(3, 1)));
            byte PASS5 = Convert.ToByte(Convert.ToChar(passs.Substring(4, 1)));
            byte PASS6 = Convert.ToByte(Convert.ToChar(passs.Substring(5, 1)));
            byte PASS7 = Convert.ToByte(Convert.ToChar(passs.Substring(6, 1)));
            byte PASS8 = Convert.ToByte(Convert.ToChar(passs.Substring(7, 1)));
            byte PASS9 = Convert.ToByte(Convert.ToChar(passs.Substring(8, 1)));
            byte PASS10 = Convert.ToByte(Convert.ToChar(passs.Substring(9, 1)));
            byte PASS11 = Convert.ToByte(Convert.ToChar(passs.Substring(10, 1)));
            byte PASS12 = Convert.ToByte(Convert.ToChar(passs.Substring(11, 1)));
            byte PASS13 = Convert.ToByte(Convert.ToChar(passs.Substring(12, 1)));
            byte PASS14 = Convert.ToByte(Convert.ToChar(passs.Substring(13, 1)));
            byte PASS15 = Convert.ToByte(Convert.ToChar(passs.Substring(14, 1)));
            byte PASS16 = Convert.ToByte(Convert.ToChar(passs.Substring(15, 1)));
            byte[] key = new byte[16] { PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16 };

            //   byte[] key = new byte[16] { 0x41, 0x65, 0x77, 0x5F, 0x4D, 0x31, 0x31, 0x5F, 0x44, 0x4C, 0x4D, 0x53, 0x32, 0x30, 0x31, 0x37 };
            byte[] outt = new byte[16] { 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 };




            byte[] inn = new byte[16] { 0x52, 0x45, 0x4E, 0x45, 0x53, 0x41, 0x53, 0x5F, 0x50, 0x36, 0x77, 0x52, 0x4A, 0x32, 0x31, 0x46 };
            byte[] buffer = new byte[16];

            AES_ECB_encrypt(inn, key, buffer, 16);


        }
        uint AES256 = 2;
        byte[][] state = new byte[4][];
        public void test_decrypt_ecb()
        {
            UInt16 i = 0;
            string passs = hlspass;
            byte PASS1 = Convert.ToByte(Convert.ToChar(passs.Substring(0, 1)));
            byte PASS2 = Convert.ToByte(Convert.ToChar(passs.Substring(1, 1)));
            byte PASS3 = Convert.ToByte(Convert.ToChar(passs.Substring(2, 1)));
            byte PASS4 = Convert.ToByte(Convert.ToChar(passs.Substring(3, 1)));
            byte PASS5 = Convert.ToByte(Convert.ToChar(passs.Substring(4, 1)));
            byte PASS6 = Convert.ToByte(Convert.ToChar(passs.Substring(5, 1)));
            byte PASS7 = Convert.ToByte(Convert.ToChar(passs.Substring(6, 1)));
            byte PASS8 = Convert.ToByte(Convert.ToChar(passs.Substring(7, 1)));
            byte PASS9 = Convert.ToByte(Convert.ToChar(passs.Substring(8, 1)));
            byte PASS10 = Convert.ToByte(Convert.ToChar(passs.Substring(9, 1)));
            byte PASS11 = Convert.ToByte(Convert.ToChar(passs.Substring(10, 1)));
            byte PASS12 = Convert.ToByte(Convert.ToChar(passs.Substring(11, 1)));
            byte PASS13 = Convert.ToByte(Convert.ToChar(passs.Substring(12, 1)));
            byte PASS14 = Convert.ToByte(Convert.ToChar(passs.Substring(13, 1)));
            byte PASS15 = Convert.ToByte(Convert.ToChar(passs.Substring(14, 1)));
            byte PASS16 = Convert.ToByte(Convert.ToChar(passs.Substring(15, 1)));
            byte[] key = new byte[16] { PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16 };
            //  byte[] key = new byte[16] { 0x41, 0x65, 0x77, 0x5F, 0x4D, 0x31, 0x31, 0x5F, 0x44, 0x4C, 0x4D, 0x53, 0x32, 0x30, 0x31, 0x37 };
            byte[] outt = new byte[16] { 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 };

            byte[] inn = new byte[16] { 0x87, 0x9D, 0xB8, 0x16, 0x39, 0x0E, 0x3D, 0xE2, 0xDC, 0x65, 0x9c, 0x12, 0x28, 0x78, 0xC5, 0x13 };



            //uint8_t out[]  = {0x6b, 0xc1, 0xbe, 0xe2, 0x2e, 0x40, 0x9f, 0x96, 0xe9, 0x3d, 0x7e, 0x11, 0x73, 0x93, 0x17, 0x2a};
            byte[] buffer = new byte[16];

            AES_ECB_decrypt(inn, key, buffer, 16);

        }
        public void AES_ECB_decrypt(byte[] input, byte[] key, byte[] output, UInt16 length)
        {
            for (int i = 0; i < state.Length; i++)
            {
                state[i] = new byte[4];
            }
            unsafe
            {
                Array.Copy(input, output, length);
                int len = 1;
                int j = 0;
                int ii = 0;
                int* pMyArray1 = (int*)state[0][0];
                byte g = 0;
                for (int i = 0; i < 16; i++)
                {
                    fixed (byte* pout = &output[i])
                        for (int index = 0; index < len; index++)
                        {

                            state[ii][j] = *pout;
                            if (j == 3)
                            {
                                j = 0;
                                ii++;
                            }
                            else
                            {
                                j++;
                            }

                        }
                }
                int* pMyArray = (int*)output[0];



            }


            Key = key;
            KeyExpansion();

            // The next function call encrypts the PlainText with the Key using AES algorithm.
            InvCipher();
            int u = 0;
            for (int i = 0; i < 4; i++)
            {

                for (int j = 0; j < 4; j++)
                {
                    output[u] = state[i][j];
                    u++;
                }
            }
        }
        public void AES_ECB_encrypt(byte[] input, byte[] key, byte[] output, UInt16 length)
        {
            for (int i = 0; i < state.Length; i++)
            {
                state[i] = new byte[4];
            }
            unsafe
            {
                Array.Copy(input, output, length);
                int len = 1;
                int j = 0;
                int ii = 0;
                int* pMyArray1 = (int*)state[0][0];
                byte g = 0;
                for (int i = 0; i < 16; i++)
                {
                    fixed (byte* pout = &output[i])
                        for (int index = 0; index < len; index++)
                        {

                            state[ii][j] = *pout;
                            if (j == 3)
                            {
                                j = 0;
                                ii++;
                            }
                            else
                            {
                                j++;
                            }

                        }
                }
                int* pMyArray = (int*)output[0];



            }


            Key = key;
            KeyExpansion();

            // The next function call encrypts the PlainText with the Key using AES algorithm.
            Cipher();
            int u = 0;
            for (int i = 0; i < 4; i++)
            {

                for (int j = 0; j < 4; j++)
                {
                    output[u] = state[i][j];
                    u++;
                }
            }

        }
        public void Cipher()
        {
            byte round = 0;

            // Add the First round key to the state before starting the rounds.
            AddRoundKey(0);

            // There will be Nr rounds.
            // The first Nr-1 rounds are identical.
            // These Nr-1 rounds are executed in the loop below.
            for (round = 1; round < Nr; ++round)
            {
                Subuints();
                ShiftRows();
                MixColumns();
                AddRoundKey(round);
            }

            // The last round is given below.
            // The MixColumns function is not here in the last round.
            Subuints();
            ShiftRows();
            AddRoundKey(Nr);
        }
        public void InvCipher()
        {
            byte round = 0;

            // Add the First round key to the state before starting the rounds.
            AddRoundKey(Nr);

            // There will be Nr rounds.
            // The first Nr-1 rounds are identical.
            // These Nr-1 rounds are executed in the loop below.
            Int16 hg = Convert.ToInt16(Nr - 1);
            byte hg1 = Convert.ToByte(hg);
            for (round = hg1; round > 0; --round)
            {
                InvShiftRows();
                InvSubBytes();
                AddRoundKey(round);
                InvMixColumns();
            }

            // The last round is given below.
            // The MixColumns function is not here in the last round.
            InvShiftRows();
            InvSubBytes();
            AddRoundKey(0);
        }
        public void InvSubBytes()
        {
            byte i, j;
            for (i = 0; i < 4; ++i)
            {
                for (j = 0; j < 4; ++j)
                {
                    (state)[j][i] = getSBoxInvert((state)[j][i]);
                }
            }
        }
        public void Subuints()
        {

            byte i, j;
            for (i = 0; i < 4; ++i)
            {
                for (j = 0; j < 4; ++j)
                {
                    (state)[j][i] = getSBoxValue((state)[j][i]);
                }
            }
        }
        public void ShiftRows()
        {
            uint temp;

            // Rotate first row 1 columns to left  
            temp = (state)[0][1];
            (state)[0][1] = (state)[1][1];
            (state)[1][1] = (state)[2][1];
            (state)[2][1] = (state)[3][1];
            (state)[3][1] = Convert.ToByte(temp);

            // Rotate second row 2 columns to left  
            temp = (state)[0][2];
            (state)[0][2] = (state)[2][2];
            (state)[2][2] = Convert.ToByte(temp);

            temp = (state)[1][2];
            (state)[1][2] = (state)[3][2];
            (state)[3][2] = Convert.ToByte(temp);

            // Rotate third row 3 columns to left
            temp = (state)[0][3];
            (state)[0][3] = (state)[3][3];
            (state)[3][3] = (state)[2][3];
            (state)[2][3] = (state)[1][3];
            (state)[1][3] = Convert.ToByte(temp);
        }
        public void InvShiftRows()
        {
            uint temp;

            // Rotate first row 1 columns to right
            temp = (state)[3][1];
            (state)[3][1] = (state)[2][1];
            (state)[2][1] = (state)[1][1];
            (state)[1][1] = (state)[0][1];
            (state)[0][1] = Convert.ToByte(temp); ;

            // Rotate second row 2 columns to right
            temp = (state)[0][2];
            (state)[0][2] = (state)[2][2];
            (state)[2][2] = Convert.ToByte(temp); ;

            temp = (state)[1][2];
            (state)[1][2] = (state)[3][2];
            (state)[3][2] = Convert.ToByte(temp); ;

            // Rotate third row 3 columns to right
            temp = (state)[0][3];
            (state)[0][3] = (state)[1][3];
            (state)[1][3] = (state)[2][3];
            (state)[2][3] = (state)[3][3];
            (state)[3][3] = Convert.ToByte(temp); ;
        }
        public byte xtime(byte x)
        {
            return Convert.ToByte(((x << 1 & 0x00FF) ^ (((x >> 7) & 1) * 0x1b)));
        }
        public void MixColumns()
        {
            byte i;
            byte Tmp, Tm, t;
            for (i = 0; i < 4; ++i)
            {
                t = (state)[i][0];
                Tmp = Convert.ToByte((state)[i][0] ^ (state)[i][1] ^ (state)[i][2] ^ (state)[i][3]);
                Tm = Convert.ToByte((state)[i][0] ^ (state)[i][1]); Tm = xtime(Tm); (state)[i][0] ^= Convert.ToByte(Tm ^ Tmp);
                Tm = Convert.ToByte((state)[i][1] ^ (state)[i][2]); Tm = xtime(Tm); (state)[i][1] ^= Convert.ToByte(Tm ^ Tmp);
                Tm = Convert.ToByte((state)[i][2] ^ (state)[i][3]); Tm = xtime(Tm); (state)[i][2] ^= Convert.ToByte(Tm ^ Tmp);
                Tm = Convert.ToByte((state)[i][3] ^ t); Tm = xtime(Tm); (state)[i][3] ^= Convert.ToByte(Tm ^ Tmp);
            }
        }
        public void InvMixColumns()
        {
            byte i;
            byte a, b, c, d;
            for (i = 0; i < 4; ++i)
            {
                a = (state)[i][0];
                b = (state)[i][1];
                c = (state)[i][2];
                d = (state)[i][3];

                (state)[i][0] = Convert.ToByte(Multiply(a, 0x0e) ^ Multiply(b, 0x0b) ^ Multiply(c, 0x0d) ^ Multiply(d, 0x09));
                (state)[i][1] = Convert.ToByte(Multiply(a, 0x09) ^ Multiply(b, 0x0e) ^ Multiply(c, 0x0b) ^ Multiply(d, 0x0d));
                (state)[i][2] = Convert.ToByte(Multiply(a, 0x0d) ^ Multiply(b, 0x09) ^ Multiply(c, 0x0e) ^ Multiply(d, 0x0b));
                (state)[i][3] = Convert.ToByte(Multiply(a, 0x0b) ^ Multiply(b, 0x0d) ^ Multiply(c, 0x09) ^ Multiply(d, 0x0e));
            }
        }
        public byte Multiply(byte x, byte y)
        {
            return Convert.ToByte((((y & 1) * x) ^
                 ((y >> 1 & 1) * xtime(x)) ^
                 ((y >> 2 & 1) * xtime(xtime(x))) ^
                 ((y >> 3 & 1) * xtime(xtime(xtime(x)))) ^
                 ((y >> 4 & 1) * xtime(xtime(xtime(xtime(x)))))));
        }
        public void AddRoundKey(byte round)
        {
            byte i, j;
            for (i = 0; i < 4; ++i)
            {
                for (j = 0; j < 4; ++j)
                {
                    (state)[i][j] ^= RoundKey[round * Nb * 4 + i * Nb + j];
                }
            }
        }
        byte[] RoundKey = new byte[176];
        byte[] Key = new byte[0];
        byte Nk = 4; byte Nb = 4; byte Nr = 10;
        public void KeyExpansion()
        {
            byte i, k;
            byte[] tempa = new byte[4]; // Used for the column/row operations

            // The first round key is the key itself.
            for (i = 0; i < Nk; ++i)
            {
                RoundKey[(i * 4) + 0] = Key[(i * 4) + 0];
                RoundKey[(i * 4) + 1] = Key[(i * 4) + 1];
                RoundKey[(i * 4) + 2] = Key[(i * 4) + 2];
                RoundKey[(i * 4) + 3] = Key[(i * 4) + 3];
            }

            // All other round keys are found from the previous round keys.
            //i == Nk
            for (; i < Nb * (Nr + 1); ++i)
            {
                {
                    tempa[0] = RoundKey[(i - 1) * 4 + 0];
                    tempa[1] = RoundKey[(i - 1) * 4 + 1];
                    tempa[2] = RoundKey[(i - 1) * 4 + 2];
                    tempa[3] = RoundKey[(i - 1) * 4 + 3];
                }

                if (i % Nk == 0)
                {
                    // This function shifts the 4 uints in a word to the left once.
                    // [a0,a1,a2,a3] becomes [a1,a2,a3,a0]

                    // Function RotWord()
                    {
                        k = tempa[0];
                        tempa[0] = tempa[1];
                        tempa[1] = tempa[2];
                        tempa[2] = tempa[3];
                        tempa[3] = k;
                    }

                    // SubWord() is a function that takes a four-uint input word and 
                    // applies the S-box to each of the four uints to produce an output word.

                    // Function Subword()
                    {
                        tempa[0] = getSBoxValue(tempa[0]);
                        tempa[1] = getSBoxValue(tempa[1]);
                        tempa[2] = getSBoxValue(tempa[2]);
                        tempa[3] = getSBoxValue(tempa[3]);
                    }

                    tempa[0] = Convert.ToByte(tempa[0] ^ Rcon[i / Nk]);
                }
                if ((AES256 == 1))
                    if (i % Nk == 4)
                    {
                        // Function Subword()
                        {
                            tempa[0] = getSBoxValue(tempa[0]);
                            tempa[1] = getSBoxValue(tempa[1]);
                            tempa[2] = getSBoxValue(tempa[2]);
                            tempa[3] = getSBoxValue(tempa[3]);
                        }
                    }
                {
                    RoundKey[i * 4 + 0] = Convert.ToByte(RoundKey[(i - Nk) * 4 + 0] ^ tempa[0]);
                    RoundKey[i * 4 + 1] = Convert.ToByte(RoundKey[(i - Nk) * 4 + 1] ^ tempa[1]);
                    RoundKey[i * 4 + 2] = Convert.ToByte(RoundKey[(i - Nk) * 4 + 2] ^ tempa[2]);
                    RoundKey[i * 4 + 3] = Convert.ToByte(RoundKey[(i - Nk) * 4 + 3] ^ tempa[3]);
                }
            }
        }
        string hlspass;
        string mttmake;
        string setting;
        string modee;
        string portt;
        int buadd;
        string cmdch;
        string asspas;
        string bytetype;
       
        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void Form1_Load(object sender, EventArgs e)
        {
            Int32 rr = 25;
            for (int i = 1; i <= rr; i++)
            {
                dataGridView1.Rows.Add();
            }
            int h = 0;
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
               // id = i + 1;
              //  string idd = id.ToString();
                dataGridView1.Rows[i].Cells[0].Value = "Bit"+h;
                dataGridView1.Rows[i].Cells[1].Value = "0";
                h++;
               /// dataGridView1.Rows[i].Cells[2].Value = idd;

            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
                // id = i + 1;
                //  string idd = id.ToString();
                dataGridView1.Rows[i].Cells[2].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[3].Value = "0";
                /// dataGridView1.Rows[i].Cells[2].Value = idd;
                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
                // id = i + 1;
                //  string idd = id.ToString();
                dataGridView1.Rows[i].Cells[4].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[5].Value = "0";
                /// dataGridView1.Rows[i].Cells[2].Value = idd;
                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
                // id = i + 1;
                //  string idd = id.ToString();
                dataGridView1.Rows[i].Cells[6].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[7].Value = "0";
                /// dataGridView1.Rows[i].Cells[2].Value = idd;
                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count-2; i++)
            {
                // id = i + 1;
                //  string idd = id.ToString();
                dataGridView1.Rows[i].Cells[8].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[9].Value = "0";
                /// dataGridView1.Rows[i].Cells[2].Value = idd;
                h++;
            }
            byte[] byteArray = null;
            System.Text.StringBuilder hexNumbers = new System.Text.StringBuilder();
            byteArray = null;
            hexNumbers = new System.Text.StringBuilder();
            byteArray = System.Text.ASCIIEncoding.ASCII.GetBytes(encykey);
            for (int i = 0; i <= byteArray.Length - 1; i++)
            {
                hexNumbers.Append(byteArray[i].ToString("x"));

            }

            hexek = hexNumbers.ToString();
        }


        string hexek = "";
        string encykey = "";
        private void dataGridView1_CellContentDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            string vl = dataGridView1.CurrentCell.Value.ToString();
            int r = Convert.ToInt32(dataGridView1.CurrentRow.Index.ToString());
            int c = Convert.ToInt32(dataGridView1.CurrentCell.ColumnIndex.ToString());
            if (vl == "0")
            {
                dataGridView1.Rows[r].Cells[c].Value= "1";
            }
            if (vl == "1")
            {
                dataGridView1.Rows[r].Cells[c].Value = "0";
            }
        }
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
        string soadd1;
        string cliadd1;
        string check;
        string bytee;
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
            //   string h = "FF";
            //   byte lpr11 = Convert.ToByte(h.Substring(0, 2), 16);
            if (check == "no")
            {
                if (bytee == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);

                    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytee == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 2;
                    desadd = 1;
                    gncmd = new byte[10] { 0x7E, 0xA0, 0x08, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytee == "4byte")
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

                //    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x93, 0x00, 0x00, 0x7E };
                // check = "no";
            }
            if (check == "low")
            {
                if (bytee == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);

                    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytee == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 2;
                    desadd = 1;
                    gncmd = new byte[10] { 0x7E, 0xA0, 0x08, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytee == "4byte")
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

                //  gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x41, 0x93, 0x00, 0x00, 0x7E };
                //    check = "low";
            }
            if (check == "high")
            {
                if (bytee == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);

                    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytee == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 2;
                    desadd = 1;
                    gncmd = new byte[10] { 0x7E, 0xA0, 0x08, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytee == "4byte")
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

                //  gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x41, 0x93, 0x00, 0x00, 0x7E };
                //  check = "high";
            }

            cmdch = check;
            bytetype = bytee;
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
            byte[] rccmd = new byte[0];
            Int32 payload = 0;
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);


            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            //Array.Copy(gncmd, comBuffer, gncmd.Length);
            //StrInTextBox = ByteToHex(comBuffer);
            //textBox2.ForeColor = Color.Red;

            //this.Invoke(new EventHandler(DisplayText));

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
                    //Array.Resize(ref rccmd, rccmd.Length + 1);
                    //rccmd[rccmd.Length - 1] = byte.Parse(data);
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
                //   catch (TimeoutException o)
                catch (Exception o)
                {
                    //  attemp++;
                    dwnldsuccess = false;
                    //MessageBox.Show("Attemp" + attemp.ToString());
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    newline = true;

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
                    //  button2.Enabled = true;
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {


                        //  textBox2.ForeColor = Color.Blue;

                    }

                    //  richTextBox1.SelectionColor = Color.Blue;
                    //  textBox2.AppendText(Environment.NewLine);
                    //    this.Invoke(new EventHandler(DisplayText));





                    //  textBox2.ForeColor = Color.Blue;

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
                    //textBox2.ForeColor = Color.Blue;

                    //this.Invoke(new EventHandler(DisplayText));
                }
            }
        }
        // string check;
        Int64 Invcounter;
        bool notdata;
        bool incompletedata;
        string Title;
        public void CSOEM()
        {
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];
            if (check == "no")
            {
                gncmd = new byte[] { 0X7E, 0xA0, 0x2B, 0x03, 0x21, 0x10, 0xFB, 0xAF, 0xE6, 0xE6, 0x00, 0x60, 0x1D, 0xA1, 0x09, 0x06, 0x07, 0x60, 0x85, 0x74, 0x05, 0x08, 0x01, 0x01, 0xBE, 0x10, 0x04, 0x0E, 0x01, 0x00, 0x00, 0x00, 0x06, 0x5F, 0x1F, 0x04, 0x00, 0x00, 0x18, 0x1D, 0xFF, 0xFF, 0x5F, 0xAF, 0x7E };

            }
            if (check == "low")
            {
               

            }
            if (check == "high")
            {
                // string PAS = textBox1.Text;
                string passs = "TEST1234TEST1234";
                byte PASS1 = Convert.ToByte(Convert.ToChar(passs.Substring(0, 1)));
                byte PASS2 = Convert.ToByte(Convert.ToChar(passs.Substring(1, 1)));
                byte PASS3 = Convert.ToByte(Convert.ToChar(passs.Substring(2, 1)));
                byte PASS4 = Convert.ToByte(Convert.ToChar(passs.Substring(3, 1)));
                byte PASS5 = Convert.ToByte(Convert.ToChar(passs.Substring(4, 1)));
                byte PASS6 = Convert.ToByte(Convert.ToChar(passs.Substring(5, 1)));
                byte PASS7 = Convert.ToByte(Convert.ToChar(passs.Substring(6, 1)));
                byte PASS8 = Convert.ToByte(Convert.ToChar(passs.Substring(7, 1)));
                byte PASS9 = Convert.ToByte(Convert.ToChar(passs.Substring(8, 1)));
                byte PASS10 = Convert.ToByte(Convert.ToChar(passs.Substring(9, 1)));
                byte PASS11 = Convert.ToByte(Convert.ToChar(passs.Substring(10, 1)));
                byte PASS12 = Convert.ToByte(Convert.ToChar(passs.Substring(11, 1)));
                byte PASS13 = Convert.ToByte(Convert.ToChar(passs.Substring(12, 1)));
                byte PASS14 = Convert.ToByte(Convert.ToChar(passs.Substring(13, 1)));
                byte PASS15 = Convert.ToByte(Convert.ToChar(passs.Substring(14, 1)));
                byte PASS16 = Convert.ToByte(Convert.ToChar(passs.Substring(15, 1)));

              

                string hexValue = Invcounter.ToString("X");
                if (hexValue.Length < 8)
                {
                    int ln = 8 - hexValue.Length;
                    for (int y = 0; y < ln; y++)
                    {
                        hexValue = "0" + hexValue;
                    }
                }
                Invcounter++;
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

                //   gncmd = new byte[82] { 126, 160, 080, 003, 065, 016, 254, 080 ,230, 230 ,000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166 ,010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133 ,116 ,005, 008, 002, 001, 172, 010, 128, 008, PASS1,PASS2, PASS3,PASS4 ,PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                if (bytee == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    // b2 = 097;
                    // gncmd = new byte[90] { 126, 160, 088, b1, b2, 016, 000, 000, 230, 230, 000, 096, 074, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126 };
                    gncmd = new byte[80] { 126, 160, 107, b1, 097, 016, 000, 000, 230, 230, 000, 096, 093, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16, 190, 035, 004, 033, 033, 031, 0x30, in1, in2, in3, in4 };

                    Int64 intValue = 1;
                 

                    string K = hexek;
                    
                    string IV = "52454E3030303030" + hexValue;//REN000
                 
                    string AAD = "30"+hexek;

                    string PT = "01000000065F1F040040B81FFFFF";

                    byte[] key1 = new byte[0];
                    byte[] nonce = new byte[0];
                    byte[] aad = new byte[0];
                    byte[] ciphertext = new byte[0];
                    byte[] tag = new byte[0];
                    key1 = HexStringToByteArray(K);

                    nonce = HexStringToByteArray(IV);
                    aad = HexStringToByteArray(AAD);

                    ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
                    string ctResult = ByteArrayToHexString(ciphertext);
                    ctResult = ctResult.Substring(0, PT.Length);
                    string tResult = ByteArrayToHexString(tag);

                    for (int r = 0; r < ctResult.Length; )
                    {
                        byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                        Array.Resize(ref gncmd, gncmd.Length + 1);
                        gncmd[gncmd.Length - 1] = PASS111;
                        r = r + 2;
                        ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                    }
                    for (int r = 0; r < tResult.Length - 8; )
                    {
                        byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                        Array.Resize(ref gncmd, gncmd.Length + 1);
                        gncmd[gncmd.Length - 1] = PASS111;
                        r = r + 2;
                        ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                    }
                    ///***smart meter****////
                    byte[] gncm = new byte[] { 000, 000, 126 };
                    // byte [] gncmdd = new byte[] { 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126 };
                    for (int rr = 0; rr < gncm.Length; rr++)
                    {
                        Array.Resize(ref gncmd, gncmd.Length + 1);
                        gncmd[gncmd.Length - 1] = gncm[rr];
                    }

                }
                if (bytee == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    //  gncmd = new byte[83] { 126, 160, 081, b1, b11, b2, 016, 254, 080, 230, 230, 000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, 008, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                    gncmd = new byte[91] { 126, 160, 081, b1, b11, b2, 016, 254, 080, 230, 230, 000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, 008, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                    //  gncmd = new byte[10] { 0x7E, 0xA0, 0x07, b1, b11, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytee == "4byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                    byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                    byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 4;
                    desadd = 1;

                    gncmd = new byte[93] { 126, 160, 083, b1, b11, b2, b21, b211, 016, 254, 080, 230, 230, 000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, 008, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                    //   gncmd = new byte[85] { 126, 160, 083, b1, b11, b2, b21, b211, 016, 254, 080, 230, 230, 000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, 008, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };
                    //  gncmd = new byte[12] { 0x7E, 0xA0, 0x09, b1, b11, b2, b21, b211, 0x93, 0x00, 0x00, 0x7E };
                }

            }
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
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            newline = true;
            StrInTextBox = "Sending I - COSEMOpenRequest...";
            //  textBox2.AppendText(Environment.NewLine);
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {

                //    textBox2.ForeColor = Color.Red;

            }

            //  this.Invoke(new EventHandler(DisplayText));

            // textBox2.AppendText(Environment.NewLine);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
           
            while (true)
            {
                try
                {
                    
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
                   
                        rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                        rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                        rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                        realdata = true;


                    }
                    if (realdata == true && rcvArray.Length == payload + 1)
                    //  if (rcvArray.Length == payload + 13)
                    {
                        if (check == "high")
                        {
                            Title = rcvArray[39] + rcvArray[40] + rcvArray[41] + rcvArray[42] + rcvArray[43] + rcvArray[44] + rcvArray[45] + rcvArray[46];
                        }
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
                    //    this.Invoke(new EventHandler(DisplayText));
                    StrInTextBox = "......NOT OK";
                    //     this.Invoke(new EventHandler(DisplayText));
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
                //if (dwnldsuccess == true)
                //{
                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                string a = bytesa[6].ToString();
                string b = bytesa[7].ToString();

                string c = bytesa[bytesa.Length - 3].ToString();
                string d = bytesa[bytesa.Length - 2].ToString();
                string chlastdata = "";
                string enformat = "";
                string hexValue = "";
                if (a == Int32.Parse(rcvArray1[6], System.Globalization.NumberStyles.HexNumber).ToString() && b == Int32.Parse(rcvArray1[7], System.Globalization.NumberStyles.HexNumber).ToString() && c == Int32.Parse(rcvArray1[rcvArray1.Length - 3], System.Globalization.NumberStyles.HexNumber).ToString() && d == Int32.Parse(rcvArray1[rcvArray1.Length - 2], System.Globalization.NumberStyles.HexNumber).ToString())
                {
                   
                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    // button2.Enabled = true;
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    //  textBox2.AppendText(Environment.NewLine);
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {

                      

                    }

                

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
                    //    textBox2.ForeColor = Color.Blue;

                    //    this.Invoke(new EventHandler(DisplayText));
                    if (dwnldsuccess == true && check == "high")
                    {
                        //bytesa
                        UInt16 i;

                        string passs = hlspass;
                        byte PASS1 = Convert.ToByte(Convert.ToChar(passs.Substring(0, 1)));
                        byte PASS2 = Convert.ToByte(Convert.ToChar(passs.Substring(1, 1)));
                        byte PASS3 = Convert.ToByte(Convert.ToChar(passs.Substring(2, 1)));
                        byte PASS4 = Convert.ToByte(Convert.ToChar(passs.Substring(3, 1)));
                        byte PASS5 = Convert.ToByte(Convert.ToChar(passs.Substring(4, 1)));
                        byte PASS6 = Convert.ToByte(Convert.ToChar(passs.Substring(5, 1)));
                        byte PASS7 = Convert.ToByte(Convert.ToChar(passs.Substring(6, 1)));
                        byte PASS8 = Convert.ToByte(Convert.ToChar(passs.Substring(7, 1)));
                        byte PASS9 = Convert.ToByte(Convert.ToChar(passs.Substring(8, 1)));
                        byte PASS10 = Convert.ToByte(Convert.ToChar(passs.Substring(9, 1)));
                        byte PASS11 = Convert.ToByte(Convert.ToChar(passs.Substring(10, 1)));
                        byte PASS12 = Convert.ToByte(Convert.ToChar(passs.Substring(11, 1)));
                        byte PASS13 = Convert.ToByte(Convert.ToChar(passs.Substring(12, 1)));
                        byte PASS14 = Convert.ToByte(Convert.ToChar(passs.Substring(13, 1)));
                        byte PASS15 = Convert.ToByte(Convert.ToChar(passs.Substring(14, 1)));
                        byte PASS16 = Convert.ToByte(Convert.ToChar(passs.Substring(15, 1)));
                        byte[] key = new byte[16] { PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16 };
                        //  byte[] key = new byte[16] { 0x41, 0x65, 0x77, 0x5F, 0x4D, 0x31, 0x31, 0x5F, 0x44, 0x4C, 0x4D, 0x53, 0x32, 0x30, 0x31, 0x37 };
                        byte[] outt = new byte[16] { 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00 };




                        byte[] inn = new byte[0];// { 0x52, 0x45, 0x4E, 0x45, 0x53, 0x41, 0x53, 0x5F, 0x50, 0x36, 0x77, 0x52, 0x4A, 0x32, 0x31, 0x46 };
                        byte[] buffer = new byte[16];
                        if (comBuffer1[2] == "77")
                        {
                            for (int r = 65; r < comBuffer1.Length - 2; r++)
                            {
                                Array.Resize(ref inn, inn.Length + 1);
                                inn[inn.Length - 1] = bytesa[r];
                            }
                        }
                        else if (comBuffer1[2] == "64")
                        {
                            for (int r = 65; r < comBuffer1.Length - 2; r++)
                            {
                                Array.Resize(ref inn, inn.Length + 1);
                                inn[inn.Length - 1] = bytesa[r];
                            }
                        }
                        AES_ECB_encrypt(inn, key, buffer, 16);
                        string da = "";
                        for (int ii = 0; ii < buffer.Length; ii++)
                        {
                            if (buffer[ii].ToString("X").Length == 1)
                            {
                                string vl = "0" + buffer[ii].ToString("X");
                                da = da + vl;
                            }
                            else
                            {
                                da = da + buffer[ii].ToString("X");
                            }
                        }
                        desrpyt(key, buffer, da);

                    }
                }
            }

        }


        public void desrpyt(byte[] innn, byte[] bb, string dd)
        {
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            // byte[] bufferr = new byte[16];
            //Array.Copy(bb,bufferr,16);
           
            string hexValue = Invcounter.ToString("X");
            if (hexValue.Length < 8)
            {
                int ln = 8 - hexValue.Length;
                for (int y = 0; y < ln; y++)
                {
                    hexValue = "0" + hexValue;
                }
            }
            Invcounter++;
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
            byte[] gncmd = new byte[18] { 126, 160, 062, 003, 097, 050, 141, 235, 230, 230, 000, 203, 48, 48, in1, in2, in3, in4 };
            // byte[] gncmd = new byte[45] { 126, 160, 043, 003, 097, 050, 141, 235, 230, 230, 000, 195, 001, 193, 000, 015, 000, 000, 040, 000, 000, 255, 001, 001, 009, 016, bb[0], bb[1], bb[2], bb[3], bb[4], bb[5], bb[6], bb[7], bb[8], bb[9], bb[10], bb[11], bb[12], bb[13], bb[14], bb[15], 002, 036, 126 };
            Int64 intValue = 1;

            string K = hexek;

            string IV = "52454E3030303030" + hexValue;//REN000

            string AAD = "30" + hexek;
           

            string PT = "C301C1000F0000280000FF01010910" + dd;

            byte[] key1 = new byte[0];
            byte[] nonce = new byte[0];
            byte[] aad = new byte[0];
            byte[] ciphertext = new byte[0];
            byte[] tag = new byte[0];
            key1 = HexStringToByteArray(K);

            nonce = HexStringToByteArray(IV);
            aad = HexStringToByteArray(AAD);

            ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
            string ctResult = ByteArrayToHexString(ciphertext);
            ctResult = ctResult.Substring(0, PT.Length);
            string tResult = ByteArrayToHexString(tag);

            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;
                ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;
                ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            }
            ///***smart meter****////
            byte[] gncm = new byte[] { 000, 000, 126 };
            // byte [] gncmdd = new byte[] { 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126 };
            for (int rr = 0; rr < gncm.Length; rr++)
            {
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = gncm[rr];
            }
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
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            newline = true;
            StrInTextBox = "Sending I - COSEMOpenRequest...";
            //  textBox2.AppendText(Environment.NewLine);
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {

                //      textBox2.ForeColor = Color.Red;

            }

      
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
           
            while (true)
            {
                try
                {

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
                    //   this.Invoke(new EventHandler(DisplayText));
                    StrInTextBox = "......NOT OK";
                    //    this.Invoke(new EventHandler(DisplayText));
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
                    //   button2.Enabled = true;
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    //  textBox2.AppendText(Environment.NewLine);
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {

                        //textBox2.ForeColor = Color.Blue;

                    }

                    //   this.Invoke(new EventHandler(DisplayText));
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
                    //  textBox2.ForeColor = Color.Blue;

                    //    this.Invoke(new EventHandler(DisplayText));
                    for (int r = 18; r < bytesa.Length; r++)
                    {
                        Array.Resize(ref gncmd, gncmd.Length + 1);
                        gncmd[gncmd.Length - 1] = bytesa[r];
                    }
                    AES_ECB_decrypt(gncmd, innn, buffer, 16);
                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        string clidd;
        public void Invocationcounter()
        {
            check = "no";
            if (check == "low")
            {
                clidd = "32";
                bytee = "1byte";
            }
            else if (check == "no")
            {
                clidd = "16";
                bytee = "1byte";
            }
            else if (check == "high")
            {
                clidd = "48";
                bytee = "1byte";
            }
            UInt64 chh = 01;
            string lid = "1";
            string pid = "17";
            UInt32 soadd = Convert.ToUInt32(lid);
            // SupportedParaInBin = Convert.ToString(Convert.ToInt32(hh1, 16), 2);
            UInt32 doubbled = soadd << 1;
            chh = doubbled ^ chh;
            soadd1 = chh.ToString("X");
            if (soadd1.Length == 1)
            {
                soadd1 = "0" + soadd1;
            }
            chh = 01;
            UInt32 cliadd = Convert.ToUInt32(clidd);
            // UInt32 cliadd = Convert.ToUInt32(textBox4.Text);
            UInt32 doubbled1 = cliadd << 1;
            chh = doubbled1 ^ chh;
            cliadd1 = chh.ToString("X");
            SNRM();
            CSOEM();
            int bytes1 = 0;
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];
            string[] rcvArray1 = new string[0];
            byte[] rccmd = new byte[0];
            //  if (progressBar1.Value >= 90)
            //      progressBar1.Value = 10;
            //   progressBar1.Value = progressBar1.Value + 10;
            Int32 payload = 0;
            gncmd = new byte[] { 0x7E, 0xA0, 0x19, 0x03, 0x21, 0x32, 0x5F, 0xDE, 0xE6, 0xE6, 0x00, 0xC0, 0x01, 0xC1, 0x00, 0x01, 0x00, 0x00, 0x2B, 0x01, 0x03, 0xFF, 0x02, 0x00, 0x0B, 0xB6, 0x7E };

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

            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);
            newline = true;
            StrInTextBox = "Sending DISC...";
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

            newline = true;

            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            // StrInTextBox = ByteToHex(comBuffer);
          
            // richTextBox1.SelectionColor = Color.Blue;
            // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

            serialPort1.ReadTimeout = 10000;
            while (true)
            {
                try
                {

                    serialPort1.ReadTimeout = 8000;

                    int portdata = serialPort1.ReadByte();
                    string data = int.Parse(portdata.ToString()).ToString("X");
                    if (data.Length == 1)
                        data = "0" + data;
                    if (chckdata == "" && data == "7E")
                    {

                        Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                        rcvArray1[rcvArray1.Length - 1] = data;
                        chckdata = chckdata + data;
                    }
                    else if (chckdata != "" && chckdata.Substring(0, 2) == "7E")
                    {
                        Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                        rcvArray1[rcvArray1.Length - 1] = data;
                        chckdata = chckdata + data;
                    }
                    if (realdata && rcvArray.Length == 3 && data == "FF")
                    {
                        rcvArray = new string[0];
                        chckdata = "";
                        realdata = false;
                    }

                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }
                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {


                        string pay = chckdata.Substring(2, 4);

                        Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));
                        string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay.Substring(2, 2), 16), 2);
                        if (SupportedParaInBin.Length < 8)
                        {
                            int zr = 8 - SupportedParaInBin.Length;
                            for (int r = 0; r < zr; r++)
                            {
                                SupportedParaInBin = "0" + SupportedParaInBin;
                            }
                        }
                        string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);

                        string g1 = SupportedParaInBin1.Remove(0, 5);
                        string allst = g1 + SupportedParaInBin;
                        string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);

                        Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));
                        //   Int32 d = ftday1 << 8;
                        payload = ftday1;

                        Array.Resize(ref rcvArray, rcvArray.Length + 3);


                        rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                        rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                        rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                        realdata = true;

                    }
                    if (realdata == true && rcvArray.Length == payload + 1)
                    {

                        dwnldsuccess = true;

                        break;
                    }


                }
                catch (TimeoutException o)
                {
                    // File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                    notdata = false;
                    attemp++;
                    dwnldsuccess = false;
                    //MessageBox.Show("Attemp" + attemp.ToString());
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    newline = true;
                    StrInTextBox = "Received UA frame  - ..";
                    //  richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    // this.Invoke(new EventHandler(DisplayText));
                    StrInTextBox = "......NOT OK";
                    //  richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    incompletedata = true;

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

                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                hcs_cal(bytesa, cm);
                fcs_cal(bytesa, cm);
                string a = bytesa[6].ToString();
                string b = bytesa[7].ToString();

                string c = bytesa[bytesa.Length - 3].ToString();
                string d = bytesa[bytesa.Length - 2].ToString();

                if (a == Int32.Parse(rcvArray1[6], System.Globalization.NumberStyles.HexNumber).ToString() && b == Int32.Parse(rcvArray1[7], System.Globalization.NumberStyles.HexNumber).ToString() && c == Int32.Parse(rcvArray1[rcvArray1.Length - 3], System.Globalization.NumberStyles.HexNumber).ToString() && d == Int32.Parse(rcvArray1[rcvArray1.Length - 2], System.Globalization.NumberStyles.HexNumber).ToString())
                {

                    string daat = rcvArray1[16] + rcvArray1[17] + rcvArray1[18] + rcvArray1[19];
                    UInt32 num = uint.Parse(daat, System.Globalization.NumberStyles.AllowHexSpecifier);
                    Invcounter = num;
                    // progressBar1.Value = 100;
                }
                else
                {

                }
                //  }

            }
            disconnt();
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
            // if (radioButton1.Checked == true)
            if (check == "no")
            {
                if (bytee == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x53, 0x00, 0x00, 0x7E };
                    // gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x93, 0x00, 0x00, 0x7E };
                }
                if (bytee == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 2;
                    desadd = 1;
                    gncmd = new byte[10] { 0x7E, 0xA0, 0x07, b1, b11, b2, 0x53, 0x00, 0x00, 0x7E };

                }
                if (bytee == "4byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                    byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                    byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 4;
                    desadd = 1;
                    gncmd = new byte[12] { 0x7E, 0xA0, 0x07, b1, b11, b2, b21, b211, 0x53, 0x00, 0x00, 0x7E };

                }

                //    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x93, 0x00, 0x00, 0x7E };
                check = "no";
            }
            //  if (radioButton2.Checked == true)
            if (check == "low")
            {
                if (bytee == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x53, 0x00, 0x00, 0x7E };

                }
                if (bytee == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 2;
                    desadd = 1;
                    gncmd = new byte[10] { 0x7E, 0xA0, 0x07, b1, b11, b2, 0x53, 0x00, 0x00, 0x7E };

                }
                if (bytee == "4byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                    byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                    byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 4;
                    desadd = 1;
                    gncmd = new byte[12] { 0x7E, 0xA0, 0x07, b1, b11, b2, b21, b211, 0x53, 0x00, 0x00, 0x7E };

                }

                //  gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x41, 0x93, 0x00, 0x00, 0x7E };
                check = "low";
            }
            //   if (radioButton3.Checked == true)
            if (check == "high")
            {
                if (bytee == "1byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    gncmd = new byte[9] { 0x7E, 0xA0, 0x07, b1, b2, 0x53, 0x00, 0x00, 0x7E };
                }
                if (bytee == "2byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 2;
                    desadd = 1;
                    gncmd = new byte[10] { 0x7E, 0xA0, 0x07, b1, b11, b2, 0x53, 0x00, 0x00, 0x7E };

                }
                if (bytee == "4byte")
                {
                    byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                    byte b11 = Convert.ToByte(soadd1.Substring(2, 2), 16);
                    byte b2 = Convert.ToByte(soadd1.Substring(4, 2), 16);
                    byte b21 = Convert.ToByte(soadd1.Substring(6, 2), 16);
                    byte b211 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                    soradd = 4;
                    desadd = 1;
                    gncmd = new byte[12] { 0x7E, 0xA0, 0x07, b1, b11, b2, b21, b211, 0x53, 0x00, 0x00, 0x7E };

                }

                //  gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x41, 0x93, 0x00, 0x00, 0x7E };
                check = "high";
            }

            // gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x53, 0x03, 0xC7, 0x7E };
            ////   gncmd = new byte[9] { 0x7E, 0xA0, 0x07, 0x03, 0x21, 0x53, 0x00, 0x00, 0x7E };
            //   byte[] gncmd = new byte[10] { 0x41, 0x45, 0x57, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00,0x1C };
            //byte[] cmd = new byte[13] { 0x42, 0x53, 0x53, 0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0xF8, 0xFF, 0xFF, 0xFF, 0x00 };
            string[] rcvArray = new string[0];

            int payload = 0;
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
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            //Thread.Sleep(1000);
            serialPort1.Write(gncmd, 0, gncmd.Length);
            newline = true;
            StrInTextBox = "Sending DISC...";
            if (StrInTextBox == "Sending DISC...")
            {

                //  textBox2.ForeColor = Color.Red;
            }

            //  textBox2.AppendText(Environment.NewLine);
            //  this.Invoke(new EventHandler(DisplayText));

            // textBox2.AppendText(Environment.NewLine);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            // serialPort1.Read(comBuffer, 0, bytes);
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            //  StrInTextBox = ByteToHex(comBuffer);
            //  textBox1.ForeColor = Color.Red;
            //    this.Invoke(new EventHandler(DisplayText));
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
                    //StrInTextBox = "Received UA frame  - ..";
                    //this.Invoke(new EventHandler(DisplayText));
                    //StrInTextBox = "......NOT OK";
                    //this.Invoke(new EventHandler(DisplayText));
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
                    // button2.Enabled = true;
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {

                        // textBox2.ForeColor = Color.Red;
                    }
                    //  textBox2.AppendText(Environment.NewLine);
                    //   richTextBox1.SelectionColor = Color.Red;
                    //  this.Invoke(new EventHandler(DisplayText));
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
                    // textBox1.ForeColor = Color.Red;
                    //  richTextBox1.SelectionColor = Color.Blue;
                    // this.Invoke(new EventHandler(DisplayText));
                }
            }
        }
        private void button1_Click(object sender, EventArgs e)
        {
            serialPort1.Close();
            check = "no";
            serialPort1.PortName = portt;
            serialPort1.BaudRate = buadd;
            Invocationcounter();
            check = "high";
                SNRM();
                CSOEM();
                //   Thread.Sleep(4000);
                byte[] gncmd = new byte[0];
                Int32 at = 2;
                string clid = "1";
                string gg = at.ToString();
                //   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
              byte  atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
                string ss = int.Parse(clid).ToString("X");
                byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));
                // Int32 at = 2;
                string val = "0.0.94.91.26.255";
                int ind = val.IndexOf(".");

                string s = int.Parse(val.Substring(0, ind)).ToString("X");
                byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

                val = val.Remove(0, ind + 1);
                int ind1 = val.IndexOf(".");
                string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
                byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

                val = val.Remove(0, ind1 + 1);
                int ind2 = val.IndexOf(".");
                string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
                byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

                val = val.Remove(0, ind2 + 1);
                int ind3 = val.IndexOf(".");
                string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
                byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

                val = val.Remove(0, ind3 + 1);
                int ind4 = val.IndexOf(".");
                string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
                byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

                val = val.Remove(0, ind4 + 1);
                string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
                byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
                //    7E A0 1C 03 61 54 6E F6 E6 E6 00 C1 01 81 00 01 01 00 00 08 00 FF 02 00 12 03 84 1F 04 7E 
                // Invcounter = 9;

              string  hexValue = Invcounter.ToString("X");
                if (hexValue.Length < 8)
                {
                    int ln = 8 - hexValue.Length;
                    for (int y = 0; y < ln; y++)
                    {
                        hexValue = "0" + hexValue;
                    }
                }
                Invcounter++;

                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
                gncmd = new byte[] { 0x7E, 0xA0, 0x1C, 0x03, 0x61, 0x54, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC9, 0x00, 0x30, in1, in2, in3, in4 };
                


                string K = hexek;
              
                string IV = "52454E3030303030" + hexValue;//REN000
        
                string AAD = "30"+hexek;

                string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
                if (obs.ToString("X").Length == 1)
                {
                    ob = "0" + obs.ToString("X");
                }
                else
                {
                    ob = obs.ToString("X");
                }
                if (obs1.ToString("X").Length == 1)
                {
                    ob1 = "0" + obs1.ToString("X");
                }
                else
                {
                    ob1 = obs1.ToString("X");
                }
                if (obs2.ToString("X").Length == 1)
                {
                    ob2 = "0" + obs2.ToString("X");
                }
                else
                {
                    ob2 = obs2.ToString("X");
                }
                if (obs3.ToString("X").Length == 1)
                {
                    ob3 = "0" + obs3.ToString("X");
                }
                else
                {
                    ob3 = obs3.ToString("X");
                }
                if (obs4.ToString("X").Length == 1)
                {
                    ob4 = "0" + obs4.ToString("X");
                }
                else
                {
                    ob4 = obs4.ToString("X");
                }
                if (obs5.ToString("X").Length == 1)
                {
                    ob5 = "0" + obs5.ToString("X");
                }
                else
                {
                    ob5 = obs5.ToString("X");
                }
                if (atbyte.ToString("X").Length == 1)
                {
                    attt = "0" + atbyte.ToString("X");
                }
                else
                {
                    attt = atbyte.ToString("X");
                }
            int uu=0;
            int c=1;
            string vi = "";
            while (uu < 26)
            {
                vi = vi+dataGridView1.Rows[uu].Cells[c].Value.ToString();
                if (uu == 25)
                {
                    uu = 0;
                    c = c + 2;
                }
                else
                {
                    uu++;
                }
                if (vi.Length == 128)
                {
                    break;
                }
               
            }
            string strHex = "";
            for (int i = 0; i < vi.Length; i = i + 8)
            {
                string hh = vi.Substring(i, 8);
                string vk = Convert.ToInt32(hh, 2).ToString("X");
                if (vk.Length == 1)
                {
                    vk = "0" + vk;
                }
                strHex = strHex + vk;
               
            }
               
            string hexVa = strHex;
                string PT = "C101C10001" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "00048180"+hexVa;


                byte[] key1 = new byte[0];
                byte[] nonce = new byte[0];
                byte[] aad = new byte[0];
                byte[] ciphertext = new byte[0];
                byte[] tag = new byte[0];
                key1 = HexStringToByteArray(K);

                nonce = HexStringToByteArray(IV);
                aad = HexStringToByteArray(AAD);

                ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
                string ctResult = ByteArrayToHexString(ciphertext);
                ctResult = ctResult.Substring(0, PT.Length);
                string tResult = ByteArrayToHexString(tag);
                for (int r = 0; r < ctResult.Length; )
                {
                    byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;
                    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                }
                for (int r = 0; r < tResult.Length - 8; )
                {
                    byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;
                    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                }
                ///***smart meter****////
                byte[] gncm = new byte[] { 000, 000, 126 };
                // byte [] gncmdd = new byte[] { 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126 };
                for (int rr = 0; rr < gncm.Length; rr++)
                {
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = gncm[rr];
                }
                gncmd[2] = Convert.ToByte(gncmd.Length - 2);
                gncmd[12] = Convert.ToByte(gncmd.Length - 16);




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
                string chckdata = "";
                bool realdata = false;
                Int32 payload=0;
                bool dwnldsuccess = false;
                byte[] rccmd = new byte[0];
                serialPort1.Write(gncmd, 0, gncmd.Length);
                serialPort1.ReadTimeout = 2000;
                while (true)
                {
                    try
                    {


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


                        if (realdata)
                        {
                            Array.Resize(ref rcvArray, rcvArray.Length + 1);
                            rcvArray[rcvArray.Length - 1] = data;
                        }
                        else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                        {
                            //  string pay = chckdata.Substring(2, 4);
                            string pay = chckdata.Substring(2, 4);
                            payload = (Int32.Parse(pay.Substring(1, 3), NumberStyles.HexNumber));
                        
                            Array.Resize(ref rcvArray, rcvArray.Length + 3);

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

                        MessageBox.Show("ERROR");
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

                        disconnt();
                        serialPort1.Close();
                        read();
                        MessageBox.Show("Setting Completed");


                    }
                }
                serialPort1.Close();

          
        }
        public void read()
        {
            serialPort1.PortName = portt;
            serialPort1.BaudRate = buadd;
            Invocationcounter();
            check = "high";
            SNRM();
            CSOEM();
            //   Thread.Sleep(4000);
            byte[] gncmd = new byte[0];
            Int32 at = 2;
            string clid = "1";
            string gg = at.ToString();
            //   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
            byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
            string ss = int.Parse(clid).ToString("X");
            byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));
            // Int32 at = 2;
            string val = "0.0.94.91.26.255";
            int ind = val.IndexOf(".");

            string s = int.Parse(val.Substring(0, ind)).ToString("X");
            byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

            val = val.Remove(0, ind + 1);
            int ind1 = val.IndexOf(".");
            string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
            byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

            val = val.Remove(0, ind1 + 1);
            int ind2 = val.IndexOf(".");
            string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
            byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

            val = val.Remove(0, ind2 + 1);
            int ind3 = val.IndexOf(".");
            string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
            byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

            val = val.Remove(0, ind3 + 1);
            int ind4 = val.IndexOf(".");
            string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
            byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

            val = val.Remove(0, ind4 + 1);
            string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
            byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
            //    7E A0 1C 03 61 54 6E F6 E6 E6 00 C1 01 81 00 01 01 00 00 08 00 FF 02 00 12 03 84 1F 04 7E 
            // Invcounter = 19;

            string hexValue = Invcounter.ToString("X");
            if (hexValue.Length < 8)
            {
                int ln = 8 - hexValue.Length;
                for (int y = 0; y < ln; y++)
                {
                    hexValue = "0" + hexValue;
                }
            }
            Invcounter++;

            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
            gncmd = new byte[] { 0x7E, 0xA0, 0x1C, 0x03, 0x61, 0x54, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC8, 0x00, 0x30, in1, in2, in3, in4 };
           

            string K = hexek;

            string IV = "52454E3030303030" + hexValue;//REN000

            string AAD = "30" + hexek;

            string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
            if (obs.ToString("X").Length == 1)
            {
                ob = "0" + obs.ToString("X");
            }
            else
            {
                ob = obs.ToString("X");
            }
            if (obs1.ToString("X").Length == 1)
            {
                ob1 = "0" + obs1.ToString("X");
            }
            else
            {
                ob1 = obs1.ToString("X");
            }
            if (obs2.ToString("X").Length == 1)
            {
                ob2 = "0" + obs2.ToString("X");
            }
            else
            {
                ob2 = obs2.ToString("X");
            }
            if (obs3.ToString("X").Length == 1)
            {
                ob3 = "0" + obs3.ToString("X");
            }
            else
            {
                ob3 = obs3.ToString("X");
            }
            if (obs4.ToString("X").Length == 1)
            {
                ob4 = "0" + obs4.ToString("X");
            }
            else
            {
                ob4 = obs4.ToString("X");
            }
            if (obs5.ToString("X").Length == 1)
            {
                ob5 = "0" + obs5.ToString("X");
            }
            else
            {
                ob5 = obs5.ToString("X");
            }
            if (atbyte.ToString("X").Length == 1)
            {
                attt = "0" + atbyte.ToString("X");
            }
            else
            {
                attt = atbyte.ToString("X");
            }


            string PT = "C001C10001" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "00";

            byte[] key1 = new byte[0];
            byte[] nonce = new byte[0];
            byte[] aad = new byte[0];
            byte[] ciphertext = new byte[0];
            byte[] tag = new byte[0];
            key1 = HexStringToByteArray(K);

            nonce = HexStringToByteArray(IV);
            aad = HexStringToByteArray(AAD);

            ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
            string ctResult = ByteArrayToHexString(ciphertext);
            ctResult = ctResult.Substring(0, PT.Length);
            string tResult = ByteArrayToHexString(tag);

            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;
                ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;
                ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            }
            ///***smart meter****////
            byte[] gncm = new byte[] { 000, 000, 126 };
            // byte [] gncmdd = new byte[] { 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126 };
            for (int rr = 0; rr < gncm.Length; rr++)
            {
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = gncm[rr];
            }
            gncmd[2] = Convert.ToByte(gncmd.Length - 2);
            gncmd[12] = Convert.ToByte(gncmd.Length - 16);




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
            string chckdata = "";
            bool realdata = false;
            Int32 payload = 0;
            bool dwnldsuccess = false;
            byte[] rccmd = new byte[0];
            serialPort1.Write(gncmd, 0, gncmd.Length);
            serialPort1.ReadTimeout = 2000;
            while (true)
            {
                try
                {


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


                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }
                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {
                        //  string pay = chckdata.Substring(2, 4);
                        string pay = chckdata.Substring(2, 4);
                        payload = (Int32.Parse(pay.Substring(1, 3), NumberStyles.HexNumber));
                        ////Int32 ftday = (Int32.Parse(pay.Substring(2, 2), NumberStyles.HexNumber));

                        ////string SupportedParaInBin1 = Convert.ToString(Convert.ToInt16(pay.Substring(0, 2), 16), 2);
                        ////string g1 = SupportedParaInBin1.Remove(0, 5);
                        ////Int32 ftday1 = (Int32.Parse(g1, NumberStyles.HexNumber));
                        ////Int32 d = ftday1 << 8;
                        ////payload = ftday | d;
                        Array.Resize(ref rcvArray, rcvArray.Length + 3);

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

                    MessageBox.Show("ERROR");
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

                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                hcs_cal(bytesa, cm);
                fcs_cal(bytesa, cm);
                string a = bytesa[6].ToString();
                string b = bytesa[7].ToString();

                string c = bytesa[bytesa.Length - 3].ToString();
                string d = bytesa[bytesa.Length - 2].ToString();

                if (a == Int32.Parse(rcvArray1[6], System.Globalization.NumberStyles.HexNumber).ToString() && b == Int32.Parse(rcvArray1[7], System.Globalization.NumberStyles.HexNumber).ToString() && c == Int32.Parse(rcvArray1[rcvArray1.Length - 3], System.Globalization.NumberStyles.HexNumber).ToString() && d == Int32.Parse(rcvArray1[rcvArray1.Length - 2], System.Globalization.NumberStyles.HexNumber).ToString())
                {
                    string enformat = "";
                    hexValue = "";
                    string chlastdata = "";
                    if (rcvArray1[1] == "A0")
                    {
                        string[] rcv = new string[0];
                        Array.Resize(ref rcv, rcvArray1.Length);
                        Array.Copy(rcvArray1, rcv, rcvArray1.Length);
                        rcvArray1 = new string[0];
                        Array.Resize(ref rcvArray1, 11);
                        // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                        Array.Copy(rcv, rcvArray1, 11);
                        chlastdata = chckdata;
                        chckdata = chckdata.Remove(22, chckdata.Length - 22);
                        if (chlastdata.Substring(24, 2) == "82")
                        {
                            chlastdata = chlastdata.Remove(0, 30);

                        }
                        else if (chlastdata.Substring(24, 2) == "81")
                        {
                            chlastdata = chlastdata.Remove(0, 28);

                        }
                        else
                        {
                            chlastdata = chlastdata.Remove(0, 26);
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
                        in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                        in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                        in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                        in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
                        PT = chlastdata;
                        bool againdata = false;
                        if (againdata == false)
                        {
                            PT = chlastdata.Remove(chlastdata.Length - 6, 6);
                        }


                        K = hexek;
                        IV = Title + hexValue;///ALL

                        AAD = enformat + hexek;
                        key1 = new byte[0];
                        nonce = new byte[0];
                        aad = new byte[0];
                        ciphertext = new byte[0];
                        tag = new byte[0];
                        key1 = HexStringToByteArray(K);

                        nonce = HexStringToByteArray(IV);
                        aad = HexStringToByteArray(AAD);

                        ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
                        ctResult = ByteArrayToHexString(ciphertext);
                        ctResult = ctResult.Substring(0, PT.Length);
                        tResult = ByteArrayToHexString(tag);
                        
                        ctResult = ctResult.Remove(0, 14);
                        ctResult = ctResult.Remove(ctResult.Length - 24, 24);
                        SupportedParaInBin = "";
                        for (int r = 0; r < ctResult.Length; )
                        {
                            string PASS11 = (ctResult.Substring(r, 2));
                            string vl = Convert.ToString(Convert.ToInt32(PASS11, 16), 2);
                            if (vl.Length != 8)
                            {
                                int ln = 8 - vl.Length;
                                for (int i = 0; i < ln; i++)
                                {
                                    vl = "0" + vl;
                                }

                            }
                            SupportedParaInBin = SupportedParaInBin + vl;
                            //Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                            //rcvArray1[rcvArray1.Length - 1] = PASS11;
                            r = r + 2;
                            ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                        }
                        int h = 0;
                        for (int i = 0; i < dataGridView1.Rows.Count; i++)
                        {
                            // id = i + 1;
                            //  string idd = id.ToString();
                            dataGridView1.Rows[i].Cells[0].Value = "Bit" + h;
                            dataGridView1.Rows[i].Cells[1].Value = SupportedParaInBin.Substring(h, 1);
                            h++;
                            /// dataGridView1.Rows[i].Cells[2].Value = idd;

                        }
                        for (int i = 0; i < dataGridView1.Rows.Count; i++)
                        {
                            // id = i + 1;
                            //  string idd = id.ToString();
                            dataGridView1.Rows[i].Cells[2].Value = "Bit" + h;
                            dataGridView1.Rows[i].Cells[3].Value = SupportedParaInBin.Substring(h, 1);
                            /// dataGridView1.Rows[i].Cells[2].Value = idd;
                            h++;
                        }
                        for (int i = 0; i < dataGridView1.Rows.Count; i++)
                        {
                            // id = i + 1;
                            //  string idd = id.ToString();
                            dataGridView1.Rows[i].Cells[4].Value = "Bit" + h;
                            dataGridView1.Rows[i].Cells[5].Value = SupportedParaInBin.Substring(h, 1);
                            /// dataGridView1.Rows[i].Cells[2].Value = idd;
                            h++;
                        }
                        for (int i = 0; i < dataGridView1.Rows.Count; i++)
                        {
                            // id = i + 1;
                            //  string idd = id.ToString();
                            dataGridView1.Rows[i].Cells[6].Value = "Bit" + h;
                            dataGridView1.Rows[i].Cells[7].Value = SupportedParaInBin.Substring(h, 1);
                            /// dataGridView1.Rows[i].Cells[2].Value = idd;
                            h++;
                        }
                        for (int i = 0; i < dataGridView1.Rows.Count - 2; i++)
                        {
                            // id = i + 1;
                            //  string idd = id.ToString();
                            dataGridView1.Rows[i].Cells[8].Value = "Bit" + h;
                            dataGridView1.Rows[i].Cells[9].Value = SupportedParaInBin.Substring(h, 1);
                            /// dataGridView1.Rows[i].Cells[2].Value = idd;
                            h++;
                        }
                        chckdata = chckdata + ctResult;
                    }
                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    // button2.Enabled = true;
                    newline = true;

                  //  MessageBox.Show("Read Completed");


                    newline = true;
                    disconnt();


                }
            }
            serialPort1.Close();
        }
        public static byte[] HexStringToByteArray(string hex)
        {
            int numberChars = hex.Length;
            byte[] bytes = new byte[numberChars / 2];
            for (int i = 0; i < numberChars; i += 2)
            {
                bytes[i / 2] = Convert.ToByte(hex.Substring(i, 2), 16);
            }
            return bytes;
        }
        public static string ByteArrayToHexString(byte[] bytes)
        {
            StringBuilder hex = new StringBuilder(bytes.Length * 2);
            foreach (byte b in bytes)
            {
                hex.AppendFormat("{0:X2}", b);
            }
            return hex.ToString();
        }
        public static byte[] Encrypt(string plaintext, byte[] key, byte[] nonce, byte[] aad, out byte[] tag)
        {
            GcmBlockCipher gcm = new GcmBlockCipher(new AesEngine());
            AeadParameters parameters = new AeadParameters(new KeyParameter(key), 128, nonce, aad);
            gcm.Init(true, parameters);
            byte[] plaintextBytes = HexStringToByteArray(plaintext);
            // byte[] plaintextBytes = Encoding.UTF8.GetBytes(plaintext);
            byte[] ciphertext = new byte[gcm.GetOutputSize(plaintextBytes.Length)];
            //  byte[] ciphertext = new byte[plaintextBytes.Length];
            int len = gcm.ProcessBytes(plaintextBytes, 0, plaintextBytes.Length, ciphertext, 0);
            gcm.DoFinal(ciphertext, len);

            tag = gcm.GetMac();
            return ciphertext;
        }
        private void button2_Click(object sender, EventArgs e)
        {
            serialPort1.Close();
            serialPort1.PortName = portt;
            serialPort1.BaudRate = buadd;
            Invocationcounter();
            check = "high";
            SNRM();
            CSOEM();
            //   Thread.Sleep(4000);
            byte[] gncmd = new byte[0];
            Int32 at = 2;
            string clid = "1";
            string gg = at.ToString();
            //   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
            byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
            string ss = int.Parse(clid).ToString("X");
            byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));
            // Int32 at = 2;
            string val = "0.0.94.91.26.255";
            int ind = val.IndexOf(".");

            string s = int.Parse(val.Substring(0, ind)).ToString("X");
            byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

            val = val.Remove(0, ind + 1);
            int ind1 = val.IndexOf(".");
            string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
            byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

            val = val.Remove(0, ind1 + 1);
            int ind2 = val.IndexOf(".");
            string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
            byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

            val = val.Remove(0, ind2 + 1);
            int ind3 = val.IndexOf(".");
            string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
            byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

            val = val.Remove(0, ind3 + 1);
            int ind4 = val.IndexOf(".");
            string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
            byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

            val = val.Remove(0, ind4 + 1);
            string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
            byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
            //    7E A0 1C 03 61 54 6E F6 E6 E6 00 C1 01 81 00 01 01 00 00 08 00 FF 02 00 12 03 84 1F 04 7E 
            // Invcounter = 19;

            string hexValue = Invcounter.ToString("X");
            if (hexValue.Length < 8)
            {
                int ln = 8 - hexValue.Length;
                for (int y = 0; y < ln; y++)
                {
                    hexValue = "0" + hexValue;
                }
            }
            Invcounter++;

            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
            gncmd = new byte[] { 0x7E, 0xA0, 0x1C, 0x03, 0x61, 0x54, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC8, 0x00, 0x30, in1, in2, in3, in4 };
          
            string K = hexek;
          
            string IV = "52454E3030303030" + hexValue;//REN000
         
            string AAD = "30"+hexek;

            string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
            if (obs.ToString("X").Length == 1)
            {
                ob = "0" + obs.ToString("X");
            }
            else
            {
                ob = obs.ToString("X");
            }
            if (obs1.ToString("X").Length == 1)
            {
                ob1 = "0" + obs1.ToString("X");
            }
            else
            {
                ob1 = obs1.ToString("X");
            }
            if (obs2.ToString("X").Length == 1)
            {
                ob2 = "0" + obs2.ToString("X");
            }
            else
            {
                ob2 = obs2.ToString("X");
            }
            if (obs3.ToString("X").Length == 1)
            {
                ob3 = "0" + obs3.ToString("X");
            }
            else
            {
                ob3 = obs3.ToString("X");
            }
            if (obs4.ToString("X").Length == 1)
            {
                ob4 = "0" + obs4.ToString("X");
            }
            else
            {
                ob4 = obs4.ToString("X");
            }
            if (obs5.ToString("X").Length == 1)
            {
                ob5 = "0" + obs5.ToString("X");
            }
            else
            {
                ob5 = obs5.ToString("X");
            }
            if (atbyte.ToString("X").Length == 1)
            {
                attt = "0" + atbyte.ToString("X");
            }
            else
            {
                attt = atbyte.ToString("X");
            }
            
         
            string PT = "C001C10001" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "00";


            byte[] key1 = new byte[0];
            byte[] nonce = new byte[0];
            byte[] aad = new byte[0];
            byte[] ciphertext = new byte[0];
            byte[] tag = new byte[0];
            key1 = HexStringToByteArray(K);

            nonce = HexStringToByteArray(IV);
            aad = HexStringToByteArray(AAD);

            ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
            string ctResult = ByteArrayToHexString(ciphertext);
            ctResult = ctResult.Substring(0, PT.Length);
            string tResult = ByteArrayToHexString(tag);
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;
                ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;
                ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            }
            ///***smart meter****////
            byte[] gncm = new byte[] { 000, 000, 126 };
            // byte [] gncmdd = new byte[] { 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126 };
            for (int rr = 0; rr < gncm.Length; rr++)
            {
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = gncm[rr];
            }
            gncmd[2] = Convert.ToByte(gncmd.Length - 2);
            gncmd[12] = Convert.ToByte(gncmd.Length - 16);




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
            string chckdata = "";
            bool realdata = false;
            Int32 payload = 0;
            bool dwnldsuccess = false;
            byte[] rccmd = new byte[0];
            serialPort1.Write(gncmd, 0, gncmd.Length);
            serialPort1.ReadTimeout = 2000;
            while (true)
            {
                try
                {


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


                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                    }
                    else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
                    {
                        //  string pay = chckdata.Substring(2, 4);
                        string pay = chckdata.Substring(2, 4);
                        payload = (Int32.Parse(pay.Substring(1, 3), NumberStyles.HexNumber));
                      
                        Array.Resize(ref rcvArray, rcvArray.Length + 3);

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

                    MessageBox.Show("ERROR");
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

                byte cm = 1;
                //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
                hcs_cal(bytesa, cm);
                fcs_cal(bytesa, cm);
                string a = bytesa[6].ToString();
                                string b = bytesa[7].ToString();
                               
                                string c = bytesa[bytesa.Length - 3].ToString();
                                string d = bytesa[bytesa.Length - 2].ToString();

                                if (a == Int32.Parse(rcvArray1[6], System.Globalization.NumberStyles.HexNumber).ToString() && b == Int32.Parse(rcvArray1[7], System.Globalization.NumberStyles.HexNumber).ToString() && c == Int32.Parse(rcvArray1[rcvArray1.Length - 3], System.Globalization.NumberStyles.HexNumber).ToString() && d == Int32.Parse(rcvArray1[rcvArray1.Length - 2], System.Globalization.NumberStyles.HexNumber).ToString())
                                {
                                    string enformat = "";
                                    hexValue = "";
                                   string chlastdata = "";
                                    if (rcvArray1[1] == "A0")
                                    {
                                        string[] rcv = new string[0];
                                        Array.Resize(ref rcv, rcvArray1.Length);
                                        Array.Copy(rcvArray1, rcv, rcvArray1.Length);
                                        rcvArray1 = new string[0];
                                        Array.Resize(ref rcvArray1, 11);
                                        // Array.Copy(rcvArray, 11, MasterArray, ln, rcvArray.Length - 12);
                                        Array.Copy(rcv, rcvArray1, 11);
                                        chlastdata = chckdata;
                                        chckdata = chckdata.Remove(22, chckdata.Length - 22);
                                        if (chlastdata.Substring(24, 2) == "82")
                                        {
                                            chlastdata = chlastdata.Remove(0, 30);

                                        }
                                        else if (chlastdata.Substring(24, 2) == "81")
                                        {
                                            chlastdata = chlastdata.Remove(0, 28);

                                        }
                                        else
                                        {
                                            chlastdata = chlastdata.Remove(0, 26);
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
                                         in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                                       in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                                      in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                                      in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
                                        PT = chlastdata;
                                      bool  againdata = false;
                                        if (againdata == false)
                                        {
                                            PT = chlastdata.Remove(chlastdata.Length - 6, 6);
                                        }

                                    
                                      K = hexek;
                                      IV = Title + hexValue;///ALL
                                   
                                      AAD = enformat + hexek;

                                      key1 = new byte[0];
                                      nonce = new byte[0];
                                      aad = new byte[0];
                                      ciphertext = new byte[0];
                                      tag = new byte[0];
                                      key1 = HexStringToByteArray(K);

                                      nonce = HexStringToByteArray(IV);
                                      aad = HexStringToByteArray(AAD);

                                      ciphertext = Encrypt(PT, key1, nonce, aad, out tag);
                                      ctResult = ByteArrayToHexString(ciphertext);
                                      ctResult = ctResult.Substring(0, PT.Length);
                                      tResult = ByteArrayToHexString(tag);


                                       ctResult = ctResult.Remove(0, 14);
                                      ctResult = ctResult.Remove(ctResult.Length - 24, 24);
                                        SupportedParaInBin = "";
                                        for (int r = 0; r < ctResult.Length; )
                                        {
                                            string PASS11 = (ctResult.Substring(r, 2));
                                            string vl = Convert.ToString(Convert.ToInt32(PASS11, 16), 2);
                                            if (vl.Length != 8)
                                            {
                                                int ln = 8 - vl.Length;
                                                for (int i = 0; i < ln; i++)
                                                {
                                                    vl = "0" + vl;
                                                }

                                            }
                                            SupportedParaInBin = SupportedParaInBin + vl;
                                            //Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                                            //rcvArray1[rcvArray1.Length - 1] = PASS11;
                                            r = r + 2;
                                            ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
                                        }
                                        int h = 0;
                                        for (int i = 0; i < dataGridView1.Rows.Count; i++)
                                        {
                                            // id = i + 1;
                                            //  string idd = id.ToString();
                                            dataGridView1.Rows[i].Cells[0].Value = "Bit" + h;
                                            dataGridView1.Rows[i].Cells[1].Value = SupportedParaInBin.Substring(h,1);
                                            h++;
                                            /// dataGridView1.Rows[i].Cells[2].Value = idd;

                                        }
                                        for (int i = 0; i < dataGridView1.Rows.Count; i++)
                                        {
                                            // id = i + 1;
                                            //  string idd = id.ToString();
                                            dataGridView1.Rows[i].Cells[2].Value = "Bit" + h;
                                            dataGridView1.Rows[i].Cells[3].Value = SupportedParaInBin.Substring(h, 1);
                                            /// dataGridView1.Rows[i].Cells[2].Value = idd;
                                            h++;
                                        }
                                        for (int i = 0; i < dataGridView1.Rows.Count; i++)
                                        {
                                            // id = i + 1;
                                            //  string idd = id.ToString();
                                            dataGridView1.Rows[i].Cells[4].Value = "Bit" + h;
                                            dataGridView1.Rows[i].Cells[5].Value = SupportedParaInBin.Substring(h, 1);
                                            /// dataGridView1.Rows[i].Cells[2].Value = idd;
                                            h++;
                                        }
                                        for (int i = 0; i < dataGridView1.Rows.Count; i++)
                                        {
                                            // id = i + 1;
                                            //  string idd = id.ToString();
                                            dataGridView1.Rows[i].Cells[6].Value = "Bit" + h;
                                            dataGridView1.Rows[i].Cells[7].Value = SupportedParaInBin.Substring(h, 1);
                                            /// dataGridView1.Rows[i].Cells[2].Value = idd;
                                            h++;
                                        }
                                        for (int i = 0; i < dataGridView1.Rows.Count -2; i++)
                                        {
                                            // id = i + 1;
                                            //  string idd = id.ToString();
                                            dataGridView1.Rows[i].Cells[8].Value = "Bit" + h;
                                            dataGridView1.Rows[i].Cells[9].Value = SupportedParaInBin.Substring(h, 1);
                                            /// dataGridView1.Rows[i].Cells[2].Value = idd;
                                            h++;
                                        }
                                        chckdata = chckdata + ctResult;
                                    }
                                }
                                else
                                {

                                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    // button2.Enabled = true;
                    newline = true;

                 MessageBox.Show("Read Completed");


                    newline = true;
                    disconnt();


                }
            }
             serialPort1.Close();
        }

        private void button3_Click(object sender, EventArgs e)
        {
            int h = 0;
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {

                dataGridView1.Rows[i].Cells[0].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[1].Value = "0";
                h++;


            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {

                dataGridView1.Rows[i].Cells[2].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[3].Value = "1";

                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {

                dataGridView1.Rows[i].Cells[4].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[5].Value = "1";

                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {

                dataGridView1.Rows[i].Cells[6].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[7].Value = "1";

                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count - 2; i++)
            {

                dataGridView1.Rows[i].Cells[8].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[9].Value = "1";

                h++;
            }
            ///enable
            //check = "no";
            //serialPort1.PortName = portt;
            //serialPort1.BaudRate = buadd;
            //Invocationcounter();
            //check = "high";
            //SNRM();
            //CSOEM();
            ////   Thread.Sleep(4000);
            //byte[] gncmd = new byte[0];
            //Int32 at = 2;
            //string clid = "1";
            //string gg = at.ToString();
            ////   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
            //byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
            //string ss = int.Parse(clid).ToString("X");
            //byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));
            //// Int32 at = 2;
            //string val = "0.0.94.91.26.255";
            //int ind = val.IndexOf(".");

            //string s = int.Parse(val.Substring(0, ind)).ToString("X");
            //byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

            //val = val.Remove(0, ind + 1);
            //int ind1 = val.IndexOf(".");
            //string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
            //byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

            //val = val.Remove(0, ind1 + 1);
            //int ind2 = val.IndexOf(".");
            //string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
            //byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

            //val = val.Remove(0, ind2 + 1);
            //int ind3 = val.IndexOf(".");
            //string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
            //byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

            //val = val.Remove(0, ind3 + 1);
            //int ind4 = val.IndexOf(".");
            //string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
            //byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

            //val = val.Remove(0, ind4 + 1);
            //string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
            //byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
            ////    7E A0 1C 03 61 54 6E F6 E6 E6 00 C1 01 81 00 01 01 00 00 08 00 FF 02 00 12 03 84 1F 04 7E 
            //// Invcounter = 9;

            //string hexValue = Invcounter.ToString("X");
            //if (hexValue.Length < 8)
            //{
            //    int ln = 8 - hexValue.Length;
            //    for (int y = 0; y < ln; y++)
            //    {
            //        hexValue = "0" + hexValue;
            //    }
            //}
            //Invcounter++;

            //byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            //byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            //byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            //byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
            //gncmd = new byte[] { 0x7E, 0xA0, 0x1C, 0x03, 0x61, 0x54, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC9, 0x00, 0x30, in1, in2, in3, in4 };
            //Chilkat.Global glob = new Chilkat.Global();
            //bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            //if (success1 != true)
            //{
            //    //Debug.WriteLine(glob.LastErrorText);
            //    //return;
            //}

            //int status = glob.UnlockStatus;


            //Chilkat.Crypt2 crypt = new Chilkat.Crypt2();
            //// Set the encryption algorithm to "AES"	
            //crypt.CryptAlgorithm = "aes";
            //// Indicate that the Galois/Counter Mode (GCM) should be used:
            //crypt.CipherMode = "gcm";
            //// KeyLength may be 128, 192, 256
            //crypt.KeyLength = 128;
            //// This is the 128-bit AES secret key (in hex format)
            //string K = hexek;

            //string IV = "52454E3030303030" + hexValue;//REN000

            //string AAD = "30" + hexek;

            //string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
            //if (obs.ToString("X").Length == 1)
            //{
            //    ob = "0" + obs.ToString("X");
            //}
            //else
            //{
            //    ob = obs.ToString("X");
            //}
            //if (obs1.ToString("X").Length == 1)
            //{
            //    ob1 = "0" + obs1.ToString("X");
            //}
            //else
            //{
            //    ob1 = obs1.ToString("X");
            //}
            //if (obs2.ToString("X").Length == 1)
            //{
            //    ob2 = "0" + obs2.ToString("X");
            //}
            //else
            //{
            //    ob2 = obs2.ToString("X");
            //}
            //if (obs3.ToString("X").Length == 1)
            //{
            //    ob3 = "0" + obs3.ToString("X");
            //}
            //else
            //{
            //    ob3 = obs3.ToString("X");
            //}
            //if (obs4.ToString("X").Length == 1)
            //{
            //    ob4 = "0" + obs4.ToString("X");
            //}
            //else
            //{
            //    ob4 = obs4.ToString("X");
            //}
            //if (obs5.ToString("X").Length == 1)
            //{
            //    ob5 = "0" + obs5.ToString("X");
            //}
            //else
            //{
            //    ob5 = obs5.ToString("X");
            //}
            //if (atbyte.ToString("X").Length == 1)
            //{
            //    attt = "0" + atbyte.ToString("X");
            //}
            //else
            //{
            //    attt = atbyte.ToString("X");
            //}
            //int uu = 0;
            //int c = 1;
            //string vi = "";
            //while (uu < 26)
            //{
            //    vi = vi + "1";
            //    if (uu == 25)
            //    {
            //        uu = 0;
            //        c = c + 2;
            //    }
            //    else
            //    {
            //        uu++;
            //    }
            //    if (vi.Length == 128)
            //    {
            //        break;
            //    }

            //}
            //string strHex = "";
            //for (int i = 0; i < vi.Length; i = i + 8)
            //{
            //    string hh = vi.Substring(i, 8);
            //    string vk = Convert.ToInt32(hh, 2).ToString("X");
            //    if (vk.Length == 1)
            //    {
            //        vk = "0" + vk;
            //    }
            //    strHex = strHex + vk;

            //}

            //string hexVa = strHex;
            //string PT = "C101C10001" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "00048180" + hexVa;
            /////             C101C1000900000A0001FF020001

            //// Note: The above data are the values for test vector #4 from 
            //// the PDF document at: http://csrc.nist.gov/groups/ST/toolkit/BCM/documents/proposedmodes/gcm/gcm-spec.pdf
            //// EncodingMode specifies the encoding of the output for
            //// encryption, and the input for decryption.
            //// It may be "hex", "url", "base64", or "quoted-printable".
            //crypt.EncodingMode = "hex";
            //// Set the secret key and IV
            //crypt.SetEncodedIV(IV, "hex");
            //crypt.SetEncodedKey(K, "hex");

            //// Set the additional authenticated data (AAD)
            //bool success = crypt.SetEncodedAad(AAD, "hex");

            //string ctResult = crypt.EncryptEncoded(PT);
            //string tResult = crypt.GetEncodedAuthTag("hex");
            //for (int r = 0; r < ctResult.Length; )
            //{
            //    byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
            //    Array.Resize(ref gncmd, gncmd.Length + 1);
            //    gncmd[gncmd.Length - 1] = PASS111;
            //    r = r + 2;
            //    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            //}
            //for (int r = 0; r < tResult.Length - 8; )
            //{
            //    byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
            //    Array.Resize(ref gncmd, gncmd.Length + 1);
            //    gncmd[gncmd.Length - 1] = PASS111;
            //    r = r + 2;
            //    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            //}
            /////***smart meter****////
            //byte[] gncm = new byte[] { 000, 000, 126 };
            //// byte [] gncmdd = new byte[] { 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126 };
            //for (int rr = 0; rr < gncm.Length; rr++)
            //{
            //    Array.Resize(ref gncmd, gncmd.Length + 1);
            //    gncmd[gncmd.Length - 1] = gncm[rr];
            //}
            //gncmd[2] = Convert.ToByte(gncmd.Length - 2);
            //gncmd[12] = Convert.ToByte(gncmd.Length - 16);




            //if (gncmd.Length == 9)
            //{
            //    byte cm = 1;
            //    fcs_cal(gncmd, cm);
            //}
            //if (gncmd.Length > 9)
            //{
            //    byte cm = 1;
            //    hcs_cal(gncmd, cm);
            //    fcs_cal(gncmd, cm);
            //}
            //string[] rcvArray = new string[0];
            //string[] rcvArray1 = new string[0];
            //string chckdata = "";
            //bool realdata = false;
            //Int32 payload = 0;
            //bool dwnldsuccess = false;
            //byte[] rccmd = new byte[0];
            //serialPort1.Write(gncmd, 0, gncmd.Length);
            //serialPort1.ReadTimeout = 2000;
            //while (true)
            //{
            //    try
            //    {


            //        int portdata = serialPort1.ReadByte();
            //        string data = int.Parse(portdata.ToString()).ToString("X");
            //        if (data.Length == 1)
            //            data = "0" + data;
            //        Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
            //        rcvArray1[rcvArray1.Length - 1] = data;
            //        chckdata = chckdata + data;
            //        if (realdata && rcvArray.Length == 3 && data == "FF")
            //        {
            //            rcvArray = new string[0];
            //            chckdata = "";
            //            realdata = false;
            //        }


            //        if (realdata)
            //        {
            //            Array.Resize(ref rcvArray, rcvArray.Length + 1);
            //            rcvArray[rcvArray.Length - 1] = data;
            //        }
            //        else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
            //        {
            //            //  string pay = chckdata.Substring(2, 4);
            //            string pay = chckdata.Substring(2, 4);
            //            payload = (Int32.Parse(pay.Substring(1, 3), NumberStyles.HexNumber));

            //            Array.Resize(ref rcvArray, rcvArray.Length + 3);

            //            rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
            //            rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
            //            rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
            //            realdata = true;


            //        }

            //        if (realdata == true && rcvArray.Length == payload + 1)
            //        //  if (rcvArray.Length == payload + 13)
            //        {
            //            dwnldsuccess = true;
            //            //  attemp = 0;
            //            break;
            //        }

            //    }
            //    catch (TimeoutException o)
            //    {

            //        MessageBox.Show("ERROR");
            //        break;
            //    }

            //}
            //if (dwnldsuccess == true)
            //{
            //    byte[] bytesa = new byte[rcvArray1.Length];
            //    for (int i = 0; i < rcvArray1.Length; i++)
            //    {
            //        bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
            //    }
            //    //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
            //    int g = 3;

            //    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g], 16), 2);
            //    while (SupportedParaInBin.Length < 8)
            //        SupportedParaInBin = "0" + SupportedParaInBin;
            //    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //    {
            //        desadd = desadd + 1;
            //        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
            //        while (SupportedParaInBin.Length < 8)
            //            SupportedParaInBin = "0" + SupportedParaInBin;
            //        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //        {
            //            desadd = desadd + 1;
            //            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
            //            while (SupportedParaInBin.Length < 8)
            //                SupportedParaInBin = "0" + SupportedParaInBin;
            //            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //            {
            //                desadd = desadd + 1;
            //                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
            //                while (SupportedParaInBin.Length < 8)
            //                    SupportedParaInBin = "0" + SupportedParaInBin;
            //                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //                {
            //                    desadd = desadd + 1;
            //                }
            //                else
            //                {
            //                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
            //                    while (SupportedParaInBin.Length < 8)
            //                        SupportedParaInBin = "0" + SupportedParaInBin;

            //                }
            //            }
            //        }
            //        else
            //        {

            //        }

            //    }
            //    else
            //    {
            //        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
            //        while (SupportedParaInBin.Length < 8)
            //            SupportedParaInBin = "0" + SupportedParaInBin;
            //        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //        {
            //            soradd = soradd + 1;
            //            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
            //            while (SupportedParaInBin.Length < 8)
            //                SupportedParaInBin = "0" + SupportedParaInBin;
            //            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //            {
            //                soradd = soradd + 1;
            //                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
            //                while (SupportedParaInBin.Length < 8)
            //                    SupportedParaInBin = "0" + SupportedParaInBin;
            //                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //                {
            //                    soradd = soradd + 1;
            //                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
            //                    while (SupportedParaInBin.Length < 8)
            //                        SupportedParaInBin = "0" + SupportedParaInBin;
            //                }
            //            }
            //        }
            //    }

            //    byte cm = 1;
            //    //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
            //    hcs_cal(bytesa, cm);
            //    fcs_cal(bytesa, cm);
            //    if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
            //    {

            //    }
            //    else
            //    {

            //    }
            //    // }
            //    if (rcvArray1.Length != 0 && dwnldsuccess == true)
            //    {
            //        // button2.Enabled = true;
            //        newline = true;

                   


            //        newline = true;
            //        disconnt();
            //        read();
            //        MessageBox.Show("Setting Completed");

            //    }
            //}
            //serialPort1.Close();

          
        }

        private void button4_Click(object sender, EventArgs e)
        {
            int h = 0;
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
                
                dataGridView1.Rows[i].Cells[0].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[1].Value = "0";
                h++;
               

            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
              
                dataGridView1.Rows[i].Cells[2].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[3].Value = "0";
              
                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
               
                dataGridView1.Rows[i].Cells[4].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[5].Value = "0";
              
                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
                
                dataGridView1.Rows[i].Cells[6].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[7].Value = "0";
               
                h++;
            }
            for (int i = 0; i < dataGridView1.Rows.Count - 2; i++)
            {
               
                dataGridView1.Rows[i].Cells[8].Value = "Bit" + h;
                dataGridView1.Rows[i].Cells[9].Value = "0";
             
                h++;
            }


            //disable all with set
            //check = "no";
            //serialPort1.PortName = portt;
            //serialPort1.BaudRate = buadd;
            //Invocationcounter();
            //check = "high";
            //SNRM();
            //CSOEM();
            ////   Thread.Sleep(4000);
            //byte[] gncmd = new byte[0];
            //Int32 at = 2;
            //string clid = "1";
            //string gg = at.ToString();
            ////   byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber) + 1);
            //byte atbyte = (byte)(Int32.Parse(gg, NumberStyles.HexNumber));
            //string ss = int.Parse(clid).ToString("X");
            //byte clsv = (byte)(Int32.Parse(ss, NumberStyles.HexNumber));
            //// Int32 at = 2;
            //string val = "0.0.94.91.26.255";
            //int ind = val.IndexOf(".");

            //string s = int.Parse(val.Substring(0, ind)).ToString("X");
            //byte obs = (byte)(int.Parse(s, NumberStyles.HexNumber));

            //val = val.Remove(0, ind + 1);
            //int ind1 = val.IndexOf(".");
            //string s1 = int.Parse(val.Substring(0, ind1)).ToString("X");
            //byte obs1 = (byte)(int.Parse(s1, NumberStyles.HexNumber));

            //val = val.Remove(0, ind1 + 1);
            //int ind2 = val.IndexOf(".");
            //string s2 = int.Parse(val.Substring(0, ind2)).ToString("X");
            //byte obs2 = (byte)(int.Parse(s2, NumberStyles.HexNumber));

            //val = val.Remove(0, ind2 + 1);
            //int ind3 = val.IndexOf(".");
            //string s3 = int.Parse(val.Substring(0, ind3)).ToString("X");
            //byte obs3 = (byte)(int.Parse(s3, NumberStyles.HexNumber));

            //val = val.Remove(0, ind3 + 1);
            //int ind4 = val.IndexOf(".");
            //string s4 = int.Parse(val.Substring(0, ind4)).ToString("X");
            //byte obs4 = (byte)(int.Parse(s4, NumberStyles.HexNumber));

            //val = val.Remove(0, ind4 + 1);
            //string s5 = int.Parse(val.Substring(0, val.Length)).ToString("X");
            //byte obs5 = (byte)(int.Parse(s5, NumberStyles.HexNumber));
            ////    7E A0 1C 03 61 54 6E F6 E6 E6 00 C1 01 81 00 01 01 00 00 08 00 FF 02 00 12 03 84 1F 04 7E 
            //// Invcounter = 9;

            //string hexValue = Invcounter.ToString("X");
            //if (hexValue.Length < 8)
            //{
            //    int ln = 8 - hexValue.Length;
            //    for (int y = 0; y < ln; y++)
            //    {
            //        hexValue = "0" + hexValue;
            //    }
            //}
            //Invcounter++;

            //byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            //byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            //byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            //byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
            //gncmd = new byte[] { 0x7E, 0xA0, 0x1C, 0x03, 0x61, 0x54, 0x00, 0x00, 0xE6, 0xE6, 0x00, 0xC9, 0x00, 0x30, in1, in2, in3, in4 };
            //Chilkat.Global glob = new Chilkat.Global();
            //bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            //if (success1 != true)
            //{
            //    //Debug.WriteLine(glob.LastErrorText);
            //    //return;
            //}

            //int status = glob.UnlockStatus;


            //Chilkat.Crypt2 crypt = new Chilkat.Crypt2();
            //// Set the encryption algorithm to "AES"	
            //crypt.CryptAlgorithm = "aes";
            //// Indicate that the Galois/Counter Mode (GCM) should be used:
            //crypt.CipherMode = "gcm";
            //// KeyLength may be 128, 192, 256
            //crypt.KeyLength = 128;
            //// This is the 128-bit AES secret key (in hex format)
            //string K = hexek;

            //string IV = "52454E3030303030" + hexValue;//REN000

            //string AAD = "30" + hexek;

            //string ob, ob1, ob2, ob3, ob4, ob5, attt = "";
            //if (obs.ToString("X").Length == 1)
            //{
            //    ob = "0" + obs.ToString("X");
            //}
            //else
            //{
            //    ob = obs.ToString("X");
            //}
            //if (obs1.ToString("X").Length == 1)
            //{
            //    ob1 = "0" + obs1.ToString("X");
            //}
            //else
            //{
            //    ob1 = obs1.ToString("X");
            //}
            //if (obs2.ToString("X").Length == 1)
            //{
            //    ob2 = "0" + obs2.ToString("X");
            //}
            //else
            //{
            //    ob2 = obs2.ToString("X");
            //}
            //if (obs3.ToString("X").Length == 1)
            //{
            //    ob3 = "0" + obs3.ToString("X");
            //}
            //else
            //{
            //    ob3 = obs3.ToString("X");
            //}
            //if (obs4.ToString("X").Length == 1)
            //{
            //    ob4 = "0" + obs4.ToString("X");
            //}
            //else
            //{
            //    ob4 = obs4.ToString("X");
            //}
            //if (obs5.ToString("X").Length == 1)
            //{
            //    ob5 = "0" + obs5.ToString("X");
            //}
            //else
            //{
            //    ob5 = obs5.ToString("X");
            //}
            //if (atbyte.ToString("X").Length == 1)
            //{
            //    attt = "0" + atbyte.ToString("X");
            //}
            //else
            //{
            //    attt = atbyte.ToString("X");
            //}
            //int uu = 0;
            //int c = 1;
            //string vi = "";
            //while (uu < 26)
            //{
            //    vi = vi + "0";
            //    if (uu == 25)
            //    {
            //        uu = 0;
            //        c = c + 2;
            //    }
            //    else
            //    {
            //        uu++;
            //    }
            //    if (vi.Length == 128)
            //    {
            //        break;
            //    }

            //}
            //string strHex = "";
            //for (int i = 0; i < vi.Length; i = i + 8)
            //{
            //    string hh = vi.Substring(i, 8);
            //    string vk = Convert.ToInt32(hh, 2).ToString("X");
            //    if (vk.Length == 1)
            //    {
            //        vk = "0" + vk;
            //    }
            //    strHex = strHex + vk;

            //}

            //string hexVa = strHex;
            //string PT = "C101C10001" + ob + ob1 + ob2 + ob3 + ob4 + ob5 + attt + "00048180" + hexVa;
            /////             C101C1000900000A0001FF020001

            //// Note: The above data are the values for test vector #4 from 
            //// the PDF document at: http://csrc.nist.gov/groups/ST/toolkit/BCM/documents/proposedmodes/gcm/gcm-spec.pdf
            //// EncodingMode specifies the encoding of the output for
            //// encryption, and the input for decryption.
            //// It may be "hex", "url", "base64", or "quoted-printable".
            //crypt.EncodingMode = "hex";
            //// Set the secret key and IV
            //crypt.SetEncodedIV(IV, "hex");
            //crypt.SetEncodedKey(K, "hex");

            //// Set the additional authenticated data (AAD)
            //bool success = crypt.SetEncodedAad(AAD, "hex");

            //string ctResult = crypt.EncryptEncoded(PT);
            //string tResult = crypt.GetEncodedAuthTag("hex");
            //for (int r = 0; r < ctResult.Length; )
            //{
            //    byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
            //    Array.Resize(ref gncmd, gncmd.Length + 1);
            //    gncmd[gncmd.Length - 1] = PASS111;
            //    r = r + 2;
            //    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            //}
            //for (int r = 0; r < tResult.Length - 8; )
            //{
            //    byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
            //    Array.Resize(ref gncmd, gncmd.Length + 1);
            //    gncmd[gncmd.Length - 1] = PASS111;
            //    r = r + 2;
            //    ///190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126
            //}
            /////***smart meter****////
            //byte[] gncm = new byte[] { 000, 000, 126 };
            //// byte [] gncmdd = new byte[] { 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 000, 000, 126 };
            //for (int rr = 0; rr < gncm.Length; rr++)
            //{
            //    Array.Resize(ref gncmd, gncmd.Length + 1);
            //    gncmd[gncmd.Length - 1] = gncm[rr];
            //}
            //gncmd[2] = Convert.ToByte(gncmd.Length - 2);
            //gncmd[12] = Convert.ToByte(gncmd.Length - 16);




            //if (gncmd.Length == 9)
            //{
            //    byte cm = 1;
            //    fcs_cal(gncmd, cm);
            //}
            //if (gncmd.Length > 9)
            //{
            //    byte cm = 1;
            //    hcs_cal(gncmd, cm);
            //    fcs_cal(gncmd, cm);
            //}
            //string[] rcvArray = new string[0];
            //string[] rcvArray1 = new string[0];
            //string chckdata = "";
            //bool realdata = false;
            //Int32 payload = 0;
            //bool dwnldsuccess = false;
            //byte[] rccmd = new byte[0];
            //serialPort1.Write(gncmd, 0, gncmd.Length);
            //serialPort1.ReadTimeout = 2000;
            //while (true)
            //{
            //    try
            //    {


            //        int portdata = serialPort1.ReadByte();
            //        string data = int.Parse(portdata.ToString()).ToString("X");
            //        if (data.Length == 1)
            //            data = "0" + data;
            //        Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
            //        rcvArray1[rcvArray1.Length - 1] = data;
            //        chckdata = chckdata + data;
            //        if (realdata && rcvArray.Length == 3 && data == "FF")
            //        {
            //            rcvArray = new string[0];
            //            chckdata = "";
            //            realdata = false;
            //        }


            //        if (realdata)
            //        {
            //            Array.Resize(ref rcvArray, rcvArray.Length + 1);
            //            rcvArray[rcvArray.Length - 1] = data;
            //        }
            //        else if (chckdata.Length >= 8 && chckdata.Contains("7E"))
            //        {
            //            //  string pay = chckdata.Substring(2, 4);
            //            string pay = chckdata.Substring(2, 4);
            //            payload = (Int32.Parse(pay.Substring(1, 3), NumberStyles.HexNumber));

            //            Array.Resize(ref rcvArray, rcvArray.Length + 3);

            //            rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
            //            rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
            //            rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
            //            realdata = true;


            //        }

            //        if (realdata == true && rcvArray.Length == payload + 1)
            //        //  if (rcvArray.Length == payload + 13)
            //        {
            //            dwnldsuccess = true;
            //            //  attemp = 0;
            //            break;
            //        }

            //    }
            //    catch (TimeoutException o)
            //    {

            //        MessageBox.Show("ERROR");
            //        break;
            //    }

            //}
            //if (dwnldsuccess == true)
            //{
            //    byte[] bytesa = new byte[rcvArray1.Length];
            //    for (int i = 0; i < rcvArray1.Length; i++)
            //    {
            //        bytesa[i] = (byte)Int32.Parse(rcvArray1[i], System.Globalization.NumberStyles.HexNumber);
            //    }
            //    //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
            //    int g = 3;

            //    string SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g], 16), 2);
            //    while (SupportedParaInBin.Length < 8)
            //        SupportedParaInBin = "0" + SupportedParaInBin;
            //    if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //    {
            //        desadd = desadd + 1;
            //        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
            //        while (SupportedParaInBin.Length < 8)
            //            SupportedParaInBin = "0" + SupportedParaInBin;
            //        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //        {
            //            desadd = desadd + 1;
            //            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
            //            while (SupportedParaInBin.Length < 8)
            //                SupportedParaInBin = "0" + SupportedParaInBin;
            //            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //            {
            //                desadd = desadd + 1;
            //                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
            //                while (SupportedParaInBin.Length < 8)
            //                    SupportedParaInBin = "0" + SupportedParaInBin;
            //                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //                {
            //                    desadd = desadd + 1;
            //                }
            //                else
            //                {
            //                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
            //                    while (SupportedParaInBin.Length < 8)
            //                        SupportedParaInBin = "0" + SupportedParaInBin;

            //                }
            //            }
            //        }
            //        else
            //        {

            //        }

            //    }
            //    else
            //    {
            //        SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 1], 16), 2);
            //        while (SupportedParaInBin.Length < 8)
            //            SupportedParaInBin = "0" + SupportedParaInBin;
            //        if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //        {
            //            soradd = soradd + 1;
            //            SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 2], 16), 2);
            //            while (SupportedParaInBin.Length < 8)
            //                SupportedParaInBin = "0" + SupportedParaInBin;
            //            if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //            {
            //                soradd = soradd + 1;
            //                SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 3], 16), 2);
            //                while (SupportedParaInBin.Length < 8)
            //                    SupportedParaInBin = "0" + SupportedParaInBin;
            //                if (SupportedParaInBin.Substring(SupportedParaInBin.Length - 1, 1) == "0")
            //                {
            //                    soradd = soradd + 1;
            //                    SupportedParaInBin = Convert.ToString(Convert.ToInt32(rcvArray1[g + 4], 16), 2);
            //                    while (SupportedParaInBin.Length < 8)
            //                        SupportedParaInBin = "0" + SupportedParaInBin;
            //                }
            //            }
            //        }
            //    }

            //    byte cm = 1;
            //    //  bytesa = Array.ConvertAll(rcvArray, Byte.Parse);
            //    hcs_cal(bytesa, cm);
            //    fcs_cal(bytesa, cm);
            //    if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
            //    {

            //    }
            //    else
            //    {

            //    }
            //    // }
            //    if (rcvArray1.Length != 0 && dwnldsuccess == true)
            //    {
            //        // button2.Enabled = true;
            //        newline = true;

                   


            //        newline = true;
            //        disconnt();
            //        read();
            //        MessageBox.Show("Setting Completed");

            //    }
            //}
            //serialPort1.Close();

          
        }

    }
}

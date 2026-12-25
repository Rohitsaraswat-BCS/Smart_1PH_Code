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
using System.Diagnostics;
using System.Configuration;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Modes;
using Org.BouncyCastle.Crypto.Parameters;


namespace dlsm
{
    public partial class PUSH_EVENT : Form
    {
        public PUSH_EVENT(string enykey,Int32 hls)
        {
            ek = enykey;
            port = hls;
            InitializeComponent();
            backgroundWorker1.WorkerReportsProgress = true;
            backgroundWorker1.WorkerSupportsCancellation = true;
        }
        string ek = "";
        string hlkey = "";
        Int32 port ;
       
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
        Thread tid1;
        private void button1_Click(object sender, EventArgs e)
        {
            tid1 = new Thread(new ThreadStart(ListenData));


            tid1.Start();
        }
        private void DisplayTextup(object sender, EventArgs e)
        {
            if (newline)
                //    richTextBox1.AppendText(Environment.NewLine);
                //richTextBox1.AppendText(StrInTextBox);

                textBox1.AppendText(Environment.NewLine);
            textBox1.AppendText(StrInTextBox);

        }
        private void DisplayText(object sender, EventArgs e)
        {
            if (newline)
            {
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                newline = false;
            }
            //textBox1.AppendText(Environment.NewLine);
            //textBox1.AppendText(StrInTextBox);

        }
        string mtrno = "";
        string rt = "";
        string[] formports = new string[0];
        bool va;
        // string[] formports = new string[0];
        string[] indexcheck = new string[0];
        string lastport;
        string soadd1;
        string cliadd1;
        // string[] formports = new string[0];
        bool pp = false;
        bool generaldata = false;
        string f1;
        string ff;
        int r1;
        string[] index1 = new string[0];
        string[] index2 = null;
        string dataAscii;
        string[] DatainDec = new string[0];
        string[] obsisarray = new string[0];
        string DataFieldName; string weekdayshow;
        string DataFieldName1;
        string datatype;
        string pv;
        int ConvertedBillingCounter = 0;
        string FieldData;
        Int32 VarCountr;
        string data;
        string type1;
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
        string logicalnm;
        string obb;
        string valueobsis;
        int obslen;
        string dtypeobsis;
        string[] Buffer1 = new string[0];
        string[] Buffer7 = new string[0];
        string[] Buffer8 = new string[0];
        string[] instprofile = new string[0];
        string[] instprofilesclr = new string[0];
        string[] billprofile = new string[0];
        string[] billprofilesclr = new string[0];
        string[] loadprofile = new string[0];
        string[] loadprofilesclr = new string[0];
        string[] powerlogprofile = new string[0];
        string[] powerlogprofilesclr = new string[0];
        string[] dayprofile = new string[0];
        string[] dayprofilesclr = new string[0];
        string[] tampslrr = new string[0];
        string[] tampslr = new string[0];
        string obsiscode;
        string obsiscodedatafilename;
        DataTable inst = new DataTable();
        string clidvl = "";
        string srlno = "";
        string loadobsidata = "";
        Int32 loadln = 0;
        string loadobsisdata;
        string[] loadscl = new string[0];
        string[] loadpoint = new string[0];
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
                    uint num = uint.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);
                    dataAscii = num.ToString();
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
                        //   rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };

                    }

                    else if (datadecomal == "4")
                    {
                        pv = "3P-3W";
                        //  rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };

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
                //  File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                dataAscii = "";
            }

        }
        //string datatype11;
        //Int32 datalnth;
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
            if (ChkDataType == "0A")
            { datatype11 = "TAG_VISIBLE_STRING"; }
            if (ChkDataType == "0B")
            { datatype11 = "TAG_GENERALIZED_TIME"; }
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

            }
            codeobsis = dataAscii;
            return codeobsis;
        }
        string obsiatt = "";
        public void ObisCodeunitinst(string obiscode)
        {
            this.data = "";
            if (obiscode == "00005E5B0BFF")
            {
                this.data = "Category";
            }
            if (obiscode == "0100600500FF")
            {
                this.data = "selfDiagnostic";
            }
            if (obiscode == "0100600501FF")
            {
                this.data = "Phase Sequence";
            }
            if (obiscode == "0100600502FF")
            {
                this.data = "Voltage Sequence";
            }
            if (obiscode == "00005E5B0CFF")
            {
                this.data = "Meter Rating";
            }
            if (obiscode == "0000000100FF")
            {
                this.data = "BILLING PERIOD COUNTER";
            }
            if (obiscode == "0000000101FF")
            {
                this.data = "AVAILABLE BILLINGPERIOD";
            }
            if (obiscode == "0000000102FF")
            {
                this.data = "BILLING PERIOD";
            }
            if (obiscode == "0000010000FF")
            {
                this.data = "Real Time Clock (Date and Time)";
            }
            if (obiscode == "00000F0000FF")
            {
                this.data = "END BILLING PERIOD";
            }
            if (obiscode == "0000160000FF")
            {
                this.data = "IEC HDLC setup";
            }
            if (obiscode == "0000280000FF")
            {
                this.data = "CURRENT ASSOCIATION";
            }
            if (obiscode == "0000280002FF")
            {
                this.data = "ASSOCIATION LS";
            }
            if (obiscode == "00005E5B00FF")
            {
                this.data = "CUMULATIVE TAMP COUNT";
            }
            if (obiscode == "00005E5B08FF")
            {
                this.data = "POWER FAILURE DURATION";
            }
            if (obiscode == "00005E5B09FF")
            {
                this.data = "METER TYPE";
            }
            if (obiscode == "00002A0000FF")
            {
                this.data = "Logical Device name";
            }
            if (obiscode == "0000600100FF")
            {
                this.data = "MeterSerialNo";
            }
            if (obiscode == "0000600101FF")
            {
                this.data = "MeterDetail";
            }
            if (obiscode == "0000600104FF")
            {
                this.data = "MANUFACTURE YEAR";
            }
            if (obiscode == "0100000200FF")
            {
                this.data = "MeterVersion";
            }
            if (obiscode == "0100000402FF")
            {
                this.data = "CT RATIO";
            }
            if (obiscode == "0100000403FF")
            {
                this.data = "PT RATIO";
            }
            if (obiscode == "0100000800FF")
            {
                this.data = "Demand Period";
            }
            if (obiscode == "0100000804FF")
            {
                this.data = "Profile Period";
            }
            if (obiscode == "0100010700FF")
            {
                this.data = "Active Power (kW)";
            }
            if (obiscode == "Block energy Kvarh-lag")
            {
                this.data = "kVArh";
            }
            if (obiscode == "Block energy Kvarh-lead")
            {
                this.data = "kVArh";
            }
            if (((obiscode == "Signed Reactive Power-kVAr(+Lag -Lead)") || ((obiscode == "R-Ph Reactive Power") || (obiscode == "Y-Ph Reactive Power"))) || (obiscode == "B-Ph Reactive Power"))
            {
                this.data = "kVAr";
            }
            if (obiscode.Contains("Cumulative Energy KVARH LEAD"))
            {
                this.data = "kVArh";
            }
            if (obiscode == "Apparent power (kVA)")
            {
                this.data = "kVA";
            }
            if (obiscode.Contains("Cumulative Energy KVARH LAG"))
            {
                this.data = "kVArh";
            }
            if (obiscode == "01000E0700FF")
            {
                this.data = "";
            }
            if ((obiscode == "Active ccurrent") || (obiscode == "Neutral Current") || (obiscode == "Phase Current") || (obiscode == "CURRENT(Ir)") || (obiscode == "CURRENT(Iy)") || (obiscode == "CURRENT(Ib)") || (obiscode == "Avg CURRENT(Ir)") || (obiscode == "Avg CURRENT(Iy)") || (obiscode == "Avg CURRENT(Ib)"))
            {
                this.data = "A";
            }
            if (((obiscode == "Average Voltage") || ((obiscode == "Voltage") || ((obiscode == "VOLTAGE(Vr)") || ((obiscode == "VOLTAGE(Vy)") || ((obiscode == "VOLTAGE(Vb)") || ((obiscode == "Avg VOLTAGE(Vr)") || (obiscode == "Avg VOLTAGE(Vy)"))))))) || (obiscode == "Avg VOLTAGE(Vb)"))
            {
                this.data = "V";
            }
            if (((obiscode == "SIGNED PF(R-PHASE)") || ((obiscode == "SIGNED PF(Y-PHASE)") || (obiscode == "SIGNED PF(B-PHASE)"))) || (obiscode == "Power Factor"))
            {
                this.data = "";
            }
            if ((obiscode == "Real Time Clock (Date and Time)") || (obiscode == "BILLING PERIOD"))
            {
               // this.data = "DD/MM/YYYY HH:MM:SS";
            }
            if ((obiscode == "Frequency") || (obiscode == "INSTANT FREQUENCY"))
            {
                this.data = "Hz";
            }
            if ((((obiscode == "R-Ph Apparent Power") || (obiscode == "Y-Ph Apparent Power"))) || (obiscode == "B-Ph Apparent Power"))
            {
                this.data = "kVA";
            }
            if (((obiscode == "Active Power (kW)") || (obiscode == "Load Limit Value (kW)") || ((obiscode == "R-Ph Active Power") || (obiscode == "Y-Ph Active Power"))) || (obiscode == "B-Ph Active Power"))
            {
                this.data = "kW";
            }
            if (((obiscode == "kWh") || ((obiscode == "Cumulative Energy kWh") || ((obiscode == "Cumulative Energy kWh-TZ1") || ((obiscode == "Cumulative Energy kWh-TZ2") || ((obiscode == "Cumulative Energy kWh-TZ3") || ((obiscode == "Cumulative Energy kWh-TZ4") || ((obiscode == "Cumulative Energy kWh-TZ5") || ((obiscode == "Cumulative Energy kWh-TZ6") || (obiscode == "Cumulative Energy kWh-TZ7"))))))))) || (obiscode == "Cumulative Energy kWh-TZ8"))
            {
                this.data = "kWh";
            }
            if (obiscode.Contains("Cumulative Energy kWh"))
            {
                this.data = "kWh";
            }
            if (obiscode == "0100010801FF")
            {
                this.data = "Cumulative Energy kWh-TZ1";
            }
            if (obiscode == "0100010802FF")
            {
                this.data = "Cumulative Energy kWh-TZ2";
            }
            if (obiscode == "0100010803FF")
            {
                this.data = "Cumulative Energy kWh-TZ3";
            }
            if (obiscode == "0100010804FF")
            {
                this.data = "Cumulative Energy kWh-TZ4";
            }
            if (obiscode == "0100010805FF")
            {
                this.data = "Cumulative Energy kWh-TZ5";
            }
            if (obiscode == "0100010806FF")
            {
                this.data = "Cumulative Energy kWh-TZ6";
            }
            if (obiscode == "0100010807FF")
            {
                this.data = "Cumulative Energy kWh-TZ7";
            }
            if (obiscode == "0100010808FF")
            {
                this.data = "Cumulative Energy kWh-TZ8";
            }
            if (((obiscode == "Cumulative Energy kVAh") || ((obiscode == "Cumulative Energy kVAh-TZ1") || ((obiscode == "Cumulative Energy kVAh-TZ2") || ((obiscode == "Cumulative Energy kVAh-TZ3") || ((obiscode == "Cumulative Energy kVAh-TZ4") || ((obiscode == "Cumulative Energy kVAh-TZ5") || ((obiscode == "Cumulative Energy kVAh-TZ6") || (obiscode == "Cumulative Energy kVAh-TZ7")))))))) || (obiscode == "Cumulative Energy kVAh-TZ8"))
            {
                this.data = "kVAh";
            }
            if (obiscode.Contains("Cumulative Energy kVAh"))
            {
                this.data = "kVAh";
            }
            if (obiscode == "0100090801FF")
            {
                this.data = "Cumulative Energy kVAh-TZ1";
            }
            if (obiscode == "0100090802FF")
            {
                this.data = "Cumulative Energy kVAh-TZ2";
            }
            if (obiscode == "0100090803FF")
            {
                this.data = "Cumulative Energy kVAh-TZ3";
            }
            if (obiscode == "0100090804FF")
            {
                this.data = "Cumulative Energy kVAh-TZ4";
            }
            if (obiscode == "0100090805FF")
            {
                this.data = "Cumulative Energy kVAh-TZ5";
            }
            if (obiscode == "0100090806FF")
            {
                this.data = "Cumulative Energy kVAh-TZ6";
            }
            if (obiscode == "0100090807FF")
            {
                this.data = "Cumulative Energy kVAh-TZ7";
            }
            if (obiscode == "0100090808FF")
            {
                this.data = "Cumulative Energy kVAh-TZ8";
            }
            if (obiscode == "Maximum Demand - kW")
            {
                this.data = "kW";
            }
            if (obiscode.Contains("Maximum Demand - kW"))
            {
                this.data = "kW";
            }
            if ((obiscode == "0100010601FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ1 kW";
            }
            if ((obiscode == "0100010601FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ1 kW time";
            }
            if ((obiscode == "0100010602FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ2 kW";
            }
            if ((obiscode == "0100010602FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ2 kW time";
            }
            if ((obiscode == "0100010603FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ3 kW";
            }
            if ((obiscode == "0100010603FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ3 kW time";
            }
            if ((obiscode == "0100010604FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ4 kW";
            }
            if ((obiscode == "0100010604FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ4 kW time";
            }
            if ((obiscode == "0100010605FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ5 kW";
            }
            if ((obiscode == "0100010605FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ5 kW time";
            }
            if ((obiscode == "0100010606FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ6 kW";
            }
            if ((obiscode == "0100010606FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ6 kW time";
            }
            if ((obiscode == "0100010607FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ7 kW";
            }
            if ((obiscode == "0100010607FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ7 kW time";
            }
            if ((obiscode == "0100010608FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ8 kW";
            }
            if ((obiscode == "0100010608FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ8 kW time";
            }
            if (obiscode == "Maximum Demand -  kVA")
            {
                this.data = "kVA";
            }
            if (obiscode.Contains("Maximum Demand -  kVA"))
            {
                this.data = "kVA";
            }
            if ((obiscode == "0100090601FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ1 kVA";
            }
            if ((obiscode == "0100090601FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ1 kVA time";
            }
            if ((obiscode == "0100090602FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ2 kVA";
            }
            if ((obiscode == "0100090602FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ2 kVA time";
            }
            if ((obiscode == "0100090603FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ3 kVA";
            }
            if ((obiscode == "0100090603FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ3 kVA time";
            }
            if ((obiscode == "0100090604FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ4 kVA";
            }
            if ((obiscode == "0100090604FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ4 kVA time";
            }
            if ((obiscode == "0100090605FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ5 kVA";
            }
            if ((obiscode == "0100090605FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ5 kVA time";
            }
            if ((obiscode == "0100090606FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ6 kVA";
            }
            if ((obiscode == "0100090606FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ6 kVA time";
            }
            if ((obiscode == "0100090607FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ7 kVA";
            }
            if ((obiscode == "0100090607FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ7 kVA time";
            }
            if ((obiscode == "0100090608FF") && (this.obsiatt == "02"))
            {
                this.data = "TZ8 kVA";
            }
            if ((obiscode == "0100090608FF") && (this.obsiatt == "05"))
            {
                this.data = "TZ8 kVA time";
            }
            if (((obiscode == "Total power on time") || ((obiscode == "Cumulative Power Failure Duration") || ((obiscode == "POH(RPh)") || ((obiscode == "POH(YPh)") || ((obiscode == "POH(BPh)") || (obiscode == "POH")))))) || (obiscode == "Billing Power OFF Duration"))
            {
                this.data = "HH:MM";
            }
            if ((obiscode == "Cumulative Power Failure Duration"))
            {
                this.data = "DD:HH:MM";
            }
            if ((obiscode == "Cumulative Power ON Duration(Min)") || (obiscode == "Cumulative Power ON Duration") || (obiscode == "Billing Power OFF Duration") || (obiscode == "Billing Power On Duration"))
            {
                this.data = "Min";
            }

            if (obiscode == "00005E5B00FF")
            {
                this.data = "Tamper Count";
            }
            if (obiscode == "00005E5BFBFF")
            {
                this.data = "Monthly Tamper Count";
            }
            if (obiscode == "0000000100FF")
            {
                this.data = "Billing Count";
            }
            if (obiscode == "0000600200FF")
            {
                this.data = "Programing Count";
            }
            if (obiscode == "Block Kwh")
            {
                this.data = "Kwh";
            }
            if (obiscode == "Block Kvah")
            {
                this.data = "Kvah";
            }
            if (obiscode == "01000D0000FF")
            {
                this.data = "BP Average power factor";
            }
            if (obiscode == "01005E5B0EFF")
            {
                this.data = "Active ccurrent";
            }
            if (obiscode == "00005E5B0DFF")
            {
                this.data = "Total power on time";
            }
            if (obiscode == "00000F0000FF")
            {
                this.data = "Billday";
            }
            if (obiscode == "00000F0000FF")
            {
                this.data = "BILLDAY";
            }
            if (obiscode == "00005E5BFCFF")
            {
                this.data = "POH(RPh)";
            }
            if (obiscode == "00005E5BFDFF")
            {
                this.data = "POH(YPh)";
            }
            if (obiscode == "00005E5BFEFF")
            {
                this.data = "POH(BPh)";
            }
            if (obiscode == "01000CFE00FF")
            {
                this.data = "MinVolatge";
            }
            if (obiscode.Contains("Rising Demand - kW"))
            {
                this.data = "kW";
            }
            if (obiscode.Contains("Rising Demand - kva"))
            {
                this.data = "kva";
            }
            if (obiscode.Contains("Cumulative Kw MD"))
            {
                this.data = "Kw";
            }
            if (obiscode.Contains("Cumulative Kva MD"))
            {
                this.data = "Kva";
            }
            if (obiscode.Contains("Cumulative Net kWh"))
            {
                this.data = "kWh";
            }
            if (obiscode.Contains("Cumulative Net kVAH"))
            {
                this.data = "kVAH";
            }
        }
        public void ObisCodeunit(string obiscode)
        {
            this.data = "";
            if (obiscode == "00005E5B0BFF")
            {
                this.data = "Category";
            }
            if (obiscode == "0100600500FF")
            {
                this.data = "selfDiagnostic";
            }
            if (obiscode == "0100600501FF")
            {
                this.data = "Phase Sequence";
            }
            if (obiscode == "0100600502FF")
            {
                this.data = "Voltage Sequence";
            }
            if (obiscode == "00005E5B0CFF")
            {
                this.data = "Meter Rating";
            }
            if (obiscode == "0000000100FF")
            {
                this.data = "BILLING PERIOD COUNTER";
            }
            if (obiscode == "0000000101FF")
            {
                this.data = "AVAILABLE BILLINGPERIOD";
            }
            if (obiscode == "BILLING PERIOD")
            {
                this.data = "0.0.0.1.2.255";
            }
            if (obiscode == "BILLING Date")
            {
                this.data = "0.0.0.1.2.255";
            }
            if (obiscode == "Load Limit Function Status")
            {
                this.data = "0.0.96.3.10.255";
            }
            if (obiscode == "Load Limit Value (kW)")
            {
                this.data = "0.0.17.0.0.255";
            }
            if (obiscode == "Real Time Clock (Date and Time)")
            {
                this.data = "0.0.1.0.0.255";
            }
            if (obiscode == "Cumulative Power ON Duration")
            {
                this.data = "0.0.94.91.14.255";
                // this.data = "Cumulative Power Failure Duration";
            }
            if (obiscode == "00000F0000FF")
            {
                this.data = "END BILLING PERIOD";
            }
            if (obiscode == "0000160000FF")
            {
                this.data = "IEC HDLC setup";
            }
            if (obiscode == "0000280000FF")
            {
                this.data = "CURRENT ASSOCIATION";
            }
            if (obiscode == "0000280002FF")
            {
                this.data = "ASSOCIATION LS";
            }
            if (obiscode == "CUMULATIVE TAMP COUNT")
            {
                this.data = "0.0.94.91.0.255";
            }
            if (obiscode == "Cumulative Power Failure Duration")
            {
                this.data = "0.0.94.91.8.255";
            }
            if (obiscode == "00005E5B09FF")
            {
                this.data = "METER TYPE";
            }
            if (obiscode == "00002A0000FF")
            {
                this.data = "Logical Device name";
            }
            if (obiscode == "MeterSerialNo")
            {
                this.data = "0.0.96.1.0.255";
            }
            if (obiscode == "0000600101FF")
            {
                this.data = "MeterDetail";
            }
            if (obiscode == "0000600104FF")
            {
                this.data = "MANUFACTURE YEAR";
            }
            if (obiscode == "0000600200FF")
            {
                this.data = "Cumulative Programming Count";
            }
            if (obiscode == "0000600700FF")
            {
                this.data = "Power Failures Count";
            }
            if (obiscode == "0000600B00FF")
            {
                this.data = "VOLTAGE TAMP PROFILE";
            }
            if (obiscode == "0000600B01FF")
            {
                this.data = "CURRENT TAMP EVENT";
            }
            if (obiscode == "0000600B02FF")
            {
                this.data = "POWER TAMPER EVENT";
            }
            if (obiscode == "0000600B03FF")
            {
                this.data = "TRANSACTION TAMP EVENT";
            }
            if (obiscode == "0000600B04FF")
            {
                this.data = "OTHER TAMPER EVENT";
            }
            if (obiscode == "0000600B05FF")
            {
                this.data = "NONROLLOVER TAMP EVENT";
            }
            if (obiscode == "0000636200FF")
            {
                this.data = "VOLTAGE TAMPER LOG";
            }
            if (obiscode == "0000636201FF")
            {
                this.data = "CURRENT TAMPER LOG";
            }
            if (obiscode == "0000636202FF")
            {
                this.data = "POWER TAMPER LOG";
            }
            if (obiscode == "0000636203FF")
            {
                this.data = "TRANSACTION TAMPER LOG";
            }
            if (obiscode == "0000636204FF")
            {
                this.data = "OTHER TAMPER LOG";
            }
            if (obiscode == "0000636205FF")
            {
                this.data = "NONROLLOVER TAMPER LOG";
            }
            if (obiscode == "0100000200FF")
            {
                this.data = "MeterVersion";
            }
            if (obiscode == "0100000402FF")
            {
                this.data = "CT RATIO";
            }
            if (obiscode == "0100000403FF")
            {
                this.data = "PT RATIO";
            }
            if (obiscode == "0100000800FF")
            {
                this.data = "Demand Period";
            }
            if (obiscode == "0100000804FF")
            {
                this.data = "Profile Period";
            }
            if (obiscode == "0100010700FF")
            {
                this.data = "Active Power (kW)";
            }
            if (obiscode == "Block energy Kvarh-lag")
            {
                this.data = "1.0.5.29.0.255";
            }
            if (obiscode == "Block energy Kvarh-lead")
            {
                this.data = "1.0.8.29.0.255";
            }
            if (obiscode == "Cumulative Energy kWh(I)")
            {
                this.data = "1.0.1.8.0.255";
            }
            if (obiscode == "Cumulative Energy kVAh(I)")
            {
                this.data = "1.0.9.8.0.255";
            }
            if (obiscode == "0100030700FF")
            {
                this.data = "Signed Reactive Power-kVAr(+Lag,-Lead)";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ1(I)")
            {
                this.data = "1.0.8.8.1.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ2(I)")
            {
                this.data = "1.0.8.8.2.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ3(I)")
            {
                this.data = "1.0.8.8.3.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ4(I)")
            {
                this.data = "1.0.8.8.4.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ5(I)")
            {
                this.data = "1.0.8.8.5.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ6(I)")
            {
                this.data = "1.0.8.8.6.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ7(I)")
            {
                this.data = "1.0.8.8.7.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ8(I)")
            {
                this.data = "1.0.8.8.8.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ1(E)")
            {
                this.data = "1.0.8.8.1.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ2(E)")
            {
                this.data = "1.0.8.8.2.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ3(E)")
            {
                this.data = "1.0.8.8.3.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ4(E)")
            {
                this.data = "1.0.8.8.4.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ5(E)")
            {
                this.data = "1.0.8.8.5.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ6(E)")
            {
                this.data = "1.0.8.8.6.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ7(E)")
            {
                this.data = "1.0.8.8.7.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ8(E)")
            {
                this.data = "1.0.8.8.8.255";
            }
            if (obiscode == "0100090700FF")
            {
                this.data = "Apparent Power(KVA)";
            }
            if (obiscode == "Cumulative Energy KVARH LAG(I)")
            {
                this.data = "1.0.5.8.0.255";
            }
            if (obiscode == "Cumulative Energy KVARH LEAD(I)")
            {
                this.data = "1.0.8.8.0.255";
            }
            if (obiscode == "Cumulative Energy KVARH LAG(E)")
            {
                this.data = "1.0.7.8.0.255";
            }
            if (obiscode == "Cumulative Energy KVARH LEAD(E)")
            {
                this.data = "1.0.6.8.0.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ1")
            {
                this.data = "1.0.5.8.1.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ2")
            {
                this.data = "1.0.5.8.2.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ3")
            {
                this.data = "1.0.5.8.3.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ4")
            {
                this.data = "1.0.5.8.4.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ5")
            {
                this.data = "1.0.5.8.5.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ6")
            {
                this.data = "1.0.5.8.6.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ7")
            {
                this.data = "1.0.5.8.7.255";
            }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ8")
            {
                this.data = "1.0.5.8.8.255";
            }
            if (obiscode == "01000E0700FF")
            {
                this.data = "INSTANT FREQUENCY";
            }
            if (obiscode == "Current Ir")
            {
                this.data = "1.0.31.7.0.255";
            }
            if (obiscode == "Voltage Vr")
            {
                this.data = "1.0.32.7.255";
            }
            if (obiscode == "01001F1B00FF")
            {
                this.data = "Avg CURRENT(Ir)";
            }
            if (obiscode == "0100201B00FF")
            {
                this.data = "Avg VOLTAGE(Vr)";
            }
            if (obiscode == "System Power Factor(R-phase)")
            {
                this.data = "1.0.33.7.0.255";
            }
            if (obiscode == "Current Iy")
            {
                this.data = "1.0.51.7.0.255";
            }
            if (obiscode == "Voltage Vy")
            {
                this.data = "1.0.52.7.0.255";
            }
            if (obiscode == "0100331B00FF")
            {
                this.data = "Avg CURRENT(Iy)";
            }
            if (obiscode == "0100341B00FF")
            {
                this.data = "Avg VOLTAGE(Vy)";
            }
            if (obiscode == "System Power Factor(Y-phase)")
            {
                this.data = "1.0.53.7.0.255";
            }
            if (obiscode == "Current Ib")
            {
                this.data = "1.0.71.7.0.255";
            }
            if (obiscode == "Voltage Vb")
            {
                this.data = "1.0.72.7.0.255";
            }
            if (obiscode == "0100471B00FF")
            {
                this.data = "Avg CURRENT(Ib)";
            }
            if (obiscode == "0100481B00FF")
            {
                this.data = "Avg VOLTAGE(Vb) ";
            }
            if (obiscode == "System Power Factor(B-phase)")
            {
                this.data = "1.0.73.7.0.255";
            }
            if (obiscode == "Average PF(I)")
            {
                this.data = "1.0.13.0.0.255";
            }
            if (obiscode == "Average PF(E)")
            {
                this.data = "1.0.13.0.128.255";
            }
            if (obiscode == "01005E5B00FF")
            {
                this.data = "Instantaneous profile";
            }
            if (obiscode == "01005E5B03FF")
            {
                this.data = "Instantaneous scaler profile";
            }
            if (obiscode == "01005E5B04FF")
            {
                this.data = "LOAD SURVEY SCALER";
            }
            if (obiscode == "01005E5B05FF")
            {
                this.data = "Day load PROFILE SCALER";
            }
            if (obiscode == "01005E5B06FF")
            {
                this.data = "BILLING SCALER";
            }
            if (obiscode == "01005E5B07FF")
            {
                this.data = "TAMPER SCALER";
            }
            if (obiscode == "0100620100FF")
            {
                this.data = "BILLING PROFILE";
            }
            if (obiscode == "0100630100FF")
            {
                this.data = "LOAD PROFILE";
            }
            if (obiscode == "0100630200FF")
            {
                this.data = "Day load PROFILE";
            }
            if (obiscode == "00000D0000FF")
            {
                this.data = "TOD Active";
            }
            if (obiscode == "0000280001FF")
            {
                this.data = "ASSOCIATION";
            }
            if (obiscode == "0000600102FF")
            {
                this.data = "DEVICE ID";
            }
            if (obiscode == "0000290000FF")
            {
                this.data = "SAP ASSIGNMENT";
            }
            if (obiscode == "Real Time Clock (Date and Time)")
            {
                this.data = "0.0.1.0.0.255";
            }
            if (obiscode == "Voltage")//Voltage
            {
                this.data = "1.0.12.7.0.255";
            }
            if (obiscode == "01000C1B00FF")
            {
                this.data = "Average Voltage";
            }
            if (obiscode == "Phase Current")//
            {
                this.data = "1.0.11.7.0.255";
            }
            if (obiscode == "Neutral Current")
            {
                this.data = "1.0.91.7.0.255";
            }
            if (obiscode == "Signed Power Factor")
            {
                this.data = "1.0.13.7.0.255";
            }
            if (obiscode == "Frequency")
            {
                this.data = "1.0.14.7.0.255";
            }
            if (obiscode == "Apparent power (kVA)")
            {
                this.data = "1.0.9.7.0.255";
            }
            if (obiscode == "R-Ph Apparent Power")
            {
                this.data = "1.0.29.7.0.255";
            }
            if (obiscode == "Y-Ph Apparent Power")
            {
                this.data = "1.0.49.7.0.255";
            }
            if (obiscode == "B-Ph Apparent Power")
            {
                this.data = "1.0.69.7.0.255";
            }
            if (obiscode == "R-Ph Active Power")
            {
                this.data = "1.0.21.7.0.255";
            }
            if (obiscode == "Y-Ph Active Power")
            {
                this.data = "1.0.41.7.0.255";
            }
            if (obiscode == "B-Ph Active Power")
            {
                this.data = "1.0.61.7.0.255";
            }
            if (obiscode == "R-Ph Reactive Power")
            {
                this.data = "1.0.23.7.0.255";
            }
            if (obiscode == "Y-Ph Reactive Power")
            {
                this.data = "1.0.43.7.0.255";
            }
            if (obiscode == "B-Ph Reactive Power")
            {
                this.data = "1.0.63.7.0.255";
            }
            if (obiscode == "Signed Reactive Power-kVAr(+Lag,-Lead)")
            {
                this.data = "1.0.3.7.0.255";
            }
            if (obiscode == "Billing Date")
            {
                this.data = "0.0.0.1.2.255";
            }
            if (obiscode == "Power Failures Count")
            {
                this.data = "0.0.96.7.0.255";
            }
            if (obiscode == "Active Power (kW)")
            {
                this.data = "1.0.1.7.0.255";
            }
            if (obiscode == "Cumulative Energy kWh(I)")
            {
                this.data = "1.0.1.8.0.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ1(I)")
            {
                this.data = "1.0.1.8.1.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ2(I)")
            {
                this.data = "1.0.1.8.2.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ3(I)")
            {
                this.data = "1.0.1.8.3.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ4(I)")
            {
                this.data = "1.0.1.8.4.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ5(I)")
            {
                this.data = "1.0.1.8.5.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ6(I)")
            {
                this.data = "1.0.1.8.6.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ7(I)")
            {
                this.data = "1.0.1.8.7.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ8(I)")
            {
                this.data = "1.0.1.8.8.255";
            }
            if (obiscode == "Cumulative Energy kVAh(I)")
            {
                this.data = "1.0.9.8.0.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ1(I)")
            {
                this.data = "1.0.9.8.1.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ2(I)")
            {
                this.data = "1.0.9.8.2.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ3(I)")
            {
                this.data = "1.0.9.8.3.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ4(I)")
            {
                this.data = "1.0.9.8.4.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ5(I)")
            {
                this.data = "1.0.9.8.5.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ6(I)")
            {
                this.data = "1.0.9.8.6.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ7(I)")
            {
                this.data = "1.0.9.8.7.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ8(I)")
            {
                this.data = "1.0.9.8.8.255";
            }
            if (obiscode == "Maximum Demand - kW(I)")
            {
                this.data = "1.0.1.6.0.255";
            }
            if (obiscode == "MD kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.0.255";
            }
            if (obiscode == "Maximum Demand kW-TZ1(I)")
            {
                this.data = "1.0.1.6.1.255";
            }
            if (obiscode == "MD TZ1kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.1.255";
            }
            if (obiscode == "Maximum Demand kW-TZ2(I)")
            {
                this.data = "1.0.1.6.2.255";
            }
            if (obiscode == "MD TZ2kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.2.255";
            }
            if (obiscode == "Maximum Demand kW-TZ3(I)")
            {
                this.data = "1.0.1.6.3.255";
            }
            if (obiscode == "MD TZ3kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.3.255";
            }
            if (obiscode == "Maximum Demand kW-TZ4(I)")
            {
                this.data = "1.0.1.6.4.255";
            }
            if (obiscode == "MD TZ4kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.4.255";
            }
            if (obiscode == "Maximum Demand kW-TZ5(I)")
            {
                this.data = "1.0.1.6.5.255";
            }
            if (obiscode == "MD TZ5kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.5.255";
            }
            if (obiscode == "Maximum Demand kW-TZ6(I)")
            {
                this.data = "1.0.1.6.6.255";
            }
            if (obiscode == "MD TZ6kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.6.255";
            }
            if (obiscode == "Maximum Demand kW-TZ7(I)")
            {
                this.data = "1.0.1.6.7.255";
            }
            if (obiscode == "MD TZ7kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.7.255";
            }
            if (obiscode == "Maximum Demand kW-TZ8(I)")
            {
                this.data = "1.0.1.6.8.255";
            }
            if (obiscode == "MD TZ8kW -Date & Time(I)")
            {
                this.data = "1.0.1.6.8.255";
            }
            if (obiscode == "Maximum Demand -  kVA(I)")
            {
                this.data = "1.0.9.6.0.255";
            }
            if (obiscode == "MD kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.0.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ1(I)")
            {
                this.data = "1.0.9.6.1.255";
            }
            if (obiscode == "MD TZ1kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.1.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ2(I)")
            {
                this.data = "1.0.9.6.2.255";
            }
            if (obiscode == "MD TZ2kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.2.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ3(I)")
            {
                this.data = "1.0.9.6.3.255";
            }
            if (obiscode == "MD TZ3kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.3.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ4(I)")
            {
                this.data = "1.0.9.6.4.255";
            }
            if (obiscode == "MD TZ4kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.4.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ5(I)")
            {
                this.data = "1.0.9.6.5.255";
            }
            if (obiscode == "MD TZ5kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.5.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ6(I)")
            {
                this.data = "1.0.9.6.6.255";
            }
            if (obiscode == "MD TZ6kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.6.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ7(I)")
            {
                this.data = "1.0.9.6.7.255";
            }
            if (obiscode == "MD TZ7kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.7.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ8(I)")
            {
                this.data = "1.0.9.6.8.255";
            }
            if (obiscode == "MD TZ8kVA  -Date & Time(I)")
            {
                this.data = "1.0.9.6.8.255";
            }
            if (obiscode == "Cumulative Energy kWh(E)")
            {
                this.data = "1.0.2.8.0.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ1(E)")
            {
                this.data = "1.0.2.8.1.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ2(E)")
            {
                this.data = "1.0.2.8.2.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ3(E)")
            {
                this.data = "1.0.2.8.3.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ4(E)")
            {
                this.data = "1.0.2.8.4.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ5(E)")
            {
                this.data = "1.0.2.8.5.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ6(E)")
            {
                this.data = "1.0.2.8.6.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ7(E)")
            {
                this.data = "1.0.2.8.7.255";
            }
            if (obiscode == "Cumulative Energy kWh-TZ8(E)")
            {
                this.data = "1.0.2.8.8.255";
            }
            if (obiscode == "Cumulative Energy kVAh(E)")
            {
                this.data = "1.0.10.8.0.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ1(E)")
            {
                this.data = "1.0.10.8.1.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ2(E)")
            {
                this.data = "1.0.10.8.2.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ3(E)")
            {
                this.data = "1.0.10.8.3.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ4(E)")
            {
                this.data = "1.0.10.8.4.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ5(E)")
            {
                this.data = "1.0.10.8.5.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ6(E)")
            {
                this.data = "1.0.10.8.6.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ7(E)")
            {
                this.data = "1.0.10.8.7.255";
            }
            if (obiscode == "Cumulative Energy kVAh-TZ8(E)")
            {
                this.data = "1.0.10.8.8.255";
            }
            if (obiscode == "Maximum Demand - kW(E)")
            {
                this.data = "1.0.2.6.0.255";
            }
            if (obiscode == "MD kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.0.255";
            }
            if (obiscode == "Maximum Demand kW-TZ1(E)")
            {
                this.data = "1.0.2.6.1.255";
            }
            if (obiscode == "MD TZ1kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.1.255";
            }
            if (obiscode == "Maximum Demand kW-TZ2(E)")
            {
                this.data = "1.0.2.6.2.255";
            }
            if (obiscode == "MD TZ2kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.2.255";
            }
            if (obiscode == "Maximum Demand kW-TZ3(E)")
            {
                this.data = "1.0.2.6.3.255";
            }
            if (obiscode == "MD TZ3kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.3.255";
            }
            if (obiscode == "Maximum Demand kW-TZ4(E)")
            {
                this.data = "1.0.2.6.4.255";
            }
            if (obiscode == "MD TZ4kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.4.255";
            }
            if (obiscode == "Maximum Demand kW-TZ5(E)")
            {
                this.data = "1.0.2.6.5.255";
            }
            if (obiscode == "MD TZ5kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.5.255";
            }
            if (obiscode == "Maximum Demand kW-TZ6(E)")
            {
                this.data = "1.0.2.6.6.255";
            }
            if (obiscode == "MD TZ6kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.6.255";
            }
            if (obiscode == "Maximum Demand kW-TZ7(E)")
            {
                this.data = "1.0.2.6.7.255";
            }
            if (obiscode == "MD TZ7kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.7.255";
            }
            if (obiscode == "Maximum Demand kW-TZ8(E)")
            {
                this.data = "1.0.2.6.8.255";
            }
            if (obiscode == "MD TZ8kW -Date & Time(E)")
            {
                this.data = "1.0.2.6.8.255";
            }
            if (obiscode == "Maximum Demand -  kVA(E)")
            {
                this.data = "1.0.10.6.0.255";
            }
            if (obiscode == "MD kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.0.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ1(E)")
            {
                this.data = "1.0.10.6.1.255";
            }
            if (obiscode == "MD TZ1kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.1.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ2(E)")
            {
                this.data = "1.0.10.6.2.255";
            }
            if (obiscode == "MD TZ2kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.2.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ3(E)")
            {
                this.data = "1.0.10.6.3.255";
            }
            if (obiscode == "MD TZ3kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.3.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ4(E)")
            {
                this.data = "1.0.10.6.4.255";
            }
            if (obiscode == "MD TZ4kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.4.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ5(E)")
            {
                this.data = "1.0.10.6.5.255";
            }
            if (obiscode == "MD TZ5kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.5.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ6(E)")
            {
                this.data = "1.0.10.6.6.255";
            }
            if (obiscode == "MD TZ6kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.6.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ7(E)")
            {
                this.data = "1.0.10.6.7.255";
            }
            if (obiscode == "MD TZ7kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.7.255";
            }
            if (obiscode == "Maximum Demand kVA-TZ8(E)")
            {
                this.data = "1.0.10.6.8.255";
            }
            if (obiscode == "MD TZ8kVA  -Date & Time(E)")
            {
                this.data = "1.0.10.6.8.255";
            }
            if (obiscode == "Rising Demand - kW(I)")
            {
                this.data = "1.0.1.4.0.255";
            }
            if (obiscode == "Rising Demand kW Time(I)")
            {
                this.data = "1.0.0.8.250.255";
            }
            if (obiscode == "Rising Demand - kW(E)")
            {
                this.data = "1.0.2.4.0.255";
            }
            if (obiscode == "Rising Demand kW Time(E)")
            {
                this.data = "1.0.0.8.250.255";
            }
            if (obiscode == "Rising Demand - kva(I)")
            {
                this.data = "1.0.9.4.0.255";
            }
            if (obiscode == "Rising Demand kva Time(I)")
            {
                this.data = "1.0.0.8.250.255";
            }
            if (obiscode == "Rising Demand - kva(E)")
            {
                this.data = "1.0.10.4.0.255";
            }
            if (obiscode == "Rising Demand kva Time(E)")
            {
                this.data = "1.0.0.8.250.255";
            }
            if (obiscode == "Cumulative Kw MD(I)")
            {
                this.data = "1.0.40.6.0.255";
            }
            if (obiscode == "Cumulative Kw MD(E)")
            {
                this.data = "1.0.41.6.0.255";
            }
            if (obiscode == "Cumulative Kva MD(I)")
            {
                this.data = "1.0.50.6.0.255";
            }
            if (obiscode == "Cumulative Kva MD(E)")
            {
                this.data = "1.0.51.6.0.255";
            }
            if (obiscode == "Cumulative Net kWh")
            {
                this.data = "1.0.16.8.0.255";
            }
            if (obiscode == "Cumulative Net kVAH")
            {
                this.data = "1.0.20.6.10.255";
            }
            if (obiscode == "00005E5B0EFF")
            {
                this.data = "POH";
            }
            if (obiscode == "Cumulative Tamper Count")
            {
                this.data = "0.0.94.91.0.255";
            }
            if (obiscode == "00005E5BFBFF")
            {
                this.data = "Monthly Tamper Count";
            }
            if (obiscode == "Cumulative Billing Count")
            {
                this.data = "0.0.0.1.0.255";
            }
            if (obiscode == "Cumulative Programming Count")
            {
                this.data = "0.0.96.2.0.255";
            }
            if (obiscode == "0100011D00FF")
            {
                this.data = "Block Kwh";
            }
            if (obiscode == "0100091D00FF")
            {
                this.data = "Block Kvah";
            }
            if (obiscode == "Average Power Factor for Billing Period")
            {
                this.data = "1.0.13.0.0.255";
            }
            if (obiscode == "Average PF for Billing Period Export")
            {
                this.data = "1.0.13.0.128.255";
            }
            if (obiscode == "01005E5B0EFF")
            {
                this.data = "Active ccurrent";
            }
            if (obiscode == "Total power on time")
            {
                this.data = "0.0.94.91.13.255";
            }
            if (obiscode == "00000F0000FF")
            {
                this.data = "Billday";
            }
            if (obiscode == "POH(RPh)")
            {
                this.data = "0.0.94.91.252.255";
            }
            if (obiscode == "POH(YPh)")
            {
                this.data = "0.0.94.91.253.255";
            }
            if (obiscode == "POH(BPh)")
            {
                this.data = "0.0.94.91.254.255";
            }
            if (obiscode == "MinVolatge")
            {
                this.data = "1.0.12.254.0.255";
            }
            if (obiscode == "Reset Billing Period")
            {
                this.data = "0.0.96.7.128.255";
            }
            if (obiscode == "Reset Mode")
            {
                this.data = "0.0.96.50.9.255";
            }
            if (obiscode == "Billing Power On Duration")
            {
                this.data = "0.0.94.91.13.255";
            }
        }
        //public void ObisCodeunit(string obiscode)
        //{
        //    data = "";
        //    if (obiscode == "Category")
        //    { data = "0.0.94.91.11.255"; }
        //    if (obiscode == "selfDiagnostic")
        //    { data = "1.0.96.5.0.255"; }
        //    if (obiscode == "Phase Sequence")
        //    { data = "1.0.96.5.1.255"; }
        //    if (obiscode == "Voltage Sequence")
        //    { data = "1.0.96.5.2.255"; }
        //    if (obiscode == "Meter Rating")
        //    { data = "0.0.94.91.12.255"; }
        //    if (obiscode == "BILLING PERIOD COUNTER")
        //    { data = "0.0.0.1.0.255"; }
        //    if (obiscode == "AVAILABLE BILLINGPERIOD")
        //    { data = "0.0.0.1.1.255"; }

        //    if (obiscode == "BILLING PERIOD")
        //    { data = "0.0.0.1.2.255"; }  ///
        //    if (obiscode == "BILLING Date")
        //    { data = "0.0.0.1.2.255"; }
        //    if (obiscode == "0000010000FF")
        //    { data = "Real Time Clock (Date and Time)"; }

        //    //if (obiscode == "00000d0000ff")
        //    //{ data = "ACTIVITY CALENDER"; }

        //    if (obiscode == "END BILLING PERIOD")
        //    { data = "0.0.15.0.0.255"; }

        //    if (obiscode == "IEC HDLC setup")
        //    { data = "0.0.22.0.0.255"; }

        //    if (obiscode == "CURRENT ASSOCIATION")
        //    { data = "0.0.40.0.0.255"; }

        //    if (obiscode == "ASSOCIATION LS")
        //    { data = "0.0.40.0.2.255"; }

        //    //if (obiscode == "00002a0000ff")
        //    //{ data = "CL DEVICE NAME"; }

        //    if (obiscode == "CUMULATIVE TAMP COUNT")
        //    { data = "0.0.94.91.0.255"; }

        //    if (obiscode == "POWER FAILURE DURATION")
        //    { data = "0.0.94.91.8.255"; }

        //    if (obiscode == "METER TYPE")
        //    { data = "0.0.94.91.9.255"; }
        //    if (obiscode == "Logical Device name")
        //    //   { data = "METER Make"; }
        //    { data = "0.0.42.0.0.255"; }
        //    if (obiscode == "MeterSerialNo")
        //    { data = "0.0.96.1.0.255"; }

        //    if (obiscode == "MeterDetail")
        //    { data = "0.0.96.1.1.255"; }

        //    if (obiscode == "MANUFACTURE YEAR")
        //    { data = "0.0.96.1.4.255"; }

        //    if (obiscode == "PROGRAMING COUNT")
        //    { data = "0.0.96.2.0.255"; }
        //    if (obiscode == "POWER FAILURES COUNT 3P")
        //    { data = "0.0.96.7.0.255"; }
        //    if (obiscode == "VOLTAGE TAMP PROFILE")
        //    { data = "0.0.96.11.0.255"; }
        //    if (obiscode == "CURRENT TAMP EVENT")
        //    { data = "0.0.96.11.1.255"; }
        //    if (obiscode == "POWER TAMPER EVENT")
        //    { data = "0.0.96.11.2.255"; }
        //    if (obiscode == "TRANSACTION TAMP EVENT")
        //    { data = "0.0.96.11.3.255"; }
        //    if (obiscode == "OTHER TAMPER EVENT")
        //    { data = "0.0.96.11.4.255"; }
        //    if (obiscode == "NONROLLOVER TAMP EVENT")
        //    { data = "0.0.96.11.5.255"; }
        //    if (obiscode == "0000636200FF")
        //    { data = "VOLTAGE TAMPER LOG"; }
        //    if (obiscode == "0000636201FF")
        //    { data = "CURRENT TAMPER LOG"; }
        //    if (obiscode == "0000636202FF")
        //    { data = "POWER TAMPER LOG"; }
        //    if (obiscode == "0000636203FF")
        //    { data = "TRANSACTION TAMPER LOG"; }
        //    if (obiscode == "0000636204FF")
        //    { data = "OTHER TAMPER LOG"; }
        //    if (obiscode == "0000636205FF")
        //    { data = "NONROLLOVER TAMPER LOG"; }

        //    if (obiscode == "MeterVersion")
        //    { data = "1.0.0.2.0.255"; }
        //    if (obiscode == "CT RATIO")
        //    { data = "1.0.0.4.2.255"; }
        //    if (obiscode == "PT RATIO")
        //    { data = "1.0.0.4.3.255"; }
        //    if (obiscode == "Demand Period")
        //    { data = "1.0.0.8.0.255"; }
        //    if (obiscode == "Profile Period")
        //    { data = "1.0.0.8.4.255"; }
        //    if (obiscode == "Active Power (kW)")
        //    { data = "1.0.1.7.0.255"; }

        //    if (obiscode == "Block energy Kvarh-lag")  ///
        //    { data = "1.0.5.29.0.255"; }
        //    if (obiscode == "Block energy Kvarh-lead")///
        //    { data = "1.0.8.29.0.255"; }

        //    if (obiscode == "Cumulative Energy kWh")//
        //    { data = "1.0.1.8.0.255"; }
        //    if (obiscode == "Cumulative Energy kVAh")//
        //    { data = "1.0.9.8.0.255"; }
        //    if (obiscode == "0100030700FF")
        //    { data = "REACTIVE POWER(Kvar)"; }

        //    if (obiscode == "CUMM ENERGY KVARH LEAD")//
        //    { data = "1.0.8.8.0.255"; }
        //    if (obiscode == "APPARENT POWER(KVA)")
        //    { data = "1.0.9.7.0.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG")//
        //    { data = "1.0.5.8.0.255"; }
        //    //if (obiscode == "01000D0700FF")
        //    //{ data = "INSTANT 3-PHASE PF"; }
        //    if (obiscode == "INSTANT FREQUENCY")
        //    { data = "1.0.14.7.0.255"; }
        //    if (obiscode == "CURRENT(Ir)")
        //    { data = "1.0.31.7.0.255"; }
        //    if (obiscode == "VOLTAGE(Vr)")
        //    { data = "1.0.32.7.0.255"; }
        //    if (obiscode == "Avg CURRENT(Ir)")
        //    { data = "1.0.31.27.0.255"; }
        //    if (obiscode == "Avg VOLTAGE(Vr)")
        //    { data = "1.0.32.27.0.255"; }
        //    if (obiscode == "SIGNED PF(R-PHASE)")
        //    { data = "1.0.33.7.0.255"; }
        //    if (obiscode == "CURRENT(Iy)")
        //    { data = "1.0.51.7.0.255"; }
        //    if (obiscode == "VOLTAGE(Vy)")
        //    { data = "1.0.52.7.0.255"; }
        //    if (obiscode == "Avg CURRENT(Iy)")
        //    { data = "1.0.51.27.0.255"; }
        //    if (obiscode == "Avg VOLTAGE(Vy)")
        //    { data = "1.0.52.27.00.255"; }
        //    if (obiscode == "SIGNED PF(Y-PHASE)")
        //    { data = "1.0.53.7.0.255"; }
        //    if (obiscode == "CURRENT(Ib)")
        //    { data = "1.0.71.7.0.255"; }
        //    if (obiscode == "VOLTAGE(Vb)")
        //    { data = "1.0.72.7.0.255"; }
        //    if (obiscode == "Avg CURRENT(Ib)")
        //    { data = "1.0.71.27.0.255"; }
        //    if (obiscode == "Avg VOLTAGE(Vb)")
        //    { data = "1.0.72.27.0.255"; }
        //    if (obiscode == "SIGNED PF(B-PHASE)")
        //    { data = "1.0.73.7.0.255"; }

        //    if (obiscode == "Instantaneous profile")
        //    { data = "1.0.94.91.0.255"; }
        //    if (obiscode == "Instantaneous scaler profile")
        //    { data = "1.0.94.91.3.255"; }
        //    if (obiscode == "LOAD SURVEY SCALER")
        //    { data = "1.0.94.91.4.255"; }
        //    if (obiscode == "Day load PROFILE SCALER")
        //    { data = "1.0.94.91.5.255"; }
        //    if (obiscode == "01005E5B06FF")
        //    { data = "BILLING SCALER"; }
        //    if (obiscode == "01005E5B07FF")
        //    { data = "TAMPER SCALER"; }
        //    if (obiscode == "0100620100FF")
        //    { data = "BILLING PROFILE"; }
        //    if (obiscode == "0100630100FF")
        //    { data = "LOAD PROFILE"; }
        //    if (obiscode == "0100630200FF")
        //    { data = "Day load PROFILE"; }
        //    if (obiscode == "00000D0000FF")
        //    { data = "TOD Active"; }
        //    if (obiscode == "0000280001FF")
        //    { data = "ASSOCIATION"; }
        //    if (obiscode == "DEVICE ID")
        //    { data = "0.0.96.1.2.255"; }
        //    if (obiscode == "Push ID")
        //    { data = "0.0.25.9.1.255"; }
        //    if (obiscode == "0000290000FF")
        //    { data = "SAP ASSIGNMENT"; }
        //    if (obiscode == "Real Time Clock (Date and Time)")
        //    { data = "0.0.1.0.0.255"; }
        //    if (obiscode == "Phase Voltage")
        //    { data = "1.0.12.7.0.255"; }
        //    if (obiscode == "Average Voltage")
        //    { data = "1.0.193.176.255"; }


        //    if (obiscode == "Phase Current")
        //    { data = "1.0.11.7.0.255"; }
        //    if (obiscode == "Neutral Current")
        //    { data = "1.0.91.0.0.255"; }
        //    if (obiscode == "Power Factor")
        //    { data = "1.0.13.7.0.255"; }
        //    if (obiscode == "Frequency")
        //    { data = "1.0.14.7.0.255"; }
        //    if (obiscode == "Apparent Power")
        //    { data = "1.0.9.7.0.255"; }
        //    if (obiscode == "Active Power")
        //    { data = "1.0.1.7.0.255"; }
        //    if (obiscode == "Cum kWh (Import)")
        //    { data = "1.0.1.8.0.255"; }
        //    if (obiscode == "Cumulative Energy kWh-TZ1")
        //    { data = "1.0.1.8.1.255"; }
        //    if (obiscode == "Cumulative Energy kWh-TZ2")
        //    { data = "1.0.1.8.2.255"; }
        //    if (obiscode == "Cumulative Energy kWh-TZ3")
        //    { data = "1.0.1.8.3.255"; }
        //    if (obiscode == "Cumulative Energy kWh-TZ4")
        //    { data = "1.0.1.8.4.255"; }
        //    if (obiscode == "Cumulative Energy kWh-TZ5")
        //    { data = "1.0.1.8.5.255"; }
        //    if (obiscode == "Cumulative Energy kWh-TZ6")
        //    { data = "1.0.1.8.6.255"; }
        //    if (obiscode == "Cumulative Energy kWh-TZ7")
        //    { data = "1.0.1.8.7.255"; }
        //    if (obiscode == "Cumulative Energy kWh-TZ8")
        //    { data = "1.0.1.8.8.255"; }
        //    if (obiscode == "Cum kVAh (Import)")
        //    { data = "1.0.9.8.0.255"; }
        //    if (obiscode == "Cumulative Energy kVAh-TZ1")
        //    { data = "1.0.9.8.1.255"; }
        //    if (obiscode == "Cumulative Energy kVAh-TZ2")
        //    { data = "1.0.9.8.2.255"; }
        //    if (obiscode == "Cumulative Energy kVAh-TZ3")
        //    { data = "1.0.9.8.3.255"; }
        //    if (obiscode == "Cumulative Energy kVAh-TZ4")
        //    { data = "1.0.9.8.4.255"; }
        //    if (obiscode == "Cumulative Energy kVAh-TZ5")
        //    { data = "1.0.9.8.5.255"; }
        //    if (obiscode == "Cumulative Energy kVAh-TZ6")
        //    { data = "1.0.9.8.6.255"; }
        //    if (obiscode == "Cumulative Energy kVAh-TZ7")
        //    { data = "1.0.9.8.7.255"; }
        //    if (obiscode == "Cumulative Energy kVAh-TZ8")
        //    { data = "1.0.9.8.8.255"; }
        //    if (obiscode == "Maximum Demand - kW")
        //    { data = "1.0.1.6.0.255"; }
        //    if (obiscode == "MD kW")
        //    { data = "1.0.1.6.0.255"; }
        //    if (obiscode == "Maximum Demand kW-TZ1")
        //    { data = "1.0.1.6.1.255"; }
        //    if (obiscode == "MD TZ1kW -Date & Time")
        //    { data = "1.0.1.6.1.255"; }
        //    if (obiscode == "Maximum Demand kW-TZ2")
        //    { data = "1.0.1.6.2.255"; }
        //    if (obiscode == "MD TZ2kW -Date & Time")
        //    { data = "1.0.1.6.2.255"; }
        //    if (obiscode == "Maximum Demand kW-TZ3")
        //    { data = "1.0.1.6.3.255"; }
        //    if (obiscode == "MD TZ3kW -Date & Time")
        //    { data = "1.0.1.6.3.255"; }
        //    if (obiscode == "Maximum Demand kW-TZ4")
        //    { data = "1.0.1.6.4.255"; }
        //    if (obiscode == "MD TZ4kW -Date & Time")
        //    { data = "1.0.1.6.4.255"; }
        //    if (obiscode == "Maximum Demand kW-TZ5")
        //    { data = "1.0.1.6.5.255"; }
        //    if (obiscode == "MD TZ5kW -Date & Time")
        //    { data = "1.0.1.6.5.255"; }
        //    if (obiscode == "Maximum Demand kW-TZ6")
        //    { data = "1.0.1.6.6.255"; }
        //    if (obiscode == "MD TZ6kW -Date & Time")
        //    { data = "1.0.1.6.6.255"; }
        //    if (obiscode == "Maximum Demand kW-TZ7")
        //    { data = "1.0.1.6.7.255"; }
        //    if (obiscode == "MD TZ7kW -Date & Time")
        //    { data = "1.0.1.6.7.255"; }
        //    if (obiscode == "Maximum Demand kW-TZ8")
        //    { data = "1.0.1.6.8.255"; }
        //    if (obiscode == "MD TZ8kW -Date & Time")
        //    { data = "1.0.1.6.8.255"; }
        //    if (obiscode == "Maximum Demand -  kVA")
        //    { data = "1.0.9.6.0.255"; }
        //    if (obiscode == "MD kVA")
        //    { data = "1.0.9.6.0.255"; }

        //    if (obiscode == "Maximum Demand kVA-TZ1")
        //    { data = "1.0.9.6.1.255"; }
        //    if (obiscode == "MD TZ1kVA  -Date & Time")
        //    { data = "1.0.9.6.1.255"; }
        //    if (obiscode == "Maximum Demand kVA-TZ2")
        //    { data = "1.0.9.6.2.255"; }
        //    if (obiscode == "MD TZ2kVA  -Date & Time")
        //    { data = "1.0.9.6.2.255"; }
        //    if (obiscode == "Maximum Demand kVA-TZ3")
        //    { data = "1.0.9.6.3.255"; }
        //    if (obiscode == "MD TZ3kVA  -Date & Time")
        //    { data = "1.0.9.6.3.255"; }
        //    if (obiscode == "Maximum Demand kVA-TZ4")
        //    { data = "1.0.9.6.4.255"; }
        //    if (obiscode == "MD TZ4kVA  -Date & Time")
        //    { data = "1.0.9.6.4.255"; }
        //    if (obiscode == "Maximum Demand kVA-TZ5")
        //    { data = "1.0.9.6.5.255"; }
        //    if (obiscode == "MD TZ5kVA  -Date & Time")
        //    { data = "1.0.9.6.5.255"; }
        //    if (obiscode == "Maximum Demand kVA-TZ6")
        //    { data = "1.0.9.6.6.255"; }
        //    if (obiscode == "MD TZ6kVA  -Date & Time")
        //    { data = "1.0.9.6.6.255"; }
        //    if (obiscode == "Maximum Demand kVA-TZ7")
        //    { data = "1.0.9.6.7.255"; }
        //    if (obiscode == "MD TZ7kVA  -Date & Time")
        //    { data = "1.0.9.6.7.255"; }
        //    if (obiscode == "Maximum Demand kVA-TZ8")
        //    { data = "1.0.9.6.8.255"; }
        //    if (obiscode == "MD TZ8kVA  -Date & Time")
        //    { data = "1.0.9.6.8.255"; }

        //    if (obiscode == "Cumulative Power ON Duration")
        //    { data = "0.0.94.91.14.255"; }
        //    // if (obiscode == "Tamper Count")
        //    // { data = "0.0.254.251.0.255"; }//
        //    if (obiscode == "Cumulative Tamper Count")
        //    { data = "0.0.94.91.0.255"; }//
        //    if (obiscode == "Monthly Tamper Count")
        //    { data = "0.0.94.91.251.255"; }
        //    if (obiscode == "Billing Period Counter")
        //    { data = "0.0.0.1.0.255"; }
        //    if (obiscode == "Cumulative Programming Count")
        //    { data = "0.0.96.2.0.255"; }
        //    if (obiscode == "Block Kwh")
        //    { data = "1.0.1.29.0.255"; }
        //    if (obiscode == "Block Kvah")
        //    { data = "1.0.9.29.0.255"; }
        //    if (obiscode == "BP Average power factor")//
        //    { data = "1.0.13.0.0.255"; }
        //    if (obiscode == "Active ccurrent")
        //    { data = "1.0.94.91.14.255"; }
        //    if (obiscode == "Total power on time")//
        //    { data = "0.0.94.91.13.255"; }
        //    if (obiscode == "Billday")
        //    { data = "0.0.15.0.0.255"; }
        //    if (obiscode == "POH(RPh)")//
        //    { data = "0.0.94.91.252.255"; }
        //    if (obiscode == "POH")//
        //    { data = "0.0.94.91.14.255"; }
        //    if (obiscode == "POH(YPh)")//
        //    { data = "0.0.94.91.253.255"; }
        //    if (obiscode == "POH(BPh)")//
        //    { data = "0.0.94.91.254.255"; }
        //    if (obiscode == "MinVolatge")//
        //    { data = "1.0.12.254.0.255"; }
        //    if (obiscode == "Cumulative Earth kWh")
        //    { data = "1.0.96.5.3.255"; }//0100600503FF
        //    if (obiscode == "Cumulative Reverse kWh")//
        //    { data = "1.0.96.5.4.255"; }
        //    if (obiscode == "Cumulative Neutral Loss kWh")//
        //    { data = "1.0.96.5.5.255"; }
        //    if (obiscode == "Load Limit Value in kW")
        //    { data = "0.0.17.0.0.255"; }
        //    if (obiscode == "Load limit Function Status")
        //    { data = "0.0.96.31.0.255"; }
        //    if (obiscode == "Cum kWh (Export)")
        //    { data = "1.0.2.8.0.255"; }
        //    if (obiscode == "Cum kVAh (Export)")
        //    { data = "1.0.10.8.0.255"; }
        //    //if (obiscode == "Cumulative Energy kVAh-Import")
        //    //{ data = "1.0.9.8.0.255"; }
        //    //if (obiscode == "Cumulative Energy kWh-Import")
        //    //{ data = "1.0.1.8.0.255"; }
        //    if (obiscode == "Cumulative Energy kvarh-Q1")
        //    { data = "1.0.5.8.0.255"; }
        //    if (obiscode == "Cumulative Energy kvarh-Q2")
        //    { data = "1.0.6.8.0.255"; }
        //    if (obiscode == "Cumulative Energy kvarh-Q3")
        //    { data = "1.0.7.8.0.255"; }
        //    if (obiscode == "Cumulative Energy kvarh-Q4")
        //    { data = "1.0.8.8.0.255"; }

        //}
        string[] ExtractedData = new string[0];
        string[] chars = new string[] { "," };
        TcpClient tc;
        TcpListener tl = new TcpListener(IPAddress.IPv6Any, 4059);
        TcpClient tcpclnt = new TcpClient(AddressFamily.InterNetworkV6);
        bool listendata = false;
        Socket ts;
        string clidd;
        string selectport;
        bool checksrn;
        bool checkcosem;
        bool checkdis;
        Socket s;
        byte[] recivbuf = new byte[1000];
        byte[] b = new byte[100];
        byte[] send = new byte[0];
        byte[] cmd1 = new byte[0];
        bool GSMCH = false;
        StringBuilder sb = new StringBuilder();
        string vl = "";
        // tcpclnt = new TcpClient(AddressFamily.InterNetworkV6);
        // ts = new Socket(IPAddress.IPv6Any, 4059);
        //  tl = new TcpListener(IPAddress.IPv6Any, 4059);
        DataTable dt11 = new DataTable();
        string evtt = "";
        void ListenData()
        {
            
            tl.Start();

            newline = true; 

            StrInTextBox = "Server Start Listening";


            this.Invoke(new EventHandler(DisplayText));
            //   while (!listendata)
            //  {
            Buffer1 = new string[0];

            int bytes1 = 0;
            bool dwnldsuccess = true;
            try
            {
                tcpclnt = tl.AcceptTcpClient();
                if (tcpclnt.Connected == true)
                {
                    string[] rcvArray1 = new string[0];
                    string[] raes1 = new string[0];
                    Array.Clear(recivbuf, 0, recivbuf.Length);
                    try
                    {
                        tcpclnt.Client.ReceiveTimeout = 15000;
                        Buffer7 = new string[0];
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
                                Array.Resize(ref raes1, raes1.Length + 1);
                                raes1[raes1.Length - 1] = data;
                            }
                        }
                        if (rcvArray1.Length != 0 && dwnldsuccess == true)
                        {


                            string chckdata = "";
                            string enformat = "";
                            string hexValue = "";
                            string chlastdata = "";

                            Int32 lenn = (Int32.Parse(rcvArray1[7], NumberStyles.HexNumber));
                            try
                            {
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
                                    if (success1 == true)
                                    {
                                        //Debug.WriteLine(glob.LastErrorText);
                                        //return;



                                        int status = glob.UnlockStatus;


                                        Chilkat.Crypt2 crypt = new Chilkat.Crypt2();
                                        // Set the encryption algorithm to "AES"	
                                        crypt.CryptAlgorithm = "aes";
                                        // Indicate that the Galois/Counter Mode (GCM) should be used:
                                        crypt.CipherMode = "gcm";
                                        // KeyLength may be 128, 192, 256
                                        crypt.KeyLength = 128;
                                        // This is the 128-bit AES secret key (in hex format)
                                        string K = hexek;
                                        IV = IV + hexValue;///ALL

                                        string AAD = enformat + hexek;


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
                                        DataFieldName = "Push ID";

                                        ConvertForAllDatatype(DataFieldName);
                                        if (DataFieldName == "Push ID")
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
                                            //  dataAscii = "0.0.25.9.1.255";
                                        }
                                        if (dataAscii == "00.00.19.09.00.FF.")
                                        {
                                            txttime = "";
                                            String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                                            PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                                            txttime = PCDownloadingDate;
                                            dt11 = new DataTable();


                                            dt11.Columns.Add("Parameter");

                                            dt11.Columns.Add("OBIS");
                                            dt11.Columns.Add("Value");


                                            DataRow dt11row = dt11.NewRow();


                                            // string[] param = new string[] { "DeviceID", "PUShID", "Real Time Clock (Date and Time)", "Voltage", "Phase Current", "Neutral Current", "Power Factor", "Frequency", "Apparent power", "Active power", "Cumulative Energy kWh", "Cumulative Energy kvah", "Cumulative MD" };

                                            int buf8 = 0;
                                            string serialno = "";
                                            float ValueToUpdate1;
                                            string srhelp = @"C:\AEWBCS\Terra_V1.0.1\list.txt";
                                            param = File.ReadAllLines(srhelp);
                                            for (int i = 1; i < Buffer1.Length; i++)
                                            {
                                                dt11row = dt11.NewRow();
                                                dataAscii = "";
                                                FieldData = Buffer1[i];
                                                //
                                                string[] pr = new string[0];
                                                string[] prm = param[buf8].Split('$');
                                                if (prm[0] != "Cum kWh (Import)" && prm[0] != "Cum kVAh (Import)" && prm[0] != "Cum kWh (Export)" && prm[0] != "Cum kVAh (Export)")
                                                {
                                                    pr = prm[0].Split('(');
                                                    DataFieldName = pr[0].Trim();
                                                }
                                                else
                                                {
                                                    DataFieldName = prm[0].Trim();
                                                }



                                                //  DataFieldName = param[buf8];
                                                //   DataFieldName = prm[0];
                                                ObisCodeunit(DataFieldName);
                                                ConvertForAllDatatype(DataFieldName);
                                                if (pr.Length == 2)
                                                {
                                                    DataFieldName = DataFieldName + " " + "(" + pr[1];
                                                }
                                                else
                                                {

                                                }

                                                if (DataFieldName == "Push ID")
                                                {
                                                    dataAscii = "";
                                                    logicalnm = "";
                                                    string dtypeobsis = FieldData.Substring(0, 2);
                                                    obslen = 0;

                                                    for (int h = 1; h <= 6; h++)
                                                    {
                                                        string vl = (FieldData.Substring(obslen, 2));
                                                        if (vl == "00")
                                                        {

                                                        }
                                                        obb = obb + vl;
                                                        logicalnm = logicalnm + vl + ".";
                                                        obslen = obslen + 2;
                                                    }
                                                    dataAscii = logicalnm;
                                                    dataAscii = "0.0.25.9.1.255";
                                                }
                                                // Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                                //  Buffer7[Buffer7.Length - 1] = dataAscii;

                                                if (prm[1] == "0")
                                                {

                                                    //        float ByteValueInDec = Int64.Parse(dataAscii);

                                                    //            ValueToUpdate1 = ByteValueInDec / 1000;
                                                    //            dataAscii = ValueToUpdate1.ToString();
                                                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                                    Buffer7[Buffer7.Length - 1] = dataAscii;


                                                }
                                                if (prm[1] == "1")
                                                {

                                                    float ByteValueInDec = Int64.Parse(dataAscii);

                                                    ValueToUpdate1 = ByteValueInDec / 10;
                                                    dataAscii = ValueToUpdate1.ToString();
                                                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                                    Buffer7[Buffer7.Length - 1] = dataAscii;

                                                }
                                                if (prm[1] == "2")
                                                {
                                                    //   vll = (Int32.Parse(vll) / 100).ToString();
                                                    float ByteValueInDec = Int64.Parse(dataAscii);

                                                    ValueToUpdate1 = ByteValueInDec / 100;
                                                    dataAscii = ValueToUpdate1.ToString();
                                                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                                    Buffer7[Buffer7.Length - 1] = dataAscii;

                                                }
                                                if (prm[1] == "3")
                                                {
                                                    //   vll = (Int32.Parse(vll) / 1000).ToString();
                                                    float ByteValueInDec = Int64.Parse(dataAscii);

                                                    ValueToUpdate1 = ByteValueInDec / 1000;
                                                    dataAscii = ValueToUpdate1.ToString();
                                                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                                    Buffer7[Buffer7.Length - 1] = dataAscii;

                                                }
                                                if (prm[1] == "4")
                                                {
                                                    //   vll = (Int32.Parse(vll) / 1000).ToString();
                                                    float ByteValueInDec = Int64.Parse(dataAscii);

                                                    ValueToUpdate1 = ByteValueInDec / 10000;
                                                    dataAscii = ValueToUpdate1.ToString();
                                                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                                    Buffer7[Buffer7.Length - 1] = dataAscii;

                                                }
                                                if (prm[1] == "5")
                                                {
                                                    //   vll = (Int32.Parse(vll) / 1000).ToString();
                                                    float ByteValueInDec = Int64.Parse(dataAscii);

                                                    ValueToUpdate1 = ByteValueInDec / 100000;
                                                    dataAscii = ValueToUpdate1.ToString();
                                                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                                    Buffer7[Buffer7.Length - 1] = dataAscii;

                                                }
                                                if (DataFieldName == "Device ID")
                                                {

                                                    data = "0.0.96.1.2.255";
                                                }
                                                dt11row["Parameter"] = DataFieldName;
                                                dt11row["OBIS"] = data;
                                                dt11row["Value"] = dataAscii;



                                                dt11.Rows.Add(dt11row.ItemArray);
                                                //   dataGridView1.Rows.Add(DataFieldName + "  ", data, dataAscii);
                                                buf8++;
                                            }
                                            //  con.Close();
                                            newline = true;
                                            datafinish = true;
                                            evtt = "P";
                                           // String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                                           // PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                                            StrInTextBox = serialno + "  " + "PUSH frame  - ...(OK)" + "   " + txttime;
                                            if (StrInTextBox == "Received UA frame  - ...(OK)")
                                            {


                                                //  textBox2.ForeColor = Color.Red;

                                            }
                                            checksrn = true;

                                            this.Invoke(new EventHandler(DisplayText));

                                            newline = true;

                                            bytes1 = rcvArray1.Length;
                                            StrInTextBox = "";

                                            string[] comBuffer1 = new string[bytes1];

                                            Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                                            //for (int r = 0; r < comBuffer1.Length; r++)
                                            //{
                                            //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                                            //}
                                            // textBox2.ForeColor = Color.Red;

                                            //this.Invoke(new EventHandler(DisplayText));
                                        }
                                        else if (dataAscii == "00.04.19.09.00.FF.")
                                        {
                                            txttime = "";
                                            String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                                            PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                                            txttime = PCDownloadingDate;
                                            dt11 = new DataTable();


                                            dt11.Columns.Add("Parameter");
                                            dt11.Columns.Add("OBIS");
                                            dt11.Columns.Add("DATA");


                                            DataRow dt11row = dt11.NewRow();


                                            string[] param = new string[] { "Device ID", "Push ID", "Real Time Clock (Date and Time)", "ESW" };
                                            int buf8 = 0;
                                            string serialno = "";

                                            for (int i = 1; i < Buffer1.Length; i++)
                                            {

                                                dataAscii = "";
                                                FieldData = Buffer1[i];
                                                DataFieldName = param[buf8];
                                                ObisCodeunit(obb);
                                                ConvertForAllDatatype(DataFieldName);

                                                if (DataFieldName == "Push ID")
                                                {
                                                    dataAscii = "";
                                                    logicalnm = "";
                                                    string dtypeobsis = FieldData.Substring(0, 2);
                                                    obslen = 0;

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
                                                    dataAscii = "0.0.25.9.1.255";
                                                    // dataGridView1.Rows.Add(DataFieldName + "  ", data, dataAscii);
                                                    dt11row = dt11.NewRow();
                                                    dt11row["Parameter"] = DataFieldName;
                                                    dt11row["OBIS"] = dataAscii;
                                                    dt11row["DATA"] = dataAscii;



                                                    dt11.Rows.Add(dt11row.ItemArray);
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

                                                    string tampers = "";

                                                    if (dataAscii.Length == 128)
                                                    {

                                                        if (dataAscii.Substring(0, 1) == "1")
                                                        {

                                                            DataFieldName = "R-Phase Voltage Missing";
                                                            vl = "Occur";
                                                            // dataGridView1.Rows.Add(DataFieldName + "  ", data, vl);
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(1, 1) == "1")
                                                        {
                                                            DataFieldName = "Y-Phase Voltage Missing";
                                                            vl = "Occur";
                                                            //  dataGridView1.Rows.Add(DataFieldName + "  ", data, vl);

                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;



                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(2, 1) == "1")
                                                        {
                                                            DataFieldName = "B-Phase Voltage Missing";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(3, 1) == "1")
                                                        {
                                                            DataFieldName = "Over Voltage";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(4, 1) == "1")
                                                        {
                                                            DataFieldName = "Low Voltage";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(5, 1) == "1")
                                                        {
                                                            DataFieldName = "Voltage unbalance";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(6, 1) == "1")
                                                        {
                                                            DataFieldName = "R-Phase Current Reverse";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(7, 1) == "1")
                                                        {
                                                            DataFieldName = "Y-Phase Current Reverse";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(8, 1) == "1")
                                                        {
                                                            DataFieldName = "B-Phase Current Reverse";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(9, 1) == "1")
                                                        {
                                                            DataFieldName = "Current unbalance";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(10, 1) == "1")
                                                        {
                                                            DataFieldName = "Current Short";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(11, 1) == "1")
                                                        {
                                                            DataFieldName = "Over Current";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(12, 1) == "1")
                                                        {
                                                            DataFieldName = "Very Low PF";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(51, 1) == "1")
                                                        {
                                                            DataFieldName = "Earth";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(81, 1) == "1")
                                                        {
                                                            DataFieldName = "Magnet";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(82, 1) == "1")
                                                        {
                                                            DataFieldName = "Neutral Disturbance";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(83, 1) == "1")
                                                        {
                                                            DataFieldName = "Meter C-Open";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(84, 1) == "1")
                                                        {
                                                            DataFieldName = "Load Disconnect";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(85, 1) == "1")
                                                        {
                                                            datafinish = true;
                                                            newline = true;
                                                            evtt = "E";
                                                          //  String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                                                           // PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                                                            StrInTextBox = serialno + "  " + "Last Gasp frame  - ...(OK)" + "   " + txttime;
                                                            if (StrInTextBox == "Received UA frame  - ...(OK)")
                                                            {


                                                                //textBox2.ForeColor = Color.Red;

                                                            }
                                                            checksrn = true;

                                                            this.Invoke(new EventHandler(DisplayText));



                                                            checksrn = true;



                                                            bytes1 = rcvArray1.Length;
                                                            StrInTextBox = "";


                                                            newline = true;
                                                            string[] comBuffer1 = new string[bytes1];

                                                            Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                                                            //for (int r = 0; r < comBuffer1.Length; r++)
                                                            //{
                                                            //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                                                            //}
                                                            // textBox2.ForeColor = Color.Red;

                                                            //this.Invoke(new EventHandler(DisplayText));
                                                            DataFieldName = "Last Gasp";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(86, 1) == "1")
                                                        {
                                                            datafinish = true;
                                                            newline = true;
                                                            evtt = "E";
                                                          //  String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                                                           // PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                                                            StrInTextBox = serialno + "  " + "First Breath frame  - ...(OK)" + "   " + txttime;
                                                            if (StrInTextBox == "Received UA frame  - ...(OK)")
                                                            {


                                                                //  textBox2.ForeColor = Color.Red;

                                                            }
                                                            checksrn = true;

                                                            this.Invoke(new EventHandler(DisplayText));

                                                            newline = true;

                                                            checksrn = true;

                                                            //this.Invoke(new EventHandler(DisplayText));



                                                            bytes1 = rcvArray1.Length;
                                                            StrInTextBox = "";


                                                            newline = true;
                                                            string[] comBuffer1 = new string[bytes1];

                                                            Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                                                            //  for (int r = 0; r < comBuffer1.Length; r++)
                                                            //  {
                                                            //      StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                                                            //  }
                                                            ////  textBox2.ForeColor = Color.Red;

                                                            //  this.Invoke(new EventHandler(DisplayText));
                                                            DataFieldName = "First Breath";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }
                                                        if (dataAscii.Substring(87, 1) == "1")
                                                        {
                                                            DataFieldName = "MRI Reset";
                                                            vl = "Occur";
                                                            dt11row = dt11.NewRow();
                                                            dt11row["Parameter"] = DataFieldName;
                                                            dt11row["OBIS"] = data;
                                                            dt11row["DATA"] = vl;
                                                            dt11.Rows.Add(dt11row.ItemArray);
                                                        }


                                                    }

                                                }


                                                if (DataFieldName == "Device ID")
                                                {
                                                    serialno = dataAscii;
                                                    data = "0.0.96.1.2.255";
                                                    DataFieldName = "Device ID";
                                                    dt11row = dt11.NewRow();
                                                    dt11row["Parameter"] = DataFieldName;
                                                    dt11row["OBIS"] = data;
                                                    dt11row["DATA"] = dataAscii;
                                                    dt11.Rows.Add(dt11row.ItemArray);
                                                }
                                                if (DataFieldName == "Real Time Clock (Date and Time)")
                                                {
                                                    data = "0.0.1.0.0.255";
                                                    DataFieldName = "Real Time Clock (Date and Time)";
                                                    dt11row = dt11.NewRow();
                                                    dt11row["Parameter"] = DataFieldName;
                                                    dt11row["OBIS"] = data;
                                                    dt11row["DATA"] = dataAscii;
                                                    dt11.Rows.Add(dt11row.ItemArray);

                                                }
                                                buf8++;
                                            }

                                        }
                                    }
                                    else
                                    {
                                        datafinish = false;
                                        StrInTextBox = "";
                                      //  MessageBox.Show("AES DLL Corruptted or expired...");
                                        StrInTextBox = "AES-GCM DLL Corruptted or expired...";
                                        this.Invoke(new EventHandler(DisplayText));
                                    }

                                }
                                else
                                {
                                    StrInTextBox = "";
                                 //   this.Invoke(new EventHandler(DisplayText));
                                    for (int r = 0; r < rcvArray1.Length; r++)
                                   {
                                       StrInTextBox = StrInTextBox + " " + rcvArray1[r];
                                    }
                                    // textBox2.ForeColor = Color.Red;

                                   this.Invoke(new EventHandler(DisplayText));
                                   //newline = true;
                                    StrInTextBox = "";
                                    datafinish = false;
                                    StrInTextBox = "Connected But Data Corruptted due to payload error";
                                    this.Invoke(new EventHandler(DisplayText));
                                }
                            } 
                            catch (Exception o)
                            {
                                checksrn = true;

                                //this.Invoke(new EventHandler(DisplayText));

                                newline = true;

                                bytes1 = rcvArray1.Length;
                                StrInTextBox = "";
                              //  this.Invoke(new EventHandler(DisplayText));

                                newline = true;
                                string[] comBuffer1 = new string[bytes1];
                                Array.Copy(raes1, comBuffer1, raes1.Length);
                                StrInTextBox = "";
                                
                                for (int r = 0; r < rcvArray1.Length; r++)
                                {
                                    StrInTextBox = StrInTextBox + " " + rcvArray1[r];
                                }
                               

                              
                                datafinish = false;
                                this.Invoke(new EventHandler(DisplayText));
                                StrInTextBox = "";
                                StrInTextBox = "Connected But Data Corruptted due to payload error";
                                this.Invoke(new EventHandler(DisplayText));
                                // MessageBox.Show("Connected But Data Corruptted ");
                            }
                        }

                    }
                    catch (Exception o)
                    {
                        checksrn = true;



                        newline = true;

                        bytes1 = rcvArray1.Length;
                        StrInTextBox = "";
                        this.Invoke(new EventHandler(DisplayText));

                        newline = true;
                        string[] comBuffer1 = new string[bytes1];

                        //  Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);
                        Array.Copy(raes1, comBuffer1, raes1.Length);
                        for (int r = 0; r < comBuffer1.Length; r++)
                        {
                            StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                        }


                        this.Invoke(new EventHandler(DisplayText));
                        datafinish = false;
                        StrInTextBox = "";
                        StrInTextBox = "Connected But Data missing";
                        this.Invoke(new EventHandler(DisplayText));
                    }
                }
            }
            catch (Exception o)
            {

                newline = true;
               StrInTextBox = "STOP Listening..........";
              //  StrInTextBox = "Connected But Data Corruptted";
                this.Invoke(new EventHandler(DisplayText));
                //  tid1.Abort();

                //  break;


            }

            ///////
            // }
        }
        string txttime = "";
        bool datafinish = true;
        bool stserver = false;
        private void button2_Click(object sender, EventArgs e)
        {
            tl.Stop();
            if (backgroundWorker1.IsBusy)
            {
                stserver = true;
                //backgroundWorker1.CancelAsync();
            }

        }

   string  rphasevoltocc=""; string rphasevoltres="",yphasevoltocc="",yphasevoltres="",bphasevoltocc="",bphasevoltres="",overvoltocc="";
string overvoltres="",lowvoltocc="",lowvoltres="",voltunocc="",voltunres="",rphasecuuocc="",rphasecuures="",yphasecuuocc="",yphasecuures="",bphasecuuocc="";
string bphasecuures="",currunocc="",currunres="",currshocc="",currshres="",overcuuocc="",overcuures="",lowpfocc="",lowpfres="",earthocc="",earthres="";

string magnetocc="", magnetres, ndocc="", ndres, copenocc="", copenres,mrireset="";
string pushtype = "";
string prvflag = "";
int pushind = 1;
int lastgaspind = 1;
int fbind = 1;
string[] prm ;
string srhelp;
string[] blocklist;
        private void backgroundWorker1_ProgressChanged_1(object sender, ProgressChangedEventArgs e)
        {
            string sr = @"C:\PUSH\"+ Login_Page.boardname + "\\event\\UB.txt";
            blocklist = File.ReadAllLines(sr);
            StrInTextBox = "";
            string obsicodeinhex = "";
            if (e.ProgressPercentage.ToString() == "1")
            {
                txttime = "";
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                txttime = PCDownloadingDate;
                dt11 = new DataTable();


                dt11.Columns.Add("Parameter");

                dt11.Columns.Add("OBIS");
                dt11.Columns.Add("Value");


                DataRow dt11row = dt11.NewRow();


                int buf8 = 0;
                string serialno = "";
                float ValueToUpdate1;
                string srhelp = @"C:\AEWBCS\Smart_BCS\1PH\" + Login_Page.boardname + "\\list.txt";
               param = File.ReadAllLines(srhelp);
                for (int i = 1; i < Buffer1.Length; i++)
                {
                    dt11row = dt11.NewRow();
                    dataAscii = "";
                    FieldData = Buffer1[i];
                    //
                    string[] pr = new string[0];
                    string[] prm = param[buf8].Split('$');
                    if (prm[0] != "Cum kWh (Import)" && prm[0] != "Cum kVAh (Import)" && prm[0] != "Cum kWh (Export)" && prm[0] != "Cum kVAh (Export)")
                    {
                        // pr = prm[0].Split('(');
                        DataFieldName = prm[0].Trim();
                    }
                    else
                    {
                        DataFieldName = prm[0].Trim();
                    }

                    ObisCodeunit(DataFieldName);
                    ConvertForAllDatatype(DataFieldName);
                    obsicodeinhex = data;
                    if (pr.Length == 2)
                    {
                        //  DataFieldName = DataFieldName + " " + "(" + pr[1];
                    }
                    else
                    {

                    }
                    ObisCodeunitinst(DataFieldName);
                    // DataFieldName = DataFieldName + " " + data;
                    if (DataFieldName == "Push ID")
                    {
                        dataAscii = "";
                        logicalnm = "";
                        string dtypeobsis = FieldData.Substring(0, 2);
                        obslen = 0;

                        for (int h = 1; h <= 6; h++)
                        {
                            string vl = (FieldData.Substring(obslen, 2));
                          
                            obb = obb + vl;
                            logicalnm = logicalnm + vl + ".";
                            obslen = obslen + 2;
                        }
                        dataAscii = logicalnm;
                        dataAscii = "0.0.25.9.0.255";
                        obsicodeinhex = dataAscii;
                    }

                    if (prm[1] == "0")
                    {
                        if (DataFieldName != "Real Time Clock (Date and Time)" && DataFieldName != "Device ID" && DataFieldName != "Push ID")
                        {
                            Array.Resize(ref Buffer7, Buffer7.Length + 1);
                            dataAscii = dataAscii + " " + data;
                            Buffer7[Buffer7.Length - 1] = dataAscii;
                        }
                        else
                        {
                            Array.Resize(ref Buffer7, Buffer7.Length + 1);
                            Buffer7[Buffer7.Length - 1] = dataAscii;
                        }


                    }
                    if (prm[1] == "1")
                    {

                        float ByteValueInDec = Int64.Parse(dataAscii);

                        ValueToUpdate1 = ByteValueInDec / 10;
                        dataAscii = ValueToUpdate1.ToString();
                        Array.Resize(ref Buffer7, Buffer7.Length + 1);
                        dataAscii = dataAscii + " " + data;
                        Buffer7[Buffer7.Length - 1] = dataAscii;

                    }
                    if (prm[1] == "2")
                    {

                        float ByteValueInDec = Int64.Parse(dataAscii);

                        ValueToUpdate1 = ByteValueInDec / 100;
                        dataAscii = ValueToUpdate1.ToString();
                        Array.Resize(ref Buffer7, Buffer7.Length + 1);
                        dataAscii = dataAscii + " " + data;
                        Buffer7[Buffer7.Length - 1] = dataAscii;

                    }
                    if (prm[1] == "3")
                    {

                        float ByteValueInDec = Int64.Parse(dataAscii);

                        ValueToUpdate1 = ByteValueInDec / 1000;
                        dataAscii = ValueToUpdate1.ToString();
                        Array.Resize(ref Buffer7, Buffer7.Length + 1);
                        dataAscii = dataAscii + " " + data;
                        Buffer7[Buffer7.Length - 1] = dataAscii;

                    }
                    if (prm[1] == "4")
                    {

                        float ByteValueInDec = Int64.Parse(dataAscii);

                        ValueToUpdate1 = ByteValueInDec / 10000;
                        dataAscii = ValueToUpdate1.ToString();
                        Array.Resize(ref Buffer7, Buffer7.Length + 1);
                        dataAscii = dataAscii + " " + data;
                        Buffer7[Buffer7.Length - 1] = dataAscii;

                    }
                    if (prm[1] == "5")
                    {

                        float ByteValueInDec = Int64.Parse(dataAscii);

                        ValueToUpdate1 = ByteValueInDec / 100000;
                        dataAscii = ValueToUpdate1.ToString();
                        Array.Resize(ref Buffer7, Buffer7.Length + 1);
                        dataAscii = dataAscii + " " + data;
                        Buffer7[Buffer7.Length - 1] = dataAscii;

                    }
                    if (DataFieldName == "Device ID")
                    {

                        obsicodeinhex = "0.0.96.1.2.255";
                        serialno = dataAscii;
                    }
                   
                    dt11row["Parameter"] = DataFieldName;
                    dt11row["OBIS"] = obsicodeinhex;
                    dt11row["Value"] = dataAscii;



                    dt11.Rows.Add(dt11row.ItemArray);

                    buf8++;
                }
                //  con.Close();

                if (Convert.ToInt32(Array.IndexOf(blocklist, serialno)) == -1)
                {
                newline = true;
                datafinish = true;
                evtt = "P";
       
                checksrn = true;
                newline = true;

                if (dataGridView2.Rows.Count <= 0)
                {
                    dataGridView2.Rows.Add();
                    int cnt = dataGridView2.Rows.Count;
                    pushind = 1;
                    dataGridView2.Rows[0].Cells[0].Value = "1";
                    dataGridView2.Rows[0].Cells[1].Value = serialno.ToString();
                    dataGridView2.Rows[0].Cells[4].Value = pushind;
                    dataGridView2.Rows[0].Cells[5].Value = "Unblock";
                    dataGridView2.Rows[0].Cells[5].Style.BackColor = Color.Green;
                }
                else
                {
                    int rowIndex = -1;
                    foreach (DataGridViewRow row in dataGridView2.Rows)
                    {
                        if (row.Cells[1].Value.ToString().Equals(serialno))
                        {
                            rowIndex = row.Index;
                            // dgvProjects.Rows[row.Index].Selected = true;
                            break;
                        }
                    }
                    if (rowIndex == -1)
                    {
                        if (serialno != "")
                        {
                            dataGridView2.Rows.Add();
                            int cnt = dataGridView2.Rows.Count - 1;
                            pushind = 1;
                            dataGridView2.Rows[cnt].Cells[0].Value = (cnt + 1).ToString();
                            dataGridView2.Rows[cnt].Cells[1].Value = serialno;
                            dataGridView2.Rows[cnt].Cells[4].Value = pushind;
                            dataGridView2.Rows[cnt].Cells[5].Value = "Unblock";
                            dataGridView2.Rows[cnt].Cells[5].Style.BackColor = Color.Green;
                        }
                    }
                    else
                    {
                        if (serialno!="")
                        {
                        dataGridView2.Rows[rowIndex].Cells[1].Value = serialno;
                         Int32 lastval =0;
                        try
                        {
                             lastval = Convert.ToInt32(dataGridView2.Rows[rowIndex].Cells[4].Value.ToString());
                        }
                        catch(Exception o)
                        {

                        }
                        lastval++;
                        dataGridView2.Rows[rowIndex].Cells[4].Value = lastval;
                        dataGridView2.Rows[rowIndex].Cells[5].Value = "Unblock";
                        dataGridView2.Rows[rowIndex].Cells[5].Style.BackColor = Color.Green;
                        }
                    }

                }
                // lastgaspind++;
                DataTable Devent = new DataTable();
                Devent = new DataTable();

                Devent.Columns.Add("SrNo");
                Devent.Columns.Add("MeterSerialNumber");

                Devent.Columns.Add("LastGasp");
                Devent.Columns.Add("First_Breath");
                Devent.Columns.Add("Periodic_Push");
                Devent.Columns.Add("Status");
                //  dataGridView2.DataSource = Devent;


                foreach (DataGridViewRow row in dataGridView2.Rows)
                {
                    DataRow dRow = Devent.NewRow();
                    foreach (DataGridViewCell cell in row.Cells)
                    {
                        dRow[cell.ColumnIndex] = cell.Value;
                    }
                    Devent.Rows.Add(dRow);
                }



                var result = new StringBuilder();
                foreach (DataRow row in Devent.Rows)
                {
                    for (int i2 = 0; i2 < Devent.Columns.Count; i2++)
                    {
                        result.Append(row[i2].ToString());
                        result.Append(i2 == Devent.Columns.Count - 1 ? "\n" : "       ,");
                    }
                    result.AppendLine();
                }

                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + Login_Page.boardname + "\\event\\event.txt", false);
                objWriter.WriteLine(result.ToString());
                objWriter.Close();
             
                if (stserver == false && datafinish == true)
                {
                    if (dt11.Rows.Count > 1)
                    {
                        newline = true;
                       PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
                        PCDownloadingDate = DateTime.Now.Day.ToString() + DateTime.Now.Month.ToString() + DateTime.Now.Year.ToString() + DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
                        string srr = "";
                       // if ((dt11.Rows[0][2].ToString().Contains("M232") || dt11.Rows[0][2].ToString().Contains("M221")) && Login_Page.boardname == "PSPCL")
                            if ((dt11.Rows[0][2].ToString().Contains("M232") || dt11.Rows[0][2].ToString().Contains("M221")))
                        {
                            srr = dt11.Rows[0][2].ToString().Remove(0, 11);
                        }
                        else
                        {
                            srr = dt11.Rows[0][2].ToString();
                        }
                       // srr = srr + "  updated on " + " " + dt11.Rows[2][2].ToString() + " " + "ago-" + evtt;
                        string StrInTextBox1 = srr + "  updated on " + " " + dt11.Rows[2][2].ToString() + " " + "ago-" + evtt;
                        //  StrInTextBox = dt11.Rows[0][2].ToString() + "  updated on " + " " + dt11.Rows[2][2].ToString() + " " + "ago"+" "+evtt;
                        Int32 yr = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(6, 4).ToString());
                        Int32 mn = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(3, 2).ToString());
                        Int32 day = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(0, 2).ToString());
                        Int32 hh = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(11, 2).ToString());
                        Int32 min = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(14, 2).ToString());
                        Int32 sec = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(17, 2).ToString());

                        TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                        Int32 seconds = (int)tt.TotalSeconds;

                        listBox1.Items.Add(StrInTextBox1);

                        StrInTextBox = cntt + "-" + dt11.Rows[0][2].ToString() + "  " + "PUSH frame  - ...(OK)" + "   " + dt11.Rows[2][2].ToString();
                        cntt++;
                        this.Invoke(new EventHandler(DisplayText));
                        dataGridView1.DataSource = dt11;
                        dataGridView1.Columns[0].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                        dataGridView1.Columns[0].Width = 200;
                        dataGridView1.Columns[1].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                        dataGridView1.Columns[1].Width = 200;
                        dataGridView1.Columns[2].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                        dataGridView1.Columns[2].Width = 200;

                        result = new StringBuilder();
                        foreach (DataRow row in dt11.Rows)
                        {
                            for (int i = 0; i < dt11.Columns.Count; i++)
                            {
                                result.Append(row[i].ToString());
                                result.Append(i == dt11.Columns.Count - 1 ? "\n" : "       ,");
                            }
                            result.AppendLine();
                        }
                        srr = "";
                       // if ((dt11.Rows[0][2].ToString().Contains("M232")||dt11.Rows[0][2].ToString().Contains("M221")) && Login_Page.boardname == "PSPCL")
                            if ((dt11.Rows[0][2].ToString().Contains("M232") || dt11.Rows[0][2].ToString().Contains("M221")))
                        {
                            srr = dt11.Rows[0][2].ToString().Remove(0, 11);
                        }
                        else
                        {
                            srr = dt11.Rows[0][2].ToString();
                        }
                        string mt = srr + "_" + seconds.ToString() + "-" + evtt;
                        objWriter = new StreamWriter("C:\\PUSH\\" + Login_Page.boardname + "\\" + mt + ".txt", false);
                        objWriter.WriteLine(result.ToString());
                        objWriter.Close();
                        
                    }
                }
            }
            }
            else if (e.ProgressPercentage.ToString() == "2")
            {
                txttime = "";
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                txttime = PCDownloadingDate;
                dt11 = new DataTable();


                dt11.Columns.Add("Parameter");
                dt11.Columns.Add("OBIS");
                dt11.Columns.Add("DATA");


                DataRow dt11row = dt11.NewRow();


                string[] param = new string[] { "Device ID", "Push ID", "Real Time Clock (Date and Time)", "ESW" };
                int buf8 = 0;
                string serialno = "";

                for (int i = 1; i < Buffer1.Length; i++)
                {

                    dataAscii = "";
                    FieldData = Buffer1[i];
                    DataFieldName = param[buf8];
                    ObisCodeunit(obb);
                    ConvertForAllDatatype(DataFieldName);

                    if (DataFieldName == "Push ID")
                    {
                        dataAscii = "";
                        logicalnm = "";
                        string dtypeobsis = FieldData.Substring(0, 2);
                        obslen = 0;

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

                       // dataAscii = logicalnm;
                       dataAscii = "0.4.25.9.0.255";
                        // dataGridView1.Rows.Add(DataFieldName + "  ", data, dataAscii);
                        dt11row = dt11.NewRow();
                        dt11row["Parameter"] = DataFieldName;
                        dt11row["OBIS"] = dataAscii;
                        dt11row["DATA"] = dataAscii;
                        if (DataFieldName=="Real Time Clock (Date and Time)")
                       {
                           txttime = dataAscii;
                       }


                        dt11.Rows.Add(dt11row.ItemArray);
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

                        string tampers = "";

                        if (dataAscii.Length == 128)
                        {
                            defaultvalue = true;
                            if (dataAscii.Substring(0, 1) == "1")
                            {
                             
                                DataFieldName = "R-Phase Voltage Missing";
                                vl = "Occur";
                                rphasevoltocc = vl;
                                // dataGridView1.Rows.Add(DataFieldName + "  ", data, vl);
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                               
                            }
                            if (dataAscii.Substring(0, 1) == "0")
                            {
                              //  if (rphasevoltocc!="")
                             //   {
                                  
                                DataFieldName = "R-Phase Voltage Missing";
                                vl = "Restore";
                                rphasevoltocc ="";
                                // dataGridView1.Rows.Add(DataFieldName + "  ", data, vl);
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                               
                             //   }
                                
                            }
                            if (dataAscii.Substring(1, 1) == "1")
                            {
                               
                                DataFieldName = "Y-Phase Voltage Missing";
                                vl = "Occur";
                                yphasevoltocc = vl;
                                //  dataGridView1.Rows.Add(DataFieldName + "  ", data, vl);

                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;

                                tampers = tampers + "," + DataFieldName;

                                dt11.Rows.Add(dt11row.ItemArray);
                            }
                            if (dataAscii.Substring(1, 1) == "0")
                            {
                             //   if (yphasevoltocc!="")
                             //   {
                                    
                                DataFieldName = "Y-Phase Voltage Missing";
                                vl = "Restore";
                                yphasevoltocc = "";
                                //  dataGridView1.Rows.Add(DataFieldName + "  ", data, vl);

                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;

                                

                                dt11.Rows.Add(dt11row.ItemArray);
                              //  }
                            }
                            if (dataAscii.Substring(2, 1) == "1")
                            {
                               
                                DataFieldName = "B-Phase Voltage Missing";
                                vl = "Occur";
                                bphasevoltocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(2, 1) == "0")
                            {
                               // if (bphasevoltocc!="")
                               // {
                                  
                                DataFieldName = "B-Phase Voltage Missing";
                                vl = "Restore";
                                bphasevoltocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                               
                               // }
                                
                            }
                            if (dataAscii.Substring(3, 1) == "1")
                            {
                               
                                DataFieldName = "Over Voltage";
                                vl = "Occur";
                                overvoltocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(3, 1) == "0")
                            {
                              //  if (overvoltocc!="")
                              //  {
                                   
                                DataFieldName = "Over Voltage";
                                vl = "Restore";
                                overvoltocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                               
                              //  }
                               
                            }
                            if (dataAscii.Substring(4, 1) == "1")
                            {
                             
                                DataFieldName = "Low Voltage";
                                vl = "Occur";
                                lowvoltocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(4, 1) == "0")
                            {
                             //   if (lowvoltocc!="")
                             //   {
                                   
                                DataFieldName = "Low Voltage";
                                vl = "Restore";
                                lowvoltocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                               
                             //   }
                              
                            }
                            if (dataAscii.Substring(5, 1) == "1")
                            {
                              
                                DataFieldName = "Voltage unbalance";
                                vl = "Occur";
                                voltunocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(5, 1) == "0")
                            {
                              //  if (voltunocc!="")
                              //  {
                                 
                                DataFieldName = "Voltage unbalance";
                                vl = "Restore";
                                voltunocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                             
                             //   }
                               
                            }
                            if (dataAscii.Substring(6, 1) == "1")
                            {
                               
                                DataFieldName = "R-Phase Current Reverse";
                                vl = "Occur";
                                rphasecuuocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(6, 1) == "0")
                            {
                               // if (rphasecuuocc != "")
                              //  {
                                   
                                DataFieldName = "R-Phase Current Reverse";
                                vl = "Restore";
                                rphasecuuocc ="";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                
                             //   }
                              
                            }
                            if (dataAscii.Substring(7, 1) == "1")
                            {
                               
                                DataFieldName = "Y-Phase Current Reverse";
                                vl = "Occur";
                                yphasecuuocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(7, 1) == "0")
                            {
                               // if (yphasecuuocc != "")
                               // {
                                   
                                DataFieldName = "Y-Phase Current Reverse";
                                vl = "Restore";
                                yphasecuuocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                
                               // }
                               
                            }
                            if (dataAscii.Substring(8, 1) == "1")
                            {
                             
                                DataFieldName = "B-Phase Current Reverse";
                                vl = "Occur";
                                bphasecuuocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(8, 1) == "0")
                            {
                              //  if (bphasecuuocc != "")
                              //  {
                                  
                                DataFieldName = "B-Phase Current Reverse";
                                vl = "Restore";
                                bphasecuuocc ="";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                               
                             //   }
                               
                            }
                            if (dataAscii.Substring(9, 1) == "1")
                            {
                              
                                DataFieldName = "Current unbalance";
                                vl = "Occur";
                                currunocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(9, 1) == "0")
                            {
                             //   if (currunocc != "")
                            //    {
                                 
                                DataFieldName = "Current unbalance";
                                vl = "Restore";
                                currunocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                
                              //  }
                               
                            }
                            if (dataAscii.Substring(10, 1) == "1")
                            {
                               
                                DataFieldName = "Current Short";
                                vl = "Occur";
                                currshocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(10, 1) == "0")
                            {
                             //   if (currshocc != "")
                            //    {
                                   
                                DataFieldName = "Current Short";
                                vl = "Restore";
                                currshocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                
                            //    }
                              
                            }
                            if (dataAscii.Substring(11, 1) == "1")
                            {
                                
                                DataFieldName = "Over Current";
                                vl = "Occur";
                                overcuuocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(11, 1) == "0")
                            {
                             //   if (overcuuocc != "")
                             //   {
                                    
                                DataFieldName = "Over Current";
                                vl = "Restore";
                                overcuuocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                              
                              //  }
                               
                            }
                            if (dataAscii.Substring(12, 1) == "1")
                            {
                               
                                DataFieldName = "Very Low PF";
                                vl = "Occur";
                                lowpfocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(12, 1) == "0")
                            {
                             //   if (lowpfocc != "")
                            //    {
                                   
                                DataFieldName = "Very Low PF";
                                vl = "Restore";
                                lowpfocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                
                             //   }
                              
                            }
                            if (dataAscii.Substring(51, 1) == "1")
                            {
                              
                                DataFieldName = "Earth";
                                vl = "Occur";
                                earthocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(51, 1) == "0")
                            {
                              //  if (earthocc != "")
                             //   {
                                   
                                DataFieldName = "Earth";
                                vl = "Restore";
                                earthocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                
                           //     }
                               
                            }
                            
                            if (dataAscii.Substring(81, 1) == "1")
                            {
                               
                                DataFieldName = "Magnet";
                                vl = "Occur";
                                magnetocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(81, 1) == "0")
                            {
                              //  if (magnetocc != "")
                             //   {
                                    
                                DataFieldName = "Magnet";
                                vl = "Restore";
                                magnetocc ="";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                
                           //     }
                           
                            }
                            if (dataAscii.Substring(82, 1) == "1")
                            {
                               
                                DataFieldName = "Neutral Disturbance";
                                vl = "Occur";
                                ndocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(82, 1) == "0")
                            {

                                DataFieldName = "Neutral Disturbance";
                                vl = "Restore";
                                ndocc ="";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);

                            }
                            if (dataAscii.Substring(89, 1) == "1")
                            {

                                DataFieldName = "NIC Removal";
                                vl = "Occur";
                                ndocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(89, 1) == "0")
                            {

                                DataFieldName = "NIC Removal";
                                vl = "Restore";
                                ndocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);

                            }
                            if (dataAscii.Substring(90, 1) == "1")
                            {

                                DataFieldName = "RTC Bad";
                                vl = "Occur";
                                ndocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(90, 1) == "0")
                            {

                                DataFieldName = "RTC Bad";
                                vl = "Restore";
                                ndocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);

                            }
                            if (dataAscii.Substring(91, 1) == "1")
                            {

                                DataFieldName = "NVM Bad";
                                vl = "Occur";
                                ndocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(91, 1) == "0")
                            {

                                DataFieldName = "NVM Bad";
                                vl = "Restore";
                                ndocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);

                            }
                            if (dataAscii.Substring(116, 1) == "1")
                            {
                                DataFieldName = "Temperature Rise";
                                vl = "Occur";
                                ndocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(116, 1) == "0")
                            {
                                DataFieldName = "Temperature Rise";
                                vl = "Restore";
                                ndocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);

                            }
                            if (dataAscii.Substring(117, 1) == "1")
                            {
                                DataFieldName = "Current Mismatch";
                                vl = "Occur";
                                ndocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(117, 1) == "0")
                            {
                                DataFieldName = "Current Mismatch";
                                vl = "Restore";
                                ndocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);

                            }
                            if (dataAscii.Substring(118, 1) == "1")
                            {
                                DataFieldName = "ESD";
                                vl = "Occur";
                                ndocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(118, 1) == "0")
                            {
                                DataFieldName = "ESD";
                                vl = "Restore";
                                ndocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);

                            }
                            if (dataAscii.Substring(83, 1) == "1")
                            {
                               
                                DataFieldName = "Meter C-Open";
                                vl = "Occur";
                                copenocc = vl;
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(83, 1) == "0")
                            {
                             //   if (copenocc != "")
                             //   {
                                   
                                DataFieldName = "Meter C-Open";
                                vl = "Restore";
                                copenocc = "";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                
                           //     }
                                
                            }
                            if (dataAscii.Substring(84, 1) == "1")
                            {
                               
                                DataFieldName = "Load Disconnect";
                                vl = "Occur";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;

                            }
                            if (dataAscii.Substring(84, 1) == "0")
                            {
                                DataFieldName = "Load connect";
                                vl = "Occur";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(87, 1) == "1")
                            {
                                DataFieldName = "MRI Reset";
                                vl = "Occur";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                                tampers = tampers + "," + DataFieldName;
                            }
                            if (dataAscii.Substring(87, 1) == "0")
                            {
                              //  if (mrireset != "")
                              //  {
                                    DataFieldName = "MRI Reset";
                                    vl = "Restore";
                                    mrireset = "";
                                    dt11row = dt11.NewRow();
                                    dt11row["Parameter"] = DataFieldName;
                                    dt11row["OBIS"] = data;
                                    dt11row["DATA"] = vl;
                                    dt11.Rows.Add(dt11row.ItemArray);
                                   
                            //    }
                            }
                            if (dataAscii.Substring(85, 1) == "1")
                            {
                                if (Convert.ToInt32(Array.IndexOf(blocklist, serialno)) == -1)
                                {
                                defaultvalue = false;
                               
                                datafinish = true;
                                newline = true;
                                evtt = "E";
                         
                              //  StrInTextBox = cntt + "-" + serialno + "  " + txttime + " Event Frame(Last Gasp)-...(OK)";
                                StrInTextBox = cntt + "-" + serialno + "  " + dt11.Rows[2][2].ToString() + " Event Frame(Last Gasp)-...(OK)";
                               
                                checksrn = true;

                                this.Invoke(new EventHandler(DisplayText));



                                checksrn = true;


                                if (dataGridView2.Rows.Count <= 0)
                                {
                                    dataGridView2.Rows.Add();
                                    int cnt = dataGridView2.Rows.Count;
                                    lastgaspind = 1;
                                    dataGridView2.Rows[0].Cells[0].Value = "1";
                                    dataGridView2.Rows[0].Cells[1].Value = serialno.ToString();
                                    dataGridView2.Rows[0].Cells[2].Value = lastgaspind;
                                    dataGridView2.Rows[0].Cells[5].Value = "Unblock";
                                    dataGridView2.Rows[0].Cells[5].Style.BackColor = Color.Green;
                                }
                                else
                                {
                                    int rowIndex = -1;
                                    foreach (DataGridViewRow row in dataGridView2.Rows)
                                    {
                                        if (row.Cells[1].Value.ToString().Equals(serialno))
                                        {
                                            rowIndex = row.Index;
                                            // dgvProjects.Rows[row.Index].Selected = true;
                                            break;
                                        }
                                    }
                                    if (rowIndex == -1)
                                    {
                                        if (serialno != "")
                                        {
                                            dataGridView2.Rows.Add();
                                            int cnt = dataGridView2.Rows.Count - 1;
                                            lastgaspind = 1;
                                            dataGridView2.Rows[cnt].Cells[0].Value = (cnt + 1).ToString();
                                            dataGridView2.Rows[cnt].Cells[1].Value = serialno;
                                            dataGridView2.Rows[cnt].Cells[2].Value = lastgaspind;
                                            dataGridView2.Rows[cnt].Cells[5].Value = "Unblock";
                                            dataGridView2.Rows[cnt].Cells[5].Style.BackColor = Color.Green;
                                        }
                                    }
                                    else
                                    {
                                        if (serialno != "")
                                        {
                                            dataGridView2.Rows[rowIndex].Cells[1].Value = serialno;
                                            Int32 lastval = 0;
                                            try
                                            {
                                                lastval = Convert.ToInt32(dataGridView2.Rows[rowIndex].Cells[2].Value.ToString());
                                            }
                                            catch (Exception o)
                                            {

                                            }
                                            lastval++;
                                            dataGridView2.Rows[rowIndex].Cells[2].Value = lastval;
                                            dataGridView2.Rows[rowIndex].Cells[5].Value = "Unblock";
                                            dataGridView2.Rows[rowIndex].Cells[5].Style.BackColor = Color.Green;
                                        }
                                    }

                                }
                                cntt++;
                               // lastgaspind++;
                                DataTable Devent = new DataTable();
                                Devent = new DataTable();

                                Devent.Columns.Add("SrNo");
                                Devent.Columns.Add("MeterSerialNumber");

                                Devent.Columns.Add("LastGasp");
                                Devent.Columns.Add("First_Breath");
                                Devent.Columns.Add("Periodic_Push");
                                Devent.Columns.Add("Status");
                                //  dataGridView2.DataSource = Devent;


                                foreach (DataGridViewRow row in dataGridView2.Rows)
                                {
                                    DataRow dRow = Devent.NewRow();
                                    foreach (DataGridViewCell cell in row.Cells)
                                    {
                                        dRow[cell.ColumnIndex] = cell.Value;
                                    }
                                    Devent.Rows.Add(dRow);
                                }



                                var result = new StringBuilder();
                                foreach (DataRow row in Devent.Rows)
                                {
                                    for (int i2 = 0; i2 < Devent.Columns.Count; i2++)
                                    {
                                        result.Append(row[i2].ToString());
                                        result.Append(i2 == Devent.Columns.Count - 1 ? "\n" : "       ,");
                                    }
                                    result.AppendLine();
                                }

                                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + Login_Page.boardname + "\\event\\event.txt", false);
                                objWriter.WriteLine(result.ToString());
                                objWriter.Close();
                                newline = true;
                             //   string[] comBuffer1 = new string[bytes1];

                             //   Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                                DataFieldName = "Last Gasp";
                                vl = "Occur";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                            }
                            }
                            if (dataAscii.Substring(86, 1) == "1")
                            {
                                if (Convert.ToInt32(Array.IndexOf(blocklist, serialno)) == -1)
                                {
                                defaultvalue = false;
                                prvflag = "First Breath";
                                tampers = tampers+","+prvflag;
                            
                                datafinish = true;
                                newline = true;
                                if (vl == "")
                                {
                                    evtt = "E";
                                    prvflag = "First Breath";
                                  //  StrInTextBox = cntt + "-" + serialno + "  "+txttime + " Event Frame - ...(OK) " +tampers;
                                    StrInTextBox = cntt + "-" + serialno + "  " + dt11.Rows[2][2].ToString() + " Event Frame - ...(OK) " + tampers;
                             
                                }
                                else
                                {
                                    evtt = "E";

                                  //  StrInTextBox = cntt + "-" + serialno + "  "+txttime + " Event Frame - ...(OK) " +tampers;
                                    StrInTextBox = cntt + "-" + serialno + "  " + dt11.Rows[2][2].ToString() + " Event Frame - ...(OK) " + tampers;
                                    
                                }

                                if (dataGridView2.Rows.Count <= 0)
                                {
                                    dataGridView2.Rows.Add();
                                    int cnt = dataGridView2.Rows.Count;
                                    fbind = 1;
                                    dataGridView2.Rows[0].Cells[0].Value = "1";
                                    dataGridView2.Rows[0].Cells[1].Value = serialno.ToString();
                                    dataGridView2.Rows[0].Cells[3].Value = fbind;
                                    dataGridView2.Rows[0].Cells[5].Value = "Unblock";
                                    dataGridView2.Rows[0].Cells[5].Style.BackColor = Color.Green;
                                }
                                else
                                {
                                    int rowIndex = -1;
                                    foreach (DataGridViewRow row in dataGridView2.Rows)
                                    {
                                        if (row.Cells[1].Value.ToString().Equals(serialno))
                                        {
                                            rowIndex = row.Index;
                                            // dgvProjects.Rows[row.Index].Selected = true;
                                            break;
                                        }
                                    }
                                    if (rowIndex == -1)
                                    {
                                        if (serialno != "")
                                        {
                                            dataGridView2.Rows.Add();
                                            int cnt = dataGridView2.Rows.Count - 1;
                                            fbind = 1;
                                            dataGridView2.Rows[cnt].Cells[0].Value = (cnt + 1).ToString();
                                            dataGridView2.Rows[cnt].Cells[1].Value = serialno;
                                            dataGridView2.Rows[cnt].Cells[3].Value = fbind;
                                            dataGridView2.Rows[cnt].Cells[5].Value = "Unblock";
                                            dataGridView2.Rows[cnt].Cells[5].Style.BackColor = Color.Green;
                                        }
                                    }
                                    else
                                    {
                                        if (serialno != "")
                                        {
                                        dataGridView2.Rows[rowIndex].Cells[1].Value = serialno;
                                        Int32 lastval=0;
                                        try
                                        {
                                            lastval = Convert.ToInt32(dataGridView2.Rows[rowIndex].Cells[3].Value.ToString());
                                        }
                                        catch(Exception o)
                                        {

                                        }

                                        
                                            lastval++;
                                       dataGridView2.Rows[rowIndex].Cells[3].Value = lastval;
                                       dataGridView2.Rows[0].Cells[5].Value = "Unblock";
                                       dataGridView2.Rows[0].Cells[5].Style.BackColor = Color.Green;
                                    }
                                    }

                                }
                                cntt++;
                              //  fbind++;
                                DataTable Devent = new DataTable();
                                Devent = new DataTable();

                                Devent.Columns.Add("SrNo");
                                Devent.Columns.Add("MeterSerialNumber");

                                Devent.Columns.Add("LastGasp");
                                Devent.Columns.Add("First_Breath");
                                Devent.Columns.Add("Periodic_Push");
                                Devent.Columns.Add("Status");
                              //  dataGridView2.DataSource = Devent;


                                foreach (DataGridViewRow row in dataGridView2.Rows)
                                {
                                    DataRow dRow = Devent.NewRow();
                                    foreach (DataGridViewCell cell in row.Cells)
                                    {
                                        dRow[cell.ColumnIndex] = cell.Value;
                                    }
                                    Devent.Rows.Add(dRow);
                                }
                               
                              

                                var result = new StringBuilder();
                                foreach (DataRow row in Devent.Rows)
                                {
                                    for (int i2 = 0; i2 < Devent.Columns.Count; i2++)
                                    {
                                        result.Append(row[i2].ToString());
                                        result.Append(i2 == Devent.Columns.Count - 1 ? "\n" : "       ,");
                                    }
                                    result.AppendLine();
                                }

                                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + Login_Page.boardname + "\\event\\event.txt", false);
                                objWriter.WriteLine(result.ToString());
                                objWriter.Close();

                                prvflag = "First Breath";
                                checksrn = true;

                                this.Invoke(new EventHandler(DisplayText));

                                newline = true;

                                checksrn = true;

                                newline = true;
                             
                                DataFieldName = "First Breath";
                                vl = "Occur";
                                dt11row = dt11.NewRow();
                                dt11row["Parameter"] = DataFieldName;
                                dt11row["OBIS"] = data;
                                dt11row["DATA"] = vl;
                                dt11.Rows.Add(dt11row.ItemArray);
                            }
                        }
                            if (defaultvalue == true && (Convert.ToInt32(Array.IndexOf(blocklist, serialno)) == -1))
                            {
                          
                                datafinish = true;
                                newline = true;
                            
                                    evtt = "E";

                                 //   StrInTextBox = cntt + "-" + serialno + "  " + txttime + " Event Frame - ...(OK) " + tampers;
                                    StrInTextBox = cntt + "-" + serialno + "  " + dt11.Rows[2][2].ToString() + " Event Frame - ...(OK) " + tampers;
                                
                                    cntt++;
                                checksrn = true;

                                this.Invoke(new EventHandler(DisplayText));

                                newline = true;

                                checksrn = true;

                                newline = true;
                             
                            }
                        


                        }

                    }


                    if (DataFieldName == "Device ID")
                    {
                        serialno = dataAscii;
                        data = "0.0.96.1.2.255";
                        DataFieldName = "Device ID";
                        dt11row = dt11.NewRow();
                        dt11row["Parameter"] = DataFieldName;
                        dt11row["OBIS"] = data;
                        dt11row["DATA"] = dataAscii;
                        dt11.Rows.Add(dt11row.ItemArray);
                    }
                    if (DataFieldName == "Real Time Clock (Date and Time)")
                    {
                        data = "0.0.1.0.0.255";
                        DataFieldName = "Real Time Clock (Date and Time)";
                        dt11row = dt11.NewRow();
                        dt11row["Parameter"] = DataFieldName;
                        dt11row["OBIS"] = data;
                        dt11row["DATA"] = dataAscii;
                        dt11.Rows.Add(dt11row.ItemArray);

                    }
                    buf8++;
                }
                if(StrInTextBox=="")
                {
                    newline = true;


                    this.Invoke(new EventHandler(DisplayText));
                    datafinish = false;
                    StrInTextBox = "";
                    StrInTextBox = logg;
                    this.Invoke(new EventHandler(DisplayText));
                }
                if (Convert.ToInt32(Array.IndexOf(blocklist, serialno)) == -1)
                {
                if (stserver == false && datafinish == true)
                {
                    if (dt11.Rows.Count > 1)
                    {
                        newline = true;
                        PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
                        PCDownloadingDate = DateTime.Now.Day.ToString() + DateTime.Now.Month.ToString() + DateTime.Now.Year.ToString() + DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
                        string srr = "";
                        //if ((dt11.Rows[0][2].ToString().Contains("M232")||dt11.Rows[0][2].ToString().Contains("M221")) && Login_Page.boardname == "PSPCL")
                            if ((dt11.Rows[0][2].ToString().Contains("M232") || dt11.Rows[0][2].ToString().Contains("M221")))
                        {
                            srr = dt11.Rows[0][2].ToString().Remove(0, 11);
                        }
                        else
                        {
                            srr = dt11.Rows[0][2].ToString();
                        }
                        string  StrInTextBox1 = srr + "  updated on " + " " + dt11.Rows[2][2].ToString() + " " + "ago-" + evtt;
                        //  StrInTextBox = dt11.Rows[0][2].ToString() + "  updated on " + " " + dt11.Rows[2][2].ToString() + " " + "ago"+" "+evtt;
                        Int32 yr = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(6, 4).ToString());
                        Int32 mn = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(3, 2).ToString());
                        Int32 day = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(0, 2).ToString());
                        Int32 hh = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(11, 2).ToString());
                        Int32 min = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(14, 2).ToString());
                        Int32 sec = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(17, 2).ToString());

                        TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                        Int32 seconds = (int)tt.TotalSeconds;

                        listBox1.Items.Add(StrInTextBox1);

                       // StrInTextBox = "";

                        dataGridView1.DataSource = dt11;
                        dataGridView1.Columns[0].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                        dataGridView1.Columns[0].Width = 200;
                        dataGridView1.Columns[1].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                        dataGridView1.Columns[1].Width = 200;
                        dataGridView1.Columns[2].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                        dataGridView1.Columns[2].Width = 200;
                        
                            for (int i = 0; i < dataGridView1.Rows.Count; i++)
                            {
                              if(dataGridView1.Rows[i].Cells[2].Value.ToString()=="Occur")
                              {
                                  dataGridView1.Rows[i].DefaultCellStyle.BackColor = Color.LightGreen;
                              }
                            }
                       
                        var result = new StringBuilder();
                        foreach (DataRow row in dt11.Rows)
                        {
                            for (int i = 0; i < dt11.Columns.Count; i++)
                            {
                                result.Append(row[i].ToString());
                                result.Append(i == dt11.Columns.Count - 1 ? "\n" : "       ,");
                            }
                            result.AppendLine();
                        }
                        srr="";
                       // if ((dt11.Rows[0][2].ToString().Contains("M232") || dt11.Rows[0][2].ToString().Contains("M221")) && Login_Page.boardname == "PSPCL")
                            if ((dt11.Rows[0][2].ToString().Contains("M232") || dt11.Rows[0][2].ToString().Contains("M221")))
                      
                        {
                            srr = dt11.Rows[0][2].ToString().Remove(0, 11);
                        }
                        else
                        {
                            srr = dt11.Rows[0][2].ToString();
                        }
                        string mt = srr + "_" + seconds.ToString() + "-" + evtt;
                        StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + Login_Page.boardname + "\\" + mt + ".txt", false);
                        objWriter.WriteLine(result.ToString());
                        objWriter.Close();

                    }
                }
            }
            }

            else if (e.ProgressPercentage.ToString() == "6")
            {
                                        newline = true;


                            this.Invoke(new EventHandler(DisplayText));
                            datafinish = false;
                            StrInTextBox = "";
                            StrInTextBox = "Connected But Data missing";
                            this.Invoke(new EventHandler(DisplayText));
            }
            else if (e.ProgressPercentage.ToString() == "5")
            {
                newline = true;


                this.Invoke(new EventHandler(DisplayText));
                datafinish = false;
                StrInTextBox = "";
                StrInTextBox = "Connected But Data missing";
                this.Invoke(new EventHandler(DisplayText));
            }
            else if (e.ProgressPercentage.ToString() == "4")
            {
            StrInTextBox = "";
            datafinish = false;
            StrInTextBox = "Connected But Data Corruptted due to payload error";
            this.Invoke(new EventHandler(DisplayText));
            }
             else if (e.ProgressPercentage.ToString() == "3")
            {
                newline = true;
                  StrInTextBox = "AES-GCM DLL Corruptted or expired...";
                                            this.Invoke(new EventHandler(DisplayText));
             }
            else if (e.ProgressPercentage.ToString() == "7")
            {
                newline = true;
                StrInTextBox = "Null data received...";
                this.Invoke(new EventHandler(DisplayText));
            }
            else if (e.ProgressPercentage.ToString() == "7")
            {
                newline = true;
                StrInTextBox = "AT RESPONSE!!!!!!!!";
                this.Invoke(new EventHandler(DisplayText));
            }
           // cntt++;
        }
        bool defaultvalue = true;
        private void backgroundWorker1_RunWorkerCompleted_1(object sender, RunWorkerCompletedEventArgs e)
        {
            //if (stserver == false&&datafinish ==true)
            //{
            //    if (dt11.Rows.Count > 1)
            //    {
            //        newline = true;
            //        String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            //        PCDownloadingDate = DateTime.Now.Day.ToString() + DateTime.Now.Month.ToString() + DateTime.Now.Year.ToString() + DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
            //        StrInTextBox = dt11.Rows[0][2].ToString() + "  updated on " + " " + dt11.Rows[2][2].ToString() + " " + "ago-" + evtt;
            //      //  StrInTextBox = dt11.Rows[0][2].ToString() + "  updated on " + " " + dt11.Rows[2][2].ToString() + " " + "ago"+" "+evtt;
            //        Int32 yr = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(6, 4).ToString());
            //        Int32 mn = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(3, 2).ToString());
            //        Int32 day = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(0, 2).ToString());
            //        Int32 hh = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(11, 2).ToString());
            //        Int32 min = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(14, 2).ToString());
            //        Int32 sec = Convert.ToInt32(dt11.Rows[2][2].ToString().Substring(17, 2).ToString());

            //        TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
            //        Int32 seconds = (int)tt.TotalSeconds;

            //        listBox1.Items.Add(StrInTextBox);

            //        StrInTextBox = "";

            //        dataGridView1.DataSource = dt11;
            //        dataGridView1.Columns[0].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            //        dataGridView1.Columns[0].Width = 200;
            //        dataGridView1.Columns[1].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            //        dataGridView1.Columns[1].Width = 200;
            //        dataGridView1.Columns[2].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            //        dataGridView1.Columns[2].Width = 200;

            //        var result = new StringBuilder();
            //        foreach (DataRow row in dt11.Rows)
            //        {
            //            for (int i = 0; i < dt11.Columns.Count; i++)
            //            {
            //                result.Append(row[i].ToString());
            //                result.Append(i == dt11.Columns.Count - 1 ? "\n" : "       ,");
            //            }
            //            result.AppendLine();
            //        }
            //        string mt = dt11.Rows[0][2].ToString() + "_" + seconds.ToString()+"-"+evtt;
            //        StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + ".txt", false);
            //        objWriter.WriteLine(result.ToString());
            //        objWriter.Close();
                   
            //    }
            //}
           
            //backgroundWorker1.RunWorkerAsync();
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void listBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            string mtr = listBox1.SelectedItem.ToString();
            string[] hh = new string[0];
            string[] hhh = new string[0];
            string[] ar = new string[1] { " " };

            hh = mtr.Split(' ', '\r');
            hhh = hh[0].Split('.', '\r');
            Int32 yr = Convert.ToInt32(hh[5].ToString().Substring(6, 4).ToString());
            Int32 mn = Convert.ToInt32(hh[5].ToString().Substring(3, 2).ToString());
            Int32 day = Convert.ToInt32(hh[5].ToString().Substring(0, 2).ToString());
            Int32 hr = Convert.ToInt32(hh[6].ToString().Substring(0, 2).ToString());
            Int32 min = Convert.ToInt32(hh[6].ToString().Substring(3, 2).ToString());
            Int32 sec = Convert.ToInt32(hh[6].ToString().Substring(6, 2).ToString());
            TimeSpan tt = new DateTime(yr, mn, day, hr, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
            Int32 seconds = (int)tt.TotalSeconds;
            string sr = hhh[0].ToString() + "_" + seconds.ToString();
            string path = "C:\\PUSH\\" + sr + "";
            System.Diagnostics.Process.Start("notepad.exe", path);

        }
        Int64 Invcounter = 0;
        bool notdata;
        bool incompletedata;
        public void RelayCSOEM()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];

            if (invcuntr == true)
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
                // Invcounter = 1;
                Invcounter = Convert.ToInt32(textBox1.Text);
                // Invcounter++;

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
                textBox1.Text = Invcounter.ToString();
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

                //   gncmd = new byte[82] { 126, 160, 080, 003, 065, 016, 254, 080 ,230, 230 ,000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166 ,010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133 ,116 ,005, 008, 002, 001, 172, 010, 128, 008, PASS1,PASS2, PASS3,PASS4 ,PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };



                //  gncmd = new byte[80] { 126, 160, 107, b1, 097, 016, 000, 000, 230, 230, 000, 096, 093, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16, 190, 035, 004, 033, 033, 031, 0x30, in1, in2, in3, in4 };
                //                                            
                gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 095, 096, 093, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 065, 076, 076, 049, 050, 051, 052, 053, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, 117, 051, 070, 032, 008, 001, 068, 068, 099, 025, 008, 021, 051, 035, 069, 044, 190, 035, 004, 033, 033, 031, 0x30, in1, in2, in3, in4 };


                // gncmd = new byte[] { 000, 001, 001, 048, 000, 001, 000, 095, 096, 093, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 065, 076, 076, 049, 050, 051, 052, 053, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16, 190, 035, 004, 033, 033, 031, 0x30, in1, in2, in3, in4 };

                Int64 intValue = 1;

                Chilkat.Global glob = new Chilkat.Global();
                bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                if (success1 != true)
                {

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
                string K = hexek;

                string IV = "414C4C3132333435" + hexValue;//REN000

                string AAD = "30"+hexek;

                string PT = "01000000065F1F040040B81FFFFF";
                //  string PT = "01000000065F1F040000181DFFFF";
                crypt.EncodingMode = "hex";
                // Set the secret key and IV
                crypt.SetEncodedIV(IV, "hex");
                crypt.SetEncodedKey(K, "hex");

                // Set the additional authenticated data (AAD)
                bool success = crypt.SetEncodedAad(AAD, "hex");

                string ctResult = crypt.EncryptEncoded(PT);
                string tResult = crypt.GetEncodedAuthTag("hex");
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



            }

            // if (progressBar1.Value >= 90)
            //    progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;


            string[] rcvArray = new string[0];

            int payload = 0;


            newline = true;
            int gg = 1;
            //  StrInTextBox = "Sending I - COSEMOpenRequest..."+"  "+"OK";
            // if (connectiontype == "connect")
            // {

            //     backgroundWorker3.ReportProgress(1);
            // }
            //else if (connectiontype == "disconnect")
            // {
            //     backgroundWorker4.ReportProgress(1);
            // }
            backgroundWorker2.ReportProgress(1);
            //  richTextBox1.SelectionColor = Color.Blue;
            // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            //{



            //}

            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            // StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.Send(gncmd);

            connection.ReceiveTimeout = 8000;

            try
            {

                int hh = connection.Receive(recivbuf);


                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i < hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;
                            check = "high";
                            // break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;


                newline = true;
                //  StrInTextBox = "Received UA frame  - ..";

                //  StrInTextBox = StrInTextBox+"  "+"......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(0);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(0);
                //}
                backgroundWorker2.ReportProgress(0);
                //  richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
                //  break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                // if (progressBar1.Value >= 90)
                //     progressBar1.Value = 10;
                // progressBar1.Value = progressBar1.Value + 10;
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

                string a = bytesa[6].ToString();
                string b = bytesa[7].ToString();

                string c = bytesa[bytesa.Length - 3].ToString();
                string d = bytesa[bytesa.Length - 2].ToString();
                string chlastdata = "";
                string enformat = "";
                hexValue = "";
                if (a == Int32.Parse(rcvArray1[6], System.Globalization.NumberStyles.HexNumber).ToString() && b == Int32.Parse(rcvArray1[7], System.Globalization.NumberStyles.HexNumber).ToString() && c == Int32.Parse(rcvArray1[rcvArray1.Length - 3], System.Globalization.NumberStyles.HexNumber).ToString() && d == Int32.Parse(rcvArray1[rcvArray1.Length - 2], System.Globalization.NumberStyles.HexNumber).ToString())
                {

                }
                else
                {

                }

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {

                    newline = true;
                    StrInTextBox = "";
                    //   StrInTextBox = "Received UA frame  - ...(OK)";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(2);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(2);
                    //}
                    backgroundWorker2.ReportProgress(2);
                    // richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //if (StrInTextBox == "Received UA frame  - ...(OK)")
                    //{



                    //}


                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);




                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //  richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (dwnldsuccess == true && check == "high")
                    {
                        try
                        {
                            //bytesa
                            UInt16 i;
                            string passs = "RENESAS_P6wRJ21F";
                            //if (checkBox6.Checked == true)
                            //{
                            //    passs = "RENESAS_ABCDEFGH";
                            //}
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
                            if (comBuffer1[2] == "00")
                            {
                                for (int r = 62; r < comBuffer1.Length; r++)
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
                        catch (Exception o)
                        {
                            StrInTextBox = "";
                            StrInTextBox = "......Corrupted Data";
                            //  richTextBox1.SelectionColor = Color.Red;
                            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                            //  progressBar1.Value = 100;
                        }
                    }
                }
            }

        }
        public void RelayCSOEMnew()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];

            if (invcuntr == true)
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
                // Invcounter = 1;
                Invcounter = Convert.ToInt32(textBox1.Text);
                // Invcounter++;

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
                textBox1.Text = Invcounter.ToString();
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

                //   gncmd = new byte[82] { 126, 160, 080, 003, 065, 016, 254, 080 ,230, 230 ,000, 096, 066, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 001, 166 ,010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133 ,116 ,005, 008, 002, 001, 172, 010, 128, 008, PASS1,PASS2, PASS3,PASS4 ,PASS5, PASS6, PASS7, PASS8, 190, 016, 004, 014, 001, 000, 000, 000, 006, 095, 031, 004, 000, 000, 184, 031, 255, 255, 087, 180, 126 };



                //  gncmd = new byte[80] { 126, 160, 107, b1, 097, 016, 000, 000, 230, 230, 000, 096, 093, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 082, 069, 078, 048, 048, 048, 048, 048, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16, 190, 035, 004, 033, 033, 031, 0x30, in1, in2, in3, in4 };
                //                                            
                gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 095, 096, 093, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 065, 076, 076, 049, 050, 051, 052, 053, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, 117, 051, 070, 032, 008, 001, 068, 068, 099, 025, 008, 021, 051, 035, 069, 044, 190, 035, 004, 033, 033, 031, 0x30, in1, in2, in3, in4 };


                // gncmd = new byte[] { 000, 001, 001, 048, 000, 001, 000, 095, 096, 093, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 065, 076, 076, 049, 050, 051, 052, 053, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 002, 172, 018, 128, 016, PASS1, PASS2, PASS3, PASS4, PASS5, PASS6, PASS7, PASS8, PASS9, PASS10, PASS11, PASS12, PASS13, PASS14, PASS15, PASS16, 190, 035, 004, 033, 033, 031, 0x30, in1, in2, in3, in4 };

                Int64 intValue = 1;

                Chilkat.Global glob = new Chilkat.Global();
                bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                if (success1 != true)
                {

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

                string IV = "414C4C3132333435" + hexValue;//REN000

                string AAD = "305245535F556E69636173744173736330";

                string PT = "01000000065F1F040040B81FFFFF";
                //  string PT = "01000000065F1F040000181DFFFF";
                crypt.EncodingMode = "hex";
                // Set the secret key and IV
                crypt.SetEncodedIV(IV, "hex");
                crypt.SetEncodedKey(K, "hex");

                // Set the additional authenticated data (AAD)
                bool success = crypt.SetEncodedAad(AAD, "hex");

                string ctResult = crypt.EncryptEncoded(PT);
                string tResult = crypt.GetEncodedAuthTag("hex");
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



            }

            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;


            string[] rcvArray = new string[0];

            int payload = 0;


            newline = true;
            int gg = 1;
            StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
            // if (connectiontype == "connect")
            // {

            //     backgroundWorker3.ReportProgress(1);
            // }
            //else if (connectiontype == "disconnect")
            // {
            //     backgroundWorker4.ReportProgress(1);
            // }
            //  backgroundWorker2.ReportProgress(1);
            richTextBox1.SelectionColor = Color.Blue;
            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            //{



            //}

            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];
            Array.Copy(gncmd, comBuffer, gncmd.Length);
            //  Int32 dl = 400;

            //  WaitNSeconds(dl);
            // StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.Send(gncmd);

            connection.ReceiveTimeout = 8000;

            try
            {

                int hh = connection.Receive(recivbuf);


                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i < hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");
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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;
                            check = "high";
                            // break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;


                newline = true;
                //  StrInTextBox = "Received UA frame  - ..";

                StrInTextBox = StrInTextBox + "  " + "......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(0);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(0);
                //}
                //   backgroundWorker2.ReportProgress(0);
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                progressBar1.Value = 100;
                //  break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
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

                string a = bytesa[6].ToString();
                string b = bytesa[7].ToString();

                string c = bytesa[bytesa.Length - 3].ToString();
                string d = bytesa[bytesa.Length - 2].ToString();
                string chlastdata = "";
                string enformat = "";
                hexValue = "";
                if (a == Int32.Parse(rcvArray1[6], System.Globalization.NumberStyles.HexNumber).ToString() && b == Int32.Parse(rcvArray1[7], System.Globalization.NumberStyles.HexNumber).ToString() && c == Int32.Parse(rcvArray1[rcvArray1.Length - 3], System.Globalization.NumberStyles.HexNumber).ToString() && d == Int32.Parse(rcvArray1[rcvArray1.Length - 2], System.Globalization.NumberStyles.HexNumber).ToString())
                {

                }
                else
                {

                }

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {

                    newline = true;
                    StrInTextBox = "";
                    StrInTextBox = "Received UA frame  - ...(OK)";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(2);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(2);
                    //}
                    //   backgroundWorker2.ReportProgress(2);
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //if (StrInTextBox == "Received UA frame  - ...(OK)")
                    //{



                    //}


                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);




                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //  richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (dwnldsuccess == true && check == "high")
                    {
                        try
                        {
                            //bytesa
                            UInt16 i;
                            string passs = "RENESAS_P6wRJ21F";
                            //if (checkBox6.Checked == true)
                            //{
                            //    passs = "RENESAS_ABCDEFGH";
                            //}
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
                            if (comBuffer1[2] == "00")
                            {
                                for (int r = 62; r < comBuffer1.Length; r++)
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
                            desrpytnew(key, buffer, da);

                        }
                        catch (Exception o)
                        {
                            StrInTextBox = "";
                            StrInTextBox = "......Corrupted Data";
                            //  richTextBox1.SelectionColor = Color.Red;
                            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                            progressBar1.Value = 100;
                        }
                    }
                }
            }

        }
        public void desrpyt(byte[] innn, byte[] bb, string dd)
        {
            try
            {
                Array.Clear(recivbuf, 0, recivbuf.Length);
                string[] rcvArray1 = new string[0];
                int attemp = 0;
                bool dwnldsuccess = false, realdata = false;
                string chckdata = "";
                byte checksum = 0;
                string ch;
                byte[] buffer = new byte[16];
                Invcounter = Convert.ToInt32(textBox1.Text);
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
                textBox1.Text = Invcounter.ToString();
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

                byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 050, 203, 48, 48, in1, in2, in3, in4 };


                Int64 intValue = 1;



                Chilkat.Global glob = new Chilkat.Global();
                bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                if (success1 != true)
                {

                }

                int status = glob.UnlockStatus;


                Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

                crypt.CryptAlgorithm = "aes";

                crypt.CipherMode = "gcm";

                crypt.KeyLength = 128;

                string K = "5245535F556E69636173744173736330";

                string IV = "414C4C3132333435" + hexValue;//REN000

                string AAD = "305245535F556E69636173744173736330";


                string PT = "C301C1000F0000280000FF01010910" + dd;


                crypt.EncodingMode = "hex";

                crypt.SetEncodedIV(IV, "hex");
                crypt.SetEncodedKey(K, "hex");


                bool success = crypt.SetEncodedAad(AAD, "hex");

                string ctResult = crypt.EncryptEncoded(PT);
                string tResult = crypt.GetEncodedAuthTag("hex");
                for (int r = 0; r < ctResult.Length; )
                {
                    byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;

                }
                for (int r = 0; r < tResult.Length - 8; )
                {
                    byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;

                }
                //   if (progressBar1.Value >= 90)
                //      progressBar1.Value = 10;
                //  progressBar1.Value = progressBar1.Value + 10;
                string[] rcvArray = new string[0];

                int payload = 0;
                StrInTextBox = "";
                newline = true;
                //  StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(1);
                //}
                backgroundWorker2.ReportProgress(1);
                //   richTextBox1.SelectionColor = Color.Blue;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                if (StrInTextBox == "Sending I - COSEMOpenRequest...")
                {


                }

                connection.Send(gncmd);
                newline = true;
                int bytes = gncmd.Length;

                byte[] comBuffer = new byte[bytes];

                Array.Copy(gncmd, comBuffer, gncmd.Length);

                //  StrInTextBox = ByteToHex(comBuffer);
                //richTextBox1.SelectionColor = Color.Blue;
                // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                connection.ReceiveTimeout = 5000;
                //   while (true)
                // {
                try
                {
                    int hh = connection.Receive(recivbuf);

                    if (recivbuf.Length != 0)
                    {
                        for (int i = 0; i <= hh; i++)
                        {
                            string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                            else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                            {
                                string pay = chckdata.Substring(12, 4);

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

                                string allst = SupportedParaInBin;
                                string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                                Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                                payload = ftday1;

                                realdata = true;


                            }
                            if (realdata == true && rcvArray1.Length == payload + 8)
                            {
                                dwnldsuccess = true;

                                break;
                            }

                        }
                    }

                }
                catch (TimeoutException o)
                {
                    attemp++;
                    dwnldsuccess = false;
                    StrInTextBox = "";
                    newline = true;
                    //  StrInTextBox = "Received UA frame  - ..";

                    //  StrInTextBox = StrInTextBox + "......NOT OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(0);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(0);
                    //}
                    backgroundWorker2.ReportProgress(0);
                    // richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //   progressBar1.Value = 100;
                    // break;
                }

                //  }
                if (dwnldsuccess == true)
                {
                    //   if (progressBar1.Value >= 90)
                    //       progressBar1.Value = 10;
                    //   progressBar1.Value = progressBar1.Value + 10;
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

                    if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                    {

                    }
                    else
                    {

                    }
                    // }
                    if (rcvArray1.Length != 0 && dwnldsuccess == true)
                    {
                        StrInTextBox = "";
                        newline = true;
                        //   StrInTextBox = "Received UA frame  - ...(OK)";
                        //if (connectiontype == "connect")
                        //{

                        //    backgroundWorker3.ReportProgress(2);
                        //}
                        //else if (connectiontype == "disconnect")
                        //{
                        //    backgroundWorker4.ReportProgress(2);
                        //}
                        backgroundWorker2.ReportProgress(2);
                        //  richTextBox1.SelectionColor = Color.Red;
                        //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                        if (StrInTextBox == "Received UA frame  - ...(OK)")
                        {



                        }



                        newline = true;

                        int bytes1 = rcvArray1.Length;
                        StrInTextBox = "";

                        string[] comBuffer1 = new string[bytes1];

                        Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                        //for (int r = 0; r < comBuffer1.Length; r++)
                        //{
                        //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                        //}
                        //  richTextBox1.SelectionColor = Color.Red;
                        // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                        aseass = true;
                        //for (int r = 18; r < bytesa.Length; r++)
                        //{
                        //    Array.Resize(ref gncmd, gncmd.Length + 1);
                        //    gncmd[gncmd.Length - 1] = bytesa[r];
                        //}
                        //    AES_ECB_decrypt(gncmd, innn, buffer, 16);
                        string passch = "";

                        for (int u = 0; u < buffer.Length; u++)
                        {
                            passch = passch + buffer[u];
                        }
                    }

                }
            }
            catch (Exception o)
            {
                //  StrInTextBox = "";
                //  StrInTextBox = "......Corrupted Data";
                //  richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
            }

        }
        public void desrpytnew(byte[] innn, byte[] bb, string dd)
        {
            try
            {
                Array.Clear(recivbuf, 0, recivbuf.Length);
                string[] rcvArray1 = new string[0];
                int attemp = 0;
                bool dwnldsuccess = false, realdata = false;
                string chckdata = "";
                byte checksum = 0;
                string ch;
                byte[] buffer = new byte[16];
                Invcounter = Convert.ToInt32(textBox1.Text);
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
                textBox1.Text = Invcounter.ToString();
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

                byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 050, 203, 48, 48, in1, in2, in3, in4 };


                Int64 intValue = 1;



                Chilkat.Global glob = new Chilkat.Global();
                bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                if (success1 != true)
                {

                }

                int status = glob.UnlockStatus;


                Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

                crypt.CryptAlgorithm = "aes";

                crypt.CipherMode = "gcm";

                crypt.KeyLength = 128;

                string K = "5245535F556E69636173744173736330";

                string IV = "414C4C3132333435" + hexValue;//REN000

                string AAD = "305245535F556E69636173744173736330";


                string PT = "C301C1000F0000280000FF01010910" + dd;


                crypt.EncodingMode = "hex";

                crypt.SetEncodedIV(IV, "hex");
                crypt.SetEncodedKey(K, "hex");


                bool success = crypt.SetEncodedAad(AAD, "hex");

                string ctResult = crypt.EncryptEncoded(PT);
                string tResult = crypt.GetEncodedAuthTag("hex");
                for (int r = 0; r < ctResult.Length; )
                {
                    byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;

                }
                for (int r = 0; r < tResult.Length - 8; )
                {
                    byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS111;
                    r = r + 2;

                }
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                string[] rcvArray = new string[0];

                int payload = 0;
                StrInTextBox = "";
                newline = true;
                StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(1);
                //}
                //  backgroundWorker2.ReportProgress(1);
                richTextBox1.SelectionColor = Color.Blue;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                if (StrInTextBox == "Sending I - COSEMOpenRequest...")
                {


                }

                connection.Send(gncmd);
                newline = true;
                int bytes = gncmd.Length;

                byte[] comBuffer = new byte[bytes];

                Array.Copy(gncmd, comBuffer, gncmd.Length);

                //  StrInTextBox = ByteToHex(comBuffer);
                //richTextBox1.SelectionColor = Color.Blue;
                // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                connection.ReceiveTimeout = 5000;
                //   while (true)
                // {
                try
                {
                    int hh = connection.Receive(recivbuf);

                    if (recivbuf.Length != 0)
                    {
                        for (int i = 0; i <= hh; i++)
                        {
                            string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                            else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                            {
                                string pay = chckdata.Substring(12, 4);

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

                                string allst = SupportedParaInBin;
                                string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                                Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                                payload = ftday1;

                                realdata = true;


                            }
                            if (realdata == true && rcvArray1.Length == payload + 8)
                            {
                                dwnldsuccess = true;

                                break;
                            }

                        }
                    }

                }
                catch (TimeoutException o)
                {
                    attemp++;
                    dwnldsuccess = false;
                    StrInTextBox = "";
                    newline = true;
                    //  StrInTextBox = "Received UA frame  - ..";

                    StrInTextBox = StrInTextBox + "......NOT OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(0);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(0);
                    //}
                    //  backgroundWorker2.ReportProgress(0);
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //   progressBar1.Value = 100;
                    // break;
                }

                //  }
                if (dwnldsuccess == true)
                {
                    if (progressBar1.Value >= 90)
                        progressBar1.Value = 10;
                    progressBar1.Value = progressBar1.Value + 10;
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

                    if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                    {

                    }
                    else
                    {

                    }
                    // }
                    if (rcvArray1.Length != 0 && dwnldsuccess == true)
                    {
                        StrInTextBox = "";
                        newline = true;
                        StrInTextBox = "Received UA frame  - ...(OK)";
                        //if (connectiontype == "connect")
                        //{

                        //    backgroundWorker3.ReportProgress(2);
                        //}
                        //else if (connectiontype == "disconnect")
                        //{
                        //    backgroundWorker4.ReportProgress(2);
                        //}
                        //  backgroundWorker2.ReportProgress(2);
                        richTextBox1.SelectionColor = Color.Red;
                        richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                        if (StrInTextBox == "Received UA frame  - ...(OK)")
                        {



                        }



                        newline = true;

                        int bytes1 = rcvArray1.Length;
                        StrInTextBox = "";

                        string[] comBuffer1 = new string[bytes1];

                        Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                        //for (int r = 0; r < comBuffer1.Length; r++)
                        //{
                        //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                        //}
                        //  richTextBox1.SelectionColor = Color.Red;
                        // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                        aseass = true;
                        //for (int r = 18; r < bytesa.Length; r++)
                        //{
                        //    Array.Resize(ref gncmd, gncmd.Length + 1);
                        //    gncmd[gncmd.Length - 1] = bytesa[r];
                        //}
                        //    AES_ECB_decrypt(gncmd, innn, buffer, 16);
                        string passch = "";

                        for (int u = 0; u < buffer.Length; u++)
                        {
                            passch = passch + buffer[u];
                        }
                    }

                }
            }
            catch (Exception o)
            {
                //  StrInTextBox = "";
                //  StrInTextBox = "......Corrupted Data";
                //  richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
            }

        }
        public void relayconnectcmd()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 034, 203, 32, 48, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";

            string PT = "C301C10046000060030AFF02010F00";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            //  if (progressBar1.Value >= 90)
            //       progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            StrInTextBox = "";
            StrInTextBox = "Sending I - Action..." + " " + "OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(4);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(4);
            //}
            backgroundWorker2.ReportProgress(4);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            // StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 5000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                //if (recivbuf.Length > 1 && recivbuf[0] == 65)
                //{
                //    Array.Clear(recivbuf, 0, recivbuf.Length);
                //    connection.ReceiveTimeout = 3000;
                //    hh = connection.Receive(recivbuf);
                //}
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                StrInTextBox = "Received Action Response  - ..";
                // StrInTextBox = "Sending I - Action..." + " " + "OK";
                StrInTextBox = StrInTextBox + "......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-1);
                //}
                backgroundWorker2.ReportProgress(-1);
                // richTextBox1.SelectionColor = Color.Red;
                // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //   progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                //  if (progressBar1.Value >= 90)
                //      progressBar1.Value = 10;
                //  progressBar1.Value = progressBar1.Value + 10;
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

                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    backrelay = true;
                    newline = true;
                    StrInTextBox = "";
                    StrInTextBox = "Received Action Response  - ..OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(5);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(5);
                    //}
                    backgroundWorker2.ReportProgress(5);
                    //   richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    highIPV6DIS();

                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        public void relayconnectcmdnew()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 034, 203, 32, 48, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";

            string PT = "C301C10046000060030AFF02010F00";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            StrInTextBox = "";
            StrInTextBox = "Sending I - Action..." + " " + "OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(4);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(4);
            //}
            //  backgroundWorker2.ReportProgress(4);
            richTextBox1.SelectionColor = Color.Blue;
            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            // StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 5000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                //if (recivbuf.Length > 1 && recivbuf[0] == 65)
                //{
                //    Array.Clear(recivbuf, 0, recivbuf.Length);
                //    connection.ReceiveTimeout = 3000;
                //    hh = connection.Receive(recivbuf);
                //}
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                StrInTextBox = "Received Action Response  - ..";
                // StrInTextBox = "Sending I - Action..." + " " + "OK";
                StrInTextBox = StrInTextBox + "......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-1);
                //}
                //   backgroundWorker2.ReportProgress(-1);
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //   progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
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

                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    backrelay = true;
                    newline = true;
                    StrInTextBox = "";
                    StrInTextBox = "Received Action Response  - ..OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(5);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(5);
                    //}
                    //   backgroundWorker2.ReportProgress(5);
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    highIPV6DISnew();

                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        bool backrelay = false;
        bool relaystate = false;
        public void setrelayconnectState()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 034, 203, 32, 48, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";

            string PT = "C101C10046000060030AFF04001604";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            //  if (progressBar1.Value >= 90)
            //       progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            StrInTextBox = "";
       
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

        
            connection.ReceiveTimeout = 5000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

               
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                //  StrInTextBox = "Received Action Response  - ..";
                // StrInTextBox = "Sending I - Action..." + " " + "OK";
                //   StrInTextBox = StrInTextBox + "......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-1);
                //}
                backgroundWorker2.ReportProgress(-1);
                // richTextBox1.SelectionColor = Color.Red;
                // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                //  if (progressBar1.Value >= 90)
                //      progressBar1.Value = 10;
                // progressBar1.Value = progressBar1.Value + 10;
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

                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    relaystate = true;
                    newline = true;
                    StrInTextBox = "";
                    //   StrInTextBox = "Received Action Response  - ..OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(5);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(5);
                    //}
                    backgroundWorker2.ReportProgress(5);
                    //   richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //  highIPV6DIS();

                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        public void setrelayconnectStatenew()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 034, 203, 32, 48, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";

            string PT = "C101C10046000060030AFF04000F04";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            StrInTextBox = "";
            StrInTextBox = "Sending I - Action..." + " " + "OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(4);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(4);
            //}
            //    backgroundWorker2.ReportProgress(4);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            // StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 5000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                //if (recivbuf.Length > 1 && recivbuf[0] == 65)
                //{
                //    Array.Clear(recivbuf, 0, recivbuf.Length);
                //    connection.ReceiveTimeout = 3000;
                //    hh = connection.Receive(recivbuf);
                //}
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                //  StrInTextBox = "Received Action Response  - ..";
                // StrInTextBox = "Sending I - Action..." + " " + "OK";
                //   StrInTextBox = StrInTextBox + "......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-1);
                //}
                backgroundWorker2.ReportProgress(-1);
                // richTextBox1.SelectionColor = Color.Red;
                // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                //  if (progressBar1.Value >= 90)
                //      progressBar1.Value = 10;
                // progressBar1.Value = progressBar1.Value + 10;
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

                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    relaystate = true;
                    newline = true;
                    StrInTextBox = "";
                    //   StrInTextBox = "Received Action Response  - ..OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(5);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(5);
                    //}
                    //   backgroundWorker2.ReportProgress(5);
                    //   richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //  highIPV6DIS();

                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        public void setrelaydissconnectStatenew()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 034, 203, 32, 48, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";

            string PT = "C101C10046000060030AFF04000F06";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            //  if (progressBar1.Value >= 90)
            //       progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            StrInTextBox = "";
            StrInTextBox = "Sending I - Action..." + " " + "OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(4);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(4);
            //}
            //   backgroundWorker2.ReportProgress(4);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            // StrInTextBox = ByteToHex(comBuffer);
            richTextBox1.SelectionColor = Color.Blue;
            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 5000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                //if (recivbuf.Length > 1 && recivbuf[0] == 65)
                //{
                //    Array.Clear(recivbuf, 0, recivbuf.Length);
                //    connection.ReceiveTimeout = 3000;
                //    hh = connection.Receive(recivbuf);
                //}
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                StrInTextBox = "Received Action Response  - ..";
                // StrInTextBox = "Sending I - Action..." + " " + "OK";
                StrInTextBox = StrInTextBox + "......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-1);
                //}
                //  backgroundWorker2.ReportProgress(-1);
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                // progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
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

                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    relaystate = true;
                    newline = true;
                    //  StrInTextBox = "";
                    StrInTextBox = "Received Action Response  - ..OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(5);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(5);
                    //}
                    //  backgroundWorker2.ReportProgress(5);
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //  highIPV6DIS();

                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        public void setrelaydissconnectState()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 034, 203, 32, 48, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";

            string PT = "C101C10046000060030AFF04000F06";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            //  if (progressBar1.Value >= 90)
            //       progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            StrInTextBox = "";
            //  StrInTextBox = "Sending I - Action..."+" "+"OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(4);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(4);
            //}
            backgroundWorker2.ReportProgress(4);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            // StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 5000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                //if (recivbuf.Length > 1 && recivbuf[0] == 65)
                //{
                //    Array.Clear(recivbuf, 0, recivbuf.Length);
                //    connection.ReceiveTimeout = 3000;
                //    hh = connection.Receive(recivbuf);
                //}
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                // StrInTextBox = "Received Action Response  - ..";
                // StrInTextBox = "Sending I - Action..." + " " + "OK";
                //   StrInTextBox = StrInTextBox+"......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-1);
                //}
                backgroundWorker2.ReportProgress(-1);
                // richTextBox1.SelectionColor = Color.Red;
                // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                // progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                // if (progressBar1.Value >= 90)
                //    progressBar1.Value = 10;
                // progressBar1.Value = progressBar1.Value + 10;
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

                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    relaystate = true;
                    newline = true;
                    //  StrInTextBox = "";
                    //  StrInTextBox = "Received Action Response  - ..OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(5);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(5);
                    //}
                    backgroundWorker2.ReportProgress(5);
                    //   richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //  highIPV6DIS();

                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        public void relaydiscconnectcmd()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 034, 203, 32, 48, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";
            string PT = "C301C10046000060030AFF01010F00";
            //   string PT = "C301C10046000060030AFF02010F00";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            //   if (progressBar1.Value >= 90)
            //       progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            //   StrInTextBox = "Sending I - ActionRequest..." + "OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(4);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(4);
            //}
            backgroundWorker2.ReportProgress(4);
            // StrInTextBox = "Received Action Response  - ..";
            //   richTextBox1.SelectionColor = Color.Blue;
            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            //   StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 5000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                //if (recivbuf.Length > 1 && recivbuf[0] == 65)
                //{
                //    Array.Clear(recivbuf, 0, recivbuf.Length);
                //    connection.ReceiveTimeout = 3000;
                //    hh = connection.Receive(recivbuf);
                //}
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                //   StrInTextBox = "Received Action Response  - ..";

                //  StrInTextBox = StrInTextBox+"......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-1);
                //}
                backgroundWorker2.ReportProgress(-1);
                //  richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                // if (progressBar1.Value >= 90)
                //     progressBar1.Value = 10;
                //  progressBar1.Value = progressBar1.Value + 10;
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

                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    backrelay = true;
                    newline = true;
                    //  StrInTextBox = "Received Action Response  - ..";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(5);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(5);
                    //}
                    backgroundWorker2.ReportProgress(5);
                    //   richTextBox1.SelectionColor = Color.Red;
                    //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //  richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    highIPV6DIS();
                    //for (int r = 18; r < bytesa.Length; r++)
                    //{
                    //    Array.Resize(ref gncmd, gncmd.Length + 1);
                    //    gncmd[gncmd.Length - 1] = bytesa[r];
                    //}
                    //    AES_ECB_decrypt(gncmd, innn, buffer, 16);
                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        public void relaydiscconnectcmdnew()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 034, 203, 32, 48, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";
            string PT = "C301C10046000060030AFF01010F00";
            //   string PT = "C301C10046000060030AFF02010F00";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            StrInTextBox = "Sending I - ActionRequest..." + "OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(4);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(4);
            //}
            //  backgroundWorker2.ReportProgress(4);
            // StrInTextBox = "Received Action Response  - ..";
            richTextBox1.SelectionColor = Color.Blue;
            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            //   StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 5000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                //if (recivbuf.Length > 1 && recivbuf[0] == 65)
                //{
                //    Array.Clear(recivbuf, 0, recivbuf.Length);
                //    connection.ReceiveTimeout = 3000;
                //    hh = connection.Receive(recivbuf);
                //}
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                StrInTextBox = "Received Action Response  - ..";

                StrInTextBox = StrInTextBox + "......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-1);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-1);
                //}
                //  backgroundWorker2.ReportProgress(-1);
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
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

                if (bytesa[6].ToString("X") == rcvArray1[6] && bytesa[7].ToString("X") == rcvArray1[7] && bytesa[bytesa.Length - 3].ToString("X") == rcvArray1[rcvArray1.Length - 3] && bytesa[bytesa.Length - 2].ToString("X") == rcvArray1[rcvArray1.Length - 2])
                {

                }
                else
                {

                }
                // }
                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    backrelay = true;
                    newline = true;
                    StrInTextBox = "Received Action Response  - ..OK";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(5);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(5);
                    //}
                    //  backgroundWorker2.ReportProgress(5);
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //  richTextBox1.SelectionColor = Color.Red;
                    //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    highIPV6DISnew();
                    //for (int r = 18; r < bytesa.Length; r++)
                    //{
                    //    Array.Resize(ref gncmd, gncmd.Length + 1);
                    //    gncmd[gncmd.Length - 1] = bytesa[r];
                    //}
                    //    AES_ECB_decrypt(gncmd, innn, buffer, 16);
                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        public void highIPV6DIS()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 042, 098, 040, 128, 001, 000, 190, 035, 004, 033, 033, 031, 048, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";

            string PT = "01000000065F1F040000181DFFFF";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            //    if (progressBar1.Value >= 90)
            //       progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            //  StrInTextBox = "";
            //  StrInTextBox = "Sending I - Disc......OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(6);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(6);
            //}
            backgroundWorker2.ReportProgress(6);

            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            //   StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 3000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                if (recivbuf.Length > 1 && recivbuf[0] == 65)
                {
                    Array.Clear(recivbuf, 0, recivbuf.Length);
                    connection.ReceiveTimeout = 3000;
                    hh = connection.Receive(recivbuf);
                }
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                //  StrInTextBox = "Received Disc frame  - ..";

                //  StrInTextBox = StrInTextBox+"......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-2);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-2);
                //}
                backgroundWorker2.ReportProgress(-2);
                // richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                // if (progressBar1.Value >= 90)
                //     progressBar1.Value = 10;
                //  progressBar1.Value = progressBar1.Value + 10;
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
                    //   StrInTextBox = "";
                    //    StrInTextBox = "Received Disc frame  - ...(OK)";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(7);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(7);
                    //}
                    backgroundWorker2.ReportProgress(7);
                    //  richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //  richTextBox1.SelectionColor = Color.Red;
                    //      richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    aseass = true;
                    //for (int r = 18; r < bytesa.Length; r++)
                    //{
                    //    Array.Resize(ref gncmd, gncmd.Length + 1);
                    //    gncmd[gncmd.Length - 1] = bytesa[r];
                    //}
                    //    AES_ECB_decrypt(gncmd, innn, buffer, 16);
                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        public void highIPV6DISnew()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] buffer = new byte[16];
            Invcounter = Convert.ToInt32(textBox1.Text);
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
            textBox1.Text = Invcounter.ToString();
            byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
            byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
            byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
            byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);

            byte[] gncmd = new byte[] { 000, 001, 000, 048, 000, 001, 000, 042, 098, 040, 128, 001, 000, 190, 035, 004, 033, 033, 031, 048, in1, in2, in3, in4 };


            Int64 intValue = 1;



            Chilkat.Global glob = new Chilkat.Global();
            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
            if (success1 != true)
            {

            }

            int status = glob.UnlockStatus;


            Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

            crypt.CryptAlgorithm = "aes";

            crypt.CipherMode = "gcm";

            crypt.KeyLength = 128;

            string K = "5245535F556E69636173744173736330";

            string IV = "414C4C3132333435" + hexValue;//REN000

            string AAD = "305245535F556E69636173744173736330";

            string PT = "01000000065F1F040000181DFFFF";


            crypt.EncodingMode = "hex";

            crypt.SetEncodedIV(IV, "hex");
            crypt.SetEncodedKey(K, "hex");


            bool success = crypt.SetEncodedAad(AAD, "hex");

            string ctResult = crypt.EncryptEncoded(PT);
            string tResult = crypt.GetEncodedAuthTag("hex");
            for (int r = 0; r < ctResult.Length; )
            {
                byte PASS111 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            for (int r = 0; r < tResult.Length - 8; )
            {
                byte PASS111 = Convert.ToByte(tResult.Substring(r, 2), 16);
                Array.Resize(ref gncmd, gncmd.Length + 1);
                gncmd[gncmd.Length - 1] = PASS111;
                r = r + 2;

            }
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string[] rcvArray = new string[0];

            int payload = 0;

            newline = true;
            //  StrInTextBox = "";
            StrInTextBox = "Sending I - Disc......OK";
            //if (connectiontype == "connect")
            //{

            //    backgroundWorker3.ReportProgress(6);
            //}
            //else if (connectiontype == "disconnect")
            //{
            //    backgroundWorker4.ReportProgress(6);
            //}
            // backgroundWorker2.ReportProgress(6);

            if (StrInTextBox == "Sending I - COSEMOpenRequest...")
            {


            }

            connection.Send(gncmd);
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];

            Array.Copy(gncmd, comBuffer, gncmd.Length);

            //   StrInTextBox = ByteToHex(comBuffer);
            richTextBox1.SelectionColor = Color.Blue;
            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 3000;
            //   while (true)
            // {
            try
            {
                int hh = connection.Receive(recivbuf);

                if (recivbuf.Length > 1 && recivbuf[0] == 65)
                {
                    Array.Clear(recivbuf, 0, recivbuf.Length);
                    connection.ReceiveTimeout = 3000;
                    hh = connection.Receive(recivbuf);
                }
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001003000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;


                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;

                            break;
                        }

                    }
                }

            }
            catch (SocketException o)
            {
                attemp++;
                dwnldsuccess = false;

                newline = true;
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......NOT OK";
                //if (connectiontype == "connect")
                //{

                //    backgroundWorker3.ReportProgress(-2);
                //}
                //else if (connectiontype == "disconnect")
                //{
                //    backgroundWorker4.ReportProgress(-2);
                //}
                // backgroundWorker2.ReportProgress(-2);
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                //  progressBar1.Value = 100;
                // break;
            }

            //  }
            if (dwnldsuccess == true)
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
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
                    //   StrInTextBox = "";
                    StrInTextBox = "Received Disc frame  - ...(OK)";
                    //if (connectiontype == "connect")
                    //{

                    //    backgroundWorker3.ReportProgress(7);
                    //}
                    //else if (connectiontype == "disconnect")
                    //{
                    //    backgroundWorker4.ReportProgress(7);
                    //}
                    //   backgroundWorker2.ReportProgress(7);
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    if (StrInTextBox == "Received UA frame  - ...(OK)")
                    {



                    }



                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //  richTextBox1.SelectionColor = Color.Red;
                    //      richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    aseass = true;
                    //for (int r = 18; r < bytesa.Length; r++)
                    //{
                    //    Array.Resize(ref gncmd, gncmd.Length + 1);
                    //    gncmd[gncmd.Length - 1] = bytesa[r];
                    //}
                    //    AES_ECB_decrypt(gncmd, innn, buffer, 16);
                    string passch = "";

                    for (int u = 0; u < buffer.Length; u++)
                    {
                        passch = passch + buffer[u];
                    }
                }

            }

        }
        bool aseass = false;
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
        string datatype11;
        Int32 datalnth;
        //  string clidd;
        string check = "";
        byte atbyte;
        string hexValue;
        string bytee;
        string hlspass;
        IPAddress ipa;
        IPEndPoint ipeh;
        Socket connection;
        string mode;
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
        //  string clidd;
        private void PUSH_DATA_Load(object sender, EventArgs e)
        {
            string path = @"C:\PUSH";
            if (!Directory.Exists(path))
            {
                DirectoryInfo di = Directory.CreateDirectory(path);
            }
            DirectoryInfo d = new DirectoryInfo(@"C:\PUSH");
            FileInfo[] Files = d.GetFiles("*");
            string str = "";
            foreach (FileInfo file in Files)
            {
                string[] hh = new string[0];

                hh = file.Name.Split('_', '\r');

                // mtr = hh[0];
                Int32 sc = Convert.ToInt32(hh[1]);
                DateTime date3, date2;
                date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                date2 = date2.AddSeconds(sc);
                string lastdate = date2.ToShortDateString() + " " + date2.ToLongTimeString();
                StrInTextBox = hh[0] + "  updated on " + " " + lastdate + " " + "ago";
                listBox1.Items.Add(StrInTextBox);
            }
        }

        public void counter()
        {
            // Invocationcounter();
            NOIPV6CSOEM();
            incompletedata = false;



            mode = "low";
            if (mode == "low")
            {
                clidd = "32";
                bytee = "1byte";
            }
            else if (mode == "no")
            {
                clidd = "16";
                bytee = "1byte";
            }
            else if (mode == "high")
            {
                clidd = "48";
                bytee = "1byte";
            }
            UInt64 chh = 01;
            string lid = "1";
            string pid = "17";
            UInt32 soadd = Convert.ToUInt32(lid);

            UInt32 doubbled = soadd << 1;
            chh = doubbled ^ chh;
            soadd1 = chh.ToString("X");
            if (soadd1.Length == 1)
            {
                soadd1 = "0" + soadd1;
            }
            chh = 01;
            UInt32 cliadd = Convert.ToUInt32(clidd);

            UInt32 doubbled1 = cliadd << 1;
            chh = doubbled1 ^ chh;
            cliadd1 = chh.ToString("X");

            ipa = IPAddress.Parse("2402:3a80:1700:ce8::2");
            ipeh = new IPEndPoint(ipa, 4059);
            // while (connection.Connected == true||connection==null)
            while (connection.Connected == false && connection != null)
            {
                try
                {
                    connection = new Socket(
                         AddressFamily.InterNetworkV6,
                         SocketType.Stream,
                         ProtocolType.Tcp);
                    connection.Connect(ipeh);
                }
                catch (Exception o)
                {

                }
            }
            if (connection.Connected)
            {

                IPV6CSOEM();
            }
            // }
        }
        public void IPV6CSOEM()
        {

            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];

            if (mode == "low")
            {
                string PAS = textBox1.Text;
                byte b1 = Convert.ToByte(soadd1.Substring(0, 2), 16);
                byte b2 = Convert.ToByte(cliadd1.Substring(0, 2), 16);
                byte lenpass = Convert.ToByte(Convert.ToChar(textBox1.Text.Length));

                gncmd = new byte[] { 0, 1, 0, 32, 0, 1, 0, 0, 096, 073, 161, 009, 006, 007, 096, 133, 116, 005, 008, 001, 003, 166, 010, 004, 008, 049, 050, 051, 052, 053, 054, 055, 056, 138, 002, 007, 128, 139, 007, 096, 133, 116, 005, 008, 002, 001, 172, 010, 128, lenpass };

                for (int r = 0; r < textBox1.Text.Length; r++)
                {
                    byte PASS11 = Convert.ToByte(Convert.ToChar(textBox1.Text.Substring(r, 1)));
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS11;

                }

                Int64 intValue = 0;

                Invcounter = intValue;
                Invcounter++;
                string hexValue = intValue.ToString("X");
                if (hexValue.Length < 8)
                {
                    int ln = 8 - hexValue.Length;
                    for (int y = 0; y < ln; y++)
                    {
                        hexValue = "0" + hexValue;
                    }
                }
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
                Chilkat.Global glob = new Chilkat.Global();
                bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                if (success1 != true)
                {

                }

                int status = glob.UnlockStatus;


                Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

                crypt.CryptAlgorithm = "aes";

                crypt.CipherMode = "gcm";

                crypt.KeyLength = 128;

                string K = "5245535F556E69636173744173736330";

                string IV = "3132333435363738" + hexValue;

                string AAD = "305245535F556E69636173744173736330";

                string PT = "01000000065F1F040000181DFFFF";

                crypt.EncodingMode = "hex";

                crypt.SetEncodedIV(IV, "hex");
                crypt.SetEncodedKey(K, "hex");

                bool success = crypt.SetEncodedAad(AAD, "hex");

                string ctResult = crypt.EncryptEncoded(PT);
                byte[] gncmdd1 = new byte[] { 190, 023, 004, 021, 033, 019, 032, in1, in2, in3, in4 };
                for (int r = 0; r < gncmdd1.Length; r++)
                {

                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = gncmdd1[r];

                }
                for (int r = 0; r < ctResult.Length; )
                {
                    byte PASS11 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS11;
                    r = r + 2;

                }

                Int32 tln = gncmd.Length - 8;
                gncmd[7] = (byte)tln;

            }


            string[] rcvArray = new string[0];

            int payload = 0;
            connection.Send(gncmd);

            newline = true;
            richTextBox1.SelectionColor = Color.Blue;
            StrInTextBox = "Sending I - COSEMOpenRequest...";

            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

            //  textBox2.ForeColor = Color.Red;


            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];


            Array.Copy(gncmd, comBuffer, gncmd.Length);
            StrInTextBox = ByteToHex(comBuffer);
            richTextBox1.SelectionColor = Color.Blue;
            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //  textBox2.ForeColor = Color.Red;
            connection.ReceiveTimeout = 5000;


            try
            {
                int hh = connection.Receive(recivbuf);
                //  int hh = tc.Client.Receive(recivbuf);

                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");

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
                        else if (chckdata.Length == 16 && chckdata.Contains("000100010020"))
                        {
                            string pay = chckdata.Substring(12, 4);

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
                            //  string g1 = SupportedParaInBin1.Remove(0, 5);
                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;

                        }
                        if (realdata == true && rcvArray.Length == payload)
                        {
                            dwnldsuccess = true;


                        }

                    }
                }

            }
            catch (TimeoutException o)
            {
                //  File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                attemp++;
                dwnldsuccess = false;


                newline = true;
                StrInTextBox = "Received UA frame  - ..";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                StrInTextBox = "......NOT OK";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                checkcosem = false;
            }

            // }
            if (dwnldsuccess == true)
            {
                //  textBox9.Text = Invcounter.ToString();
                byte[] bytesa = new byte[rcvArray1.Length];

                byte cm = 1;

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    connect.Enabled = true;
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";

                    //  textBox2.ForeColor = Color.Red;
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                    checkcosem = true;

                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    for (int r = 0; r < comBuffer1.Length; r++)
                    {
                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    }
                    //  textBox2.ForeColor = Color.Red;
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                }

                IPV6di();
            }

        }
        void NOIPV6CSOEMCMD()
        {

            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];



            gncmd = new byte[] { 0x00, 0x01, 0x00, 0x10, 0x00, 0x01, 0x00, 0x1f, 0x60, 0x1d, 0xa1, 0x09, 0x06, 0x07, 0x60, 0x85, 0x74, 0x05, 0x08, 0x01, 0x01, 0xbe, 0x10, 0x04, 0x0e, 0x01, 0x00, 0x00, 0x00, 0x06, 0x5f, 0x1f, 0x04, 0x00, 0x00, 0x18, 0x1d, 0xff, 0xff };
            string[] rcvArray = new string[0];

            int payload = 0;
            connection.Send(gncmd);

            newline = true;
            //    richTextBox1.SelectionColor = Color.Blue;
            StrInTextBox = "Sending I - COSEMOpenRequest...";

               richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //     textBox5.Text = Environment.NewLine + StrInTextBox;
            //  backgroundWorker2_ProgressChanged_1
            //   backgroundWorker2.ReportProgress_1(1);

          //  backgroundWorker1.ReportProgress(1);
            // textBox2.ForeColor = Color.Red;
            //  this.Invoke(new EventHandler(DisplayText));

            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];


            Array.Copy(gncmd, comBuffer, gncmd.Length);
            //   StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //  StrInTextBox = Environment.NewLine + StrInTextBox;
            //   textBox5.Text = Environment.NewLine + StrInTextBox;
            //  if (progressBar1.Value >= 90)
            //      progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;
            connection.ReceiveTimeout = 5000;

            try
            {
                int hh = connection.Receive(recivbuf);

                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i < hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");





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
                        }//00 01 00 01 00 10 00
                        else if (chckdata.Length == 16 && chckdata.Contains("000100010010"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;

                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;


                        }

                    }
                }

            }
            catch (SocketException o)
            {
                //  File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                attemp++;
                dwnldsuccess = false;


                newline = true;
              //  backgroundWorker2.ReportProgress(0);
                  StrInTextBox = "Received UA frame  - ..";
                // richTextBox1.SelectionColor = Color.Red;
                  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                // StrInTextBox = Environment.NewLine + StrInTextBox;
                //   StrInTextBox = StrInTextBox+"  "+"......NOT OK";
                //   richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                // StrInTextBox = Environment.NewLine + StrInTextBox;

                checkcosem = false;
                // progressBar1.Value = 100;
            }

            // }
            if (dwnldsuccess == true)
            {
                // if (progressBar1.Value >= 90)
                //       progressBar1.Value = 10;
                //  progressBar1.Value = progressBar1.Value + 10;
                // textBox9.Text = Invcounter.ToString();
                byte[] bytesa = new byte[rcvArray1.Length];

                byte cm = 1;

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    connect.Enabled = true;
                    newline = true;
                        StrInTextBox = "Received UA frame  - ...(OK)";
                 //   backgroundWorker2.ReportProgress(2);
                    //  textBox2.ForeColor = Color.Red;
                    //  richTextBox1.SelectionColor = Color.Red;
                       richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //  textBox5.Text = Environment.NewLine + StrInTextBox;
                    //  StrInTextBox = Environment.NewLine + StrInTextBox;
                    checkcosem = true;

                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   StrInTextBox = Environment.NewLine + StrInTextBox;
                    //  textBox2.ForeColor = Color.Red;
                    //  richTextBox1.SelectionColor = Color.Red;
                    //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //   textBox5.Text = Environment.NewLine + StrInTextBox;

                }
                NoIPV6counter();
                //  NoIPV6di();
                // IPV6di();
            }

        }
        public void NOIPV6CSOEM()
        {

            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];



            gncmd = new byte[] { 0x00, 0x01, 0x00, 0x10, 0x00, 0x01, 0x00, 0x1f, 0x60, 0x1d, 0xa1, 0x09, 0x06, 0x07, 0x60, 0x85, 0x74, 0x05, 0x08, 0x01, 0x01, 0xbe, 0x10, 0x04, 0x0e, 0x01, 0x00, 0x00, 0x00, 0x06, 0x5f, 0x1f, 0x04, 0x00, 0x00, 0x18, 0x1d, 0xff, 0xff };
            string[] rcvArray = new string[0];

            int payload = 0;
            connection.Send(gncmd);

            newline = true;
            //    richTextBox1.SelectionColor = Color.Blue;
            StrInTextBox = "Sending I - COSEMOpenRequest...";

            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //     textBox5.Text = Environment.NewLine + StrInTextBox;
         //  backgroundWorker2_ProgressChanged_1
         //   backgroundWorker2.ReportProgress_1(1);

          //  backgroundWorker1.ReportProgress(1);
            // textBox2.ForeColor = Color.Red;
            //  this.Invoke(new EventHandler(DisplayText));

            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];


            Array.Copy(gncmd, comBuffer, gncmd.Length);
            //   StrInTextBox = ByteToHex(comBuffer);
            //  richTextBox1.SelectionColor = Color.Blue;
            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //  StrInTextBox = Environment.NewLine + StrInTextBox;
            //   textBox5.Text = Environment.NewLine + StrInTextBox;
            //  if (progressBar1.Value >= 90)
            //      progressBar1.Value = 10;
            //  progressBar1.Value = progressBar1.Value + 10;
            connection.ReceiveTimeout = 5000;

            try
            {
                int hh = connection.Receive(recivbuf);

                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i < hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");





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
                        }//00 01 00 01 00 10 00
                        else if (chckdata.Length == 16 && chckdata.Contains("000100010010"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            realdata = true;

                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;


                        }

                    }
                }

            }
            catch (SocketException o)
            {
                //  File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                attemp++;
                dwnldsuccess = false;


                newline = true;
                backgroundWorker2.ReportProgress(0);
                //  StrInTextBox = "Received UA frame  - ..";
                // richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                // StrInTextBox = Environment.NewLine + StrInTextBox;
                //   StrInTextBox = StrInTextBox+"  "+"......NOT OK";
                //   richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                // StrInTextBox = Environment.NewLine + StrInTextBox;

                checkcosem = false;
                // progressBar1.Value = 100;
            }

            // }
            if (dwnldsuccess == true)
            {
                // if (progressBar1.Value >= 90)
                //       progressBar1.Value = 10;
                //  progressBar1.Value = progressBar1.Value + 10;
                // textBox9.Text = Invcounter.ToString();
                byte[] bytesa = new byte[rcvArray1.Length];

                byte cm = 1;

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    connect.Enabled = true;
                    newline = true;
                    //    StrInTextBox = "Received UA frame  - ...(OK)";
                    backgroundWorker2.ReportProgress(2);
                    //  textBox2.ForeColor = Color.Red;
                    //  richTextBox1.SelectionColor = Color.Red;
                    //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //  textBox5.Text = Environment.NewLine + StrInTextBox;
                    //  StrInTextBox = Environment.NewLine + StrInTextBox;
                    checkcosem = true;

                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   StrInTextBox = Environment.NewLine + StrInTextBox;
                    //  textBox2.ForeColor = Color.Red;
                    //  richTextBox1.SelectionColor = Color.Red;
                    //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //   textBox5.Text = Environment.NewLine + StrInTextBox;

                }
                NoIPV6counter();
                //  NoIPV6di();
                // IPV6di();
            }

        }
        // string check;
        public void IPV6di()
        {

            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];

            if (mode == "low")
            {

                gncmd = new byte[] { 0, 1, 0, 32, 0, 1, 0, 0, 098, 028, 128, 001, 000, 190, 023, 004, 021, 033, 019 };



                Int64 intValue = 0;

                Invcounter = intValue;
                Invcounter++;
                string hexValue = intValue.ToString("X");
                if (hexValue.Length < 8)
                {
                    int ln = 8 - hexValue.Length;
                    for (int y = 0; y < ln; y++)
                    {
                        hexValue = "0" + hexValue;
                    }
                }
                byte in1 = Convert.ToByte(hexValue.Substring(0, 2), 16);
                byte in2 = Convert.ToByte(hexValue.Substring(2, 2), 16);
                byte in3 = Convert.ToByte(hexValue.Substring(4, 2), 16);
                byte in4 = Convert.ToByte(hexValue.Substring(6, 2), 16);
                Chilkat.Global glob = new Chilkat.Global();
                bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                if (success1 != true)
                {

                }

                int status = glob.UnlockStatus;


                Chilkat.Crypt2 crypt = new Chilkat.Crypt2();

                crypt.CryptAlgorithm = "aes";

                crypt.CipherMode = "gcm";

                crypt.KeyLength = 128;

                string K = "5245535F556E69636173744173736330";

                string IV = "3132333435363738" + hexValue;

                string AAD = "205245535F556E69636173744173736330";


                string PT = "01000000065F1F040000181DFFFF";

                crypt.EncodingMode = "hex";

                crypt.SetEncodedIV(IV, "hex");
                crypt.SetEncodedKey(K, "hex");

                bool success = crypt.SetEncodedAad(AAD, "hex");

                string ctResult = crypt.EncryptEncoded(PT);

                for (int r = 0; r < ctResult.Length; )
                {
                    byte PASS11 = Convert.ToByte(ctResult.Substring(r, 2), 16);
                    Array.Resize(ref gncmd, gncmd.Length + 1);
                    gncmd[gncmd.Length - 1] = PASS11;
                    r = r + 2;

                }

                Int32 tln = gncmd.Length - 8;
                gncmd[7] = (byte)tln;

            }


            string[] rcvArray = new string[0];

            int payload = 0;
            connection.Send(gncmd);

            newline = true;
            richTextBox1.SelectionColor = Color.Blue;
            StrInTextBox = "Sending I - COSEMOpenRequest...";

            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

            // textBox2.ForeColor = Color.Red;


            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];


            Array.Copy(gncmd, comBuffer, gncmd.Length);
            StrInTextBox = ByteToHex(comBuffer);
            richTextBox1.SelectionColor = Color.Blue;
            richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //  textBox2.ForeColor = Color.Red;
            connection.ReceiveTimeout = 5000;


            try
            {
                // int hh = tc.Client.Receive(recivbuf);
                int hh = connection.Receive(recivbuf);
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");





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
                        else if (chckdata.Length == 16 && chckdata.Contains("000100010020"))
                        {
                            string pay = chckdata.Substring(12, 4);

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
                            //  string g1 = SupportedParaInBin1.Remove(0, 5);
                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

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


                        }

                    }
                }

            }
            catch (TimeoutException o)
            {
                //  File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                attemp++;
                dwnldsuccess = false;


                newline = true;
                StrInTextBox = "Received UA frame  - ..";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                StrInTextBox = "......NOT OK";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                checkcosem = false;
            }

            // }
            if (dwnldsuccess == true)
            {
                byte[] bytesa = new byte[rcvArray1.Length];

                byte cm = 1;

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    connect.Enabled = true;
                    newline = true;
                    StrInTextBox = "Received UA frame  - ...(OK)";

                    //  textBox2.ForeColor = Color.Red;
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                    checkcosem = true;

                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    for (int r = 0; r < comBuffer1.Length; r++)
                    {
                        StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    }
                    //  textBox2.ForeColor = Color.Red;
                    richTextBox1.SelectionColor = Color.Red;
                    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;


                }
                MessageBox.Show("Asscoication Established..");
            }

        }
        public void NoIPV6di()
        {

            string[] rcvArray1 = new string[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];

            gncmd = new byte[] { 0x00, 0x01, 0x00, 0x10, 0x00, 0x01, 0x00, 0x05, 0x62, 0x03, 0x80, 0x01, 0x00 };

            string[] rcvArray = new string[0];

            int payload = 0;
            connection.Send(gncmd);

            newline = true;
            // richTextBox1.SelectionColor = Color.Blue;
            //  StrInTextBox = "Sending I - DISC...";
            backgroundWorker2.ReportProgress(6);
            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //  textBox5.Text = Environment.NewLine + StrInTextBox;
            //  StrInTextBox = Environment.NewLine + StrInTextBox;
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];


            Array.Copy(gncmd, comBuffer, gncmd.Length);
            // StrInTextBox = ByteToHex(comBuffer);
            // StrInTextBox = Environment.NewLine + StrInTextBox;
            //   richTextBox1.SelectionColor = Color.Blue;
            //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //   textBox5.Text = Environment.NewLine + StrInTextBox;
            //   if (progressBar1.Value >= 90)
            //       progressBar1.Value = 10;
            //   progressBar1.Value = progressBar1.Value + 10;
            //   textBox2.ForeColor = Color.Red;
            connection.ReceiveTimeout = 5000;

            try
            {

                int hh = connection.Receive(recivbuf);
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i < hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");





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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001001000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            Array.Resize(ref rcvArray, rcvArray.Length + 3);

                            rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                            rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                            rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                            realdata = true;

                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;


                        }

                    }
                }

            }
            catch (SocketException o)
            {

                attemp++;
                dwnldsuccess = false;


                newline = true;
                // StrInTextBox = "Received UA frame  - ..";
                backgroundWorker2.ReportProgress(0);
                // StrInTextBox = Environment.NewLine + StrInTextBox;
                //  richTextBox1.SelectionColor = Color.Red;
                //    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                //  StrInTextBox = StrInTextBox+"  "+"......NOT OK";
                //  StrInTextBox = Environment.NewLine + StrInTextBox;
                //  richTextBox1.SelectionColor = Color.Red;
                // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                checkcosem = false;
                // progressBar1.Value = 100;
            }

            // }
            if (dwnldsuccess == true)
            {
                //  if (progressBar1.Value >= 90)
                //      progressBar1.Value = 10;
                //   progressBar1.Value = progressBar1.Value + 10;
                byte[] bytesa = new byte[rcvArray1.Length];

                byte cm = 1;

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    connect.Enabled = true;
                    newline = true;
                    //   StrInTextBox = "Received UA frame  - ...(OK)";
                    // StrInTextBox = Environment.NewLine + StrInTextBox;
                    //    textBox2.ForeColor = Color.Red;
                    //   richTextBox1.SelectionColor = Color.Red;
                    //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //  textBox5.Text = Environment.NewLine + StrInTextBox;
                    checkcosem = true;
                    backgroundWorker2.ReportProgress(7);
                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //  StrInTextBox = Environment.NewLine + StrInTextBox;
                    //   textBox2.ForeColor = Color.Red;
                    //   richTextBox1.SelectionColor = Color.Red;
                    //    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    // NoIPV6counter();
                    //   textBox5.Text = Environment.NewLine + StrInTextBox;
                }
                connection.Disconnect(true);
                backgroundWorker2.ReportProgress(8);
                //  progressBar1.Value = 100;
                //  StrInTextBox = "Asscoication Established..";
                //    richTextBox1.SelectionColor = Color.Red;
                //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                // MessageBox.Show("Asscoication Established..");

            }

        }
        bool invcuntr = false;
        public void NoIPV6counter()
        {
            Array.Clear(recivbuf, 0, recivbuf.Length);
            string[] rcvArray1 = new string[0];
            //    recivbuf = new byte[0];
            int attemp = 0;
            bool dwnldsuccess = false, realdata = false;
            string chckdata = "";
            byte checksum = 0;
            string ch;
            byte[] gncmd = new byte[0];

            gncmd = new byte[] { 0x00, 0x01, 0x00, 0x10, 0x00, 0x01, 0x00, 0x0D, 0xC0, 0x01, 0xC1, 0x00, 0x01, 0x00, 0x00, 0x2B, 0x01, 0x03, 0xFF, 0x02, 0x00 };

            string[] rcvArray = new string[0];

            int payload = 0;
            connection.Send(gncmd);

            newline = true;
            // richTextBox1.SelectionColor = Color.Blue;
            // StrInTextBox = "Sending I - COSEMOpenRequest..."+"  "+"OK";
            backgroundWorker2.ReportProgress(3);
            //  richTextBox1.SelectionColor = Color.Blue;
            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //  StrInTextBox = Environment.NewLine + StrInTextBox;
            //   textBox5.Text = Environment.NewLine + StrInTextBox;
            newline = true;
            int bytes = gncmd.Length;

            byte[] comBuffer = new byte[bytes];


            Array.Copy(gncmd, comBuffer, gncmd.Length);
            //     StrInTextBox = ByteToHex(comBuffer);
            // richTextBox1.SelectionColor = Color.Blue;
            //   richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //    textBox5.Text = Environment.NewLine + StrInTextBox;
            //    if (progressBar1.Value >= 90)
            //       progressBar1.Value = 10;
            //   progressBar1.Value = progressBar1.Value + 10;
            //   textBox2.ForeColor = Color.Red;
            //  StrInTextBox = Environment.NewLine + StrInTextBox;
            connection.ReceiveTimeout = 8000;

            try
            {

                int hh = connection.Receive(recivbuf);
                if (recivbuf.Length != 0)
                {
                    for (int i = 0; i <= hh; i++)
                    {
                        string data = int.Parse(recivbuf[i].ToString()).ToString("X");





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
                        else if (chckdata.Length == 16 && chckdata.Contains("00010001001000"))
                        {
                            string pay = chckdata.Substring(12, 4);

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

                            string allst = SupportedParaInBin;
                            string myhex = Convert.ToString(Convert.ToInt32(allst, 2), 16);
                            Int32 ftday1 = (Int32.Parse(myhex, NumberStyles.HexNumber));

                            payload = ftday1;

                            Array.Resize(ref rcvArray, rcvArray.Length + 3);

                            rcvArray[rcvArray.Length - 3] = chckdata.Substring(chckdata.Length - 6, 2);
                            rcvArray[rcvArray.Length - 2] = chckdata.Substring(chckdata.Length - 4, 2);
                            rcvArray[rcvArray.Length - 1] = chckdata.Substring(chckdata.Length - 2, 2);
                            realdata = true;

                        }
                        if (realdata == true && rcvArray1.Length == payload + 8)
                        {
                            dwnldsuccess = true;


                        }

                    }
                }

            }
            catch (SocketException o)
            {

                attemp++;
                dwnldsuccess = false;


                newline = true;
                //   StrInTextBox = "Received UA frame  - ..";
                // richTextBox1.SelectionColor = Color.Red;
                // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;

                //  StrInTextBox = StrInTextBox+"  "+"......NOT OK";
                //  richTextBox1.SelectionColor = Color.Red;
                //  richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                backgroundWorker2.ReportProgress(0);
                checkcosem = false;
                //progressBar1.Value = 100;
            }

            // }
            if (dwnldsuccess == true)
            {
                //  if (progressBar1.Value >= 90)
                //      progressBar1.Value = 10;
                //  progressBar1.Value = progressBar1.Value + 10;
                byte[] bytesa = new byte[rcvArray1.Length];

                byte cm = 1;

                if (rcvArray1.Length != 0 && dwnldsuccess == true)
                {
                    connect.Enabled = true;
                    newline = true;
                    // StrInTextBox = "Received UA frame  - ...(OK)";

                    //    textBox2.ForeColor = Color.Red;
                    //  richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //  textBox5.Text = Environment.NewLine + StrInTextBox;
                    //  StrInTextBox = Environment.NewLine + StrInTextBox;
                    backgroundWorker2.ReportProgress(4);
                    checkcosem = true;

                    newline = true;

                    int bytes1 = rcvArray1.Length;
                    StrInTextBox = "";

                    string[] comBuffer1 = new string[bytes1];

                    Array.Copy(rcvArray1, comBuffer1, rcvArray1.Length);

                    //for (int r = 0; r < comBuffer1.Length; r++)
                    //{
                    //    StrInTextBox = StrInTextBox + " " + comBuffer1[r];
                    //}
                    //   textBox2.ForeColor = Color.Red;
                    //   richTextBox1.SelectionColor = Color.Red;
                    //    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    //    textBox5.Text = Environment.NewLine + StrInTextBox;
                    // StrInTextBox = Environment.NewLine + StrInTextBox;
                    string daat = rcvArray1[13] + rcvArray1[14] + rcvArray1[15] + rcvArray1[16];
                    uint num = uint.Parse(daat, System.Globalization.NumberStyles.AllowHexSpecifier);
                    Invcounter = num;
                    textBox1.Text = num.ToString();
                    invcuntr = true;
                    NoIPV6di();
                }
                // MessageBox.Show("Asscoication Established..");

            }

        }
        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        //private void radioButton1_CheckedChanged(object sender, EventArgs e)
        //{
        //    if (radioButton1.Checked)
        //    {
        //        radioButton2.Checked = false;
        //        if (invcuntr == true)
        //        {
        //            RelayCSOEM();
        //        }
        //        if (aseass == true)
        //        {
        //            Thread.Sleep(1000);
        //            relayconnectcmd();
        //        }
        //    }

        //}
        bool net = false;
        Double Xseconds;
        public void association()
        {
            // bool success=false;
            //   IAsyncResult result;
            Xseconds = 20;
            net = false;
            //   backgroundWorker2.RunWorkerAsync();

            ipa = IPAddress.Parse(textBox1.Text);
            ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox2.Text));



            try
            {
                connection = new Socket(
                     AddressFamily.InterNetworkV6,
                     SocketType.Stream,
                     ProtocolType.Tcp);
                IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox2.Text), null, null);

                success = result.AsyncWaitHandle.WaitOne(30000, true);

                if (connection.Connected)
                {
                    // connection.Connect(ipeh);
                    net = true;
                }
            }
            catch (Exception o)
            {

            }
            if (connection.Connected)
            {

                NOIPV6CSOEM();
              //  NOIPV6CSOEMCMD();
            }



        }

        private void button3_Click(object sender, EventArgs e)
        {
            Xseconds = 20;
            net = false;
            //   backgroundWorker2.RunWorkerAsync();
            if (comboBox1.SelectedIndex == 1)
            {
                ipa = IPAddress.Parse(textBox3.Text);
                ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox4.Text));


                //  while (net == false)
                //    {
                try
                {
                    connection = new Socket(
                         AddressFamily.InterNetworkV6,
                         SocketType.Stream,
                         ProtocolType.Tcp);
                    IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);

                    bool success = result.AsyncWaitHandle.WaitOne(30000, true);

                    if (connection.Connected)
                    {
                        // connection.Connect(ipeh);
                        net = true;
                    }
                }
                catch (Exception o)
                {

                }
                if (connection.Connected)
                {

                    NOIPV6CSOEM();
                }

            }
        }

        //private void radioButton2_CheckedChanged(object sender, EventArgs e)
        //{
        //    if (radioButton1.Checked)
        //    {
        //        radioButton2.Checked = false;
        //        if (invcuntr == true)
        //        {
        //            RelayCSOEM();
        //        }
        //        if (aseass == true)
        //        {
        //            Thread.Sleep(1000);
        //            relaydiscconnectcmd();
        //        }
        //    }
        //}
        private void WaitNSeconds(int segundos)
        {
            //if (stopch == false)
            //{
            if (segundos < 1) return;
            //  DateTime _desired = DateTime.Now.AddSeconds(segundos);
            DateTime _desired = DateTime.Now.AddMilliseconds(segundos); ;
            while (DateTime.Now < _desired)
            {
                System.Windows.Forms.Application.DoEvents();
            }
            // }
        }
        Int32 left = 0;
        Int32 total;
        public void autorelayconnect()
        {
            total = Convert.ToInt32(textBox3.Text);
            while (total > left)
            {
                aseass = false;
                ipa = IPAddress.Parse(textBox1.Text);
                ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox2.Text));
                net = false;

                //while (net == false)
                //{
                try
                {
                    connection = new Socket(
                         AddressFamily.InterNetworkV6,
                         SocketType.Stream,
                         ProtocolType.Tcp);
                    IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);

                    bool success = result.AsyncWaitHandle.WaitOne(30000, true);

                    if (connection.Connected)
                    {

                        net = true;
                    }
                }
                catch (Exception o)
                {

                }
                if (connection.Connected)
                {
                    RelayCSOEM();
                    //  NOIPV6CSOEM();
                }
                //   }

                if (aseass == true)
                {
                    setrelayconnectState();
                    if (relaystate == true)
                    {
                        relayconnectcmd();
                        relaystate = false;
                        autorealconnect = true;

                        connection.Disconnect(false);
                    }
                }

                //if (autorealconnect == true)
                //{
                //    Int32 dl = 1000;

                //    WaitNSeconds(dl);
                //    aseass = false;
                //    ipa = IPAddress.Parse(textBox3.Text);
                //    ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox4.Text));
                //    net = false;

                //    //   while (net == false)
                //    //  {
                //    try
                //    {
                //        connection = new Socket(
                //             AddressFamily.InterNetworkV6,
                //             SocketType.Stream,
                //             ProtocolType.Tcp);
                //        IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);

                //        bool success = result.AsyncWaitHandle.WaitOne(30000, true);

                //        if (connection.Connected)
                //        {
                //            // connection.Connect(ipeh);
                //            net = true;
                //        }
                //    }
                //    catch (Exception o)
                //    {

                //    }
                //    if (connection.Connected)
                //    {
                //        RelayCSOEM();

                //    }
                //    //  }

                //    if (aseass == true)
                //    {
                //        //   Thread.Sleep(1000);
                //        relaydiscconnectcmd();
                //        total--;
                //        left++;
                //        connection.Disconnect(false);
                //    }
                //}
                //else if (autorealconnect == false)
                //{
                //    total--;
                //    left++;
                //    connection.Disconnect(false);
                //}
            }
        }
        string connectiontype = "";
        bool success = false;
        public void backautorelayconnect()
        {
            connectiontype = "connect";
            relaystate = false;
            StrInTextBox = "";

            //  richTextBox1.Clear();
            //  progressBar1.Value = 0;
            aseass = false;
            ipa = IPAddress.Parse(textBox3.Text);
            ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox4.Text));
            net = false;


            try
            {
                connection = new Socket(
                     AddressFamily.InterNetworkV6,
                     SocketType.Stream,
                     ProtocolType.Tcp);
                IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);

                success = result.AsyncWaitHandle.WaitOne(30000, true);

                if (connection.Connected)
                {
                    // connection.Connect(ipeh);
                    net = true;
                }
            }
            catch (Exception o)
            {

            }
            if (connection.Connected)
            {
                RelayCSOEM();

            }
            //if (success == true && connection.Connected == false && net == false)
            //{
            //    richTextBox1.SelectionColor = Color.Red;
            //    StrInTextBox = "Client is not responding!!!!!!!";

            //    richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //}
            //   }

            if (aseass == true)
            {

                setrelayconnectState();
                if (relaystate == true)
                {
                    relayconnectcmd();



                    //// progressBar1.Value = 100;
                    // StrInTextBox = "Operation Executed";
                    // richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    // newline = true;
                    // String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                    // //  PCDownloadingDate = DateTime.Now.Day.ToString()+"/" + DateTime.Now.Month.ToString()+"/" + DateTime.Now.Year.ToString() + DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
                    // StrInTextBox = "Relayconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
                    // Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
                    // Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
                    // Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
                    // Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
                    // Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
                    // Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

                    // TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                    // Int32 seconds = (int)tt.TotalSeconds;

                    // listBox1.Items.Add(StrInTextBox);

                    // StrInTextBox = "";



                    // var result = new StringBuilder();
                    // foreach (DataRow row in dt11.Rows)
                    // {
                    //     for (int i = 0; i < dt11.Columns.Count; i++)
                    //     {
                    //         result.Append(row[i].ToString());
                    //         result.Append(i == dt11.Columns.Count - 1 ? "\n" : "       ,");
                    //     }
                    //     result.AppendLine();
                    // }
                    // string mt = dt11.Rows[0][2].ToString() + "_" + seconds.ToString();
                    // StreamWriter objWriter = new StreamWriter("D:\\PUSH\\" + mt + "", false);
                    // objWriter.WriteLine(result.ToString());
                    // objWriter.Close();
                    // //  MessageBox.Show("Operation Executed");
                    connection.Disconnect(false);
                }
            }
        }
        public void backautorelayconnectnew()
        {
            connectiontype = "connect";
            relaystate = false;
            StrInTextBox = "";

            richTextBox1.Clear();
           // progressBar1.Value = 0;
            aseass = false;
            ipa = IPAddress.Parse(textBox3.Text);
            ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox4.Text));
            net = false;


            try
            {
                connection = new Socket(
                     AddressFamily.InterNetworkV6,
                     SocketType.Stream,
                     ProtocolType.Tcp);
                IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);

                success = result.AsyncWaitHandle.WaitOne(30000, true);

                if (connection.Connected)
                {
                    // connection.Connect(ipeh);
                    net = true;
                }
            }
            catch (Exception o)
            {

            }
            if (connection.Connected)
            {
                RelayCSOEM();

            }
            if (success == true && connection.Connected == false && net == false)
            {
                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            }


            if (aseass == true)
            {

                setrelayconnectState();
                if (relaystate == true)
                {
                    relayconnectcmd();



                    //// progressBar1.Value = 100;
                    // StrInTextBox = "Operation Executed";
                    // richTextBox1.SelectionColor = Color.Red;
                    // richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                    // newline = true;
                    // String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                    // //  PCDownloadingDate = DateTime.Now.Day.ToString()+"/" + DateTime.Now.Month.ToString()+"/" + DateTime.Now.Year.ToString() + DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
                    // StrInTextBox = "Relayconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
                    // Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
                    // Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
                    // Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
                    // Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
                    // Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
                    // Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

                    // TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                    // Int32 seconds = (int)tt.TotalSeconds;

                    // listBox1.Items.Add(StrInTextBox);

                    // StrInTextBox = "";



                    // var result = new StringBuilder();
                    // foreach (DataRow row in dt11.Rows)
                    // {
                    //     for (int i = 0; i < dt11.Columns.Count; i++)
                    //     {
                    //         result.Append(row[i].ToString());
                    //         result.Append(i == dt11.Columns.Count - 1 ? "\n" : "       ,");
                    //     }
                    //     result.AppendLine();
                    // } 
                    // string mt = dt11.Rows[0][2].ToString() + "_" + seconds.ToString();
                    // StreamWriter objWriter = new StreamWriter("D:\\PUSH\\" + mt + "", false);
                    // objWriter.WriteLine(result.ToString());
                    // objWriter.Close();
                    // //  MessageBox.Show("Operation Executed");
                    connection.Disconnect(false);
                }
            }
        }
        public void relaybuttondisconnect()
        {
            relaystate = false;
            StrInTextBox = "";
            bool success = false;
            //  richTextBox1.Clear();
            progressBar1.Value = 0;
            aseass = false;
            ipa = IPAddress.Parse(textBox3.Text);
            ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox4.Text));
            net = false;


            try
            {
                connection = new Socket(
                     AddressFamily.InterNetworkV6,
                     SocketType.Stream,
                     ProtocolType.Tcp);
                IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);

                success = result.AsyncWaitHandle.WaitOne(30000, true);

                if (connection.Connected)
                {

                    net = true;
                }
            }
            catch (Exception o)
            {

            }
            if (connection.Connected)
            {
                RelayCSOEMnew();

            }
            if (success == true && connection.Connected == false && net == false)
            {
                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                backrelay = false;
            }


            if (aseass == true)
            {
                setrelaydissconnectStatenew();

                if (relaystate == true)
                {
                    relaydiscconnectcmdnew();
                    //  relaydisconnectcmdnew();

                    connection.Disconnect(false);
                }
            }
        }
        public void relaybutton()
        {
            relaystate = false;
            StrInTextBox = "";
            bool success = false;
            richTextBox1.Clear();
            progressBar1.Value = 0;
            aseass = false;
            ipa = IPAddress.Parse(textBox3.Text);
            ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox4.Text));
            net = false;


            try
            {
                connection = new Socket(
                     AddressFamily.InterNetworkV6,
                     SocketType.Stream,
                     ProtocolType.Tcp);
                IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);

                success = result.AsyncWaitHandle.WaitOne(30000, true);

                if (connection.Connected)
                {

                    net = true;
                }
            }
            catch (Exception o)
            {

            }
            if (connection.Connected)
            {
                RelayCSOEMnew();

            }
            if (success == true && connection.Connected == false && net == false)
            {
                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                backrelay = false;
            }


            if (aseass == true)
            {

                setrelayconnectStatenew();
                if (relaystate == true)
                {
                    relayconnectcmdnew();

                    connection.Disconnect(false);
                }
            }
        }
        bool autorealconnect = false;
        private void Connect(object sender, EventArgs e)
        {
            attempt = 0;
            richTextBox1.Clear();
            connectiontype = "connect";
            if (backgroundWorker2.IsBusy == true)
            {
                while (backgroundWorker2.IsBusy == false)
                {

                }
                if (backgroundWorker2.IsBusy == false)
                {
                    backgroundWorker2.RunWorkerAsync();
                }
            }
            else if (backgroundWorker2.IsBusy == false)
            {
                backgroundWorker2.RunWorkerAsync();
            }
            //  backgroundWorker2.RunWorkerAsync();
            //if (relaymode != "automode")
            //{
            //    backgroundWorker3.RunWorkerAsync();
            //}
            //relaystate = false;
            //StrInTextBox = "";
            //bool success = false;
            //richTextBox1.Clear();
            //progressBar1.Value = 0;
            //aseass = false;
            //ipa = IPAddress.Parse(textBox3.Text);
            //ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox4.Text));
            //net = false;


            //    try
            //    {
            //        connection = new Socket(
            //             AddressFamily.InterNetworkV6,
            //             SocketType.Stream,
            //             ProtocolType.Tcp);
            //        IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);

            //        success = result.AsyncWaitHandle.WaitOne(30000, true);

            //        if (connection.Connected)
            //        {

            //            net = true;
            //        }
            //    }
            //    catch (Exception o)
            //    {

            //    }
            //    if (connection.Connected)
            //    {
            //        RelayCSOEM();

            //    }
            //    if (success == true && connection.Connected == false && net == false)
            //    {
            //        richTextBox1.SelectionColor = Color.Red;
            //        StrInTextBox = "Client is not responding!!!!!!!";

            //        richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            //    }


            //if (aseass == true)
            //{

            //    setrelayconnectState();
            //    if (relaystate == true)
            //    {
            //        relayconnectcmd();

            //    connection.Disconnect(false);
            //}
            //}
        }
        public void backrelaydisconnect()
        {
            connectiontype = "disconnect";
            backrelay = false;
            relaystate = false;
            StrInTextBox = "";
            //  richTextBox1.Clear();
            bool success = false;
            //  progressBar1.Value = 0;
            aseass = false;
            ipa = IPAddress.Parse(textBox3.Text);
            ipeh = new IPEndPoint(ipa, Convert.ToInt32(textBox4.Text));
            net = false;

            //   while (net == false)
            //  {
            try
            {
                connection = new Socket(
                     AddressFamily.InterNetworkV6,
                     SocketType.Stream,
                     ProtocolType.Tcp);
                IAsyncResult result = connection.BeginConnect(ipa, Convert.ToInt32(textBox4.Text), null, null);
                success = result.AsyncWaitHandle.WaitOne(30000, true);

                if (connection.Connected)
                {
                    // connection.Connect(ipeh);
                    net = true;
                }
            }
            catch (Exception o)
            {

            }
            if (connection.Connected)
            {
                RelayCSOEM();

            }

            //  }

            if (aseass == true)
            {

                setrelaydissconnectState();
                if (relaystate == true)
                {
                    //   Thread.Sleep(1000);

                    relaydiscconnectcmd();
                    connection.Disconnect(false);
                }
            }
        }
        private void disconnect(object sender, EventArgs e)
        {
            attempt = 0;
            richTextBox1.Clear();
            connectiontype = "disconnect";
            if (backgroundWorker2.IsBusy == true)
            {
                while (backgroundWorker2.IsBusy == false)
                {

                }
                if (backgroundWorker2.IsBusy == false)
                {
                    backgroundWorker2.RunWorkerAsync();
                }
            }
            else if (backgroundWorker2.IsBusy == false)
            {
                backgroundWorker2.RunWorkerAsync();
            }
            //  backgroundWorker2.RunWorkerAsync();
            //if (relaymode != "automode")
            //{
            //    backgroundWorker4.RunWorkerAsync();
            //}
        }

        private void backgroundWorker2_DoWork_1(object sender, DoWorkEventArgs e)
        {

            if (connectiontype == "counter")
            {
                association();
            }
            if (relaymode != "automode" && connectiontype == "connect")
            {
                backautorelayconnect();
            }
            if (relaymode != "automode" && connectiontype == "disconnect")
            {
                backrelaydisconnect();
            }
            if (relaymode == "automode" && connectiontype == "connect")
            {
                while (total > left)
                {
                    // textBox6.Text = left.ToString();
                    //  richTextBox1.Clear();

                    if (relaymode == "automode" && connectiontype == "connect")
                    {

                        backautorelayconnect();
                    }
                    if (backrelay == true)
                    {
                        connectiontype = "disconnect";
                        if (textBox4.Text != "")
                        {
                            Int32 dl = (Convert.ToInt32(textBox4.Text)) * 1000;

                            WaitNSeconds(dl);
                        }
                        else
                        {
                            Int32 dl = 2000;

                            WaitNSeconds(dl);
                        }
                        attempt = 0;
                        //   richTextBox1.Clear();
                        if (relaymode == "automode" && connectiontype == "disconnect")
                        {
                            //if (backgroundWorker2.IsBusy == true)
                            //{

                            //    if (backgroundWorker2.IsBusy == false)
                            //    {
                            //        backgroundWorker2.RunWorkerAsync();
                            //    }

                            //}
                            //else if (backgroundWorker2.IsBusy == false)
                            //{
                            //    backgroundWorker2.RunWorkerAsync();
                            //}
                            backrelaydisconnect();
                        }
                        if (backrelay == true)
                        {
                            backgroundWorker2.ReportProgress(10);
                            connectiontype = "connect";
                            left++;
                        }
                    }
                    else if (backrelay == false && attempt == 3)
                    {
                        total = left;
                        backgroundWorker2.ReportProgress(-3);

                    }
                    else if (backrelay == false && attempt < 3)
                    {
                        attempt++;
                    }
                }
            }

        }
        string relaymode = "";
        private void auto(object sender, EventArgs e)
        {
            progressBar1.Value = 0;
            relaymode = "automode";
            connectiontype = "connect";
            attempt = 0;

            richTextBox1.Clear();
            StrInTextBox = "Waiting for client....";
            richTextBox1.AppendText(Environment.NewLine);
            richTextBox1.AppendText(StrInTextBox);
            if (textBox3.Text != "" && textBox4.Text != "" && checkBox1.Checked == true)
            {
                total = Convert.ToInt32(textBox3.Text);
                left = 0;
                if (backgroundWorker2.IsBusy == true)
                {

                    if (backgroundWorker2.IsBusy == false)
                    {
                        backgroundWorker2.RunWorkerAsync();
                    }
                    backgroundWorker2.CancelAsync();
                }
                else if (backgroundWorker2.IsBusy == false)
                {
                    backgroundWorker2.RunWorkerAsync();
                }

                // myButton.Click += myButton_Click;
                //while (total > left)
                //{
                //    progressBar1.Value = 0;
                //    textBox6.Text = left.ToString();
                //  //  richTextBox1.Clear();

                //    if (relaymode == "automode" && connectiontype == "connect")
                //    {
                //        //if (backgroundWorker2.IsBusy == true)
                //        //{

                //        //    if (backgroundWorker2.IsBusy == false)
                //        //    {
                //        //        backgroundWorker2.RunWorkerAsync();
                //        //    }
                //        //    backgroundWorker2.CancelAsync();
                //        //}
                //        //else if (backgroundWorker2.IsBusy == false)
                //        //{
                //        //    backgroundWorker2.RunWorkerAsync();
                //        //}
                //        relaybutton();
                //      // button4.Click+=new EventHandler(button4_Click);
                //      //  button4.Click += new EventHandler(button4_Click);
                //    }
                //    if (backrelay == true)
                //    {
                //        connectiontype = "disconnect";
                //        if (textBox8.Text != "")
                //        {
                //            Int32 dl = (Convert.ToInt32(textBox8.Text)) * 1000;

                //            WaitNSeconds(dl);
                //        }
                //        else
                //        {
                //            Int32 dl = 2000;

                //            WaitNSeconds(dl);
                //        }
                //        attempt = 0;
                //      //  richTextBox1.Clear();
                //        if (relaymode == "automode" && connectiontype == "disconnect")
                //        {
                //            //if (backgroundWorker2.IsBusy == true)
                //            //{

                //            //    if (backgroundWorker2.IsBusy == false)
                //            //    {
                //            //        backgroundWorker2.RunWorkerAsync();
                //            //    }

                //            //}
                //            //else if (backgroundWorker2.IsBusy == false)
                //            //{
                //            //    backgroundWorker2.RunWorkerAsync();
                //            //}
                //            //button5.Click += new EventHandler(button5_Click);
                //            relaybuttondisconnect();
                //        }
                //        if (backrelay == true)
                //        {
                //            connectiontype = "connect";
                //            left++;
                //        }
                //    }
                //    else if (backrelay == false && attempt != 0)
                //    {
                //        total = left;
                //        StrInTextBox = "Server is not responding...";
                //        richTextBox1.AppendText(Environment.NewLine);
                //        richTextBox1.AppendText(StrInTextBox);
                //        StrInTextBox = "";
                //    }
                //}
                //if (total == left)
                //{

                //}
            }
        }

        //private void backgroundWorker2_ProgressChanged(object sender, ProgressChangedEventArgs e)
        //{
        //    if (e.ProgressPercentage.ToString() == "1")
        //    {
        //        StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;

        //        //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "10")
        //    {
        //        StrInTextBox = left + " " + "cycle completed";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;

        //        //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "2")
        //    {
        //        StrInTextBox = "Received UA frame  - ...(OK)";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        // progressBar1.Value = progressBar1.Value + 10;
        //        // richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "3")
        //    {
        //        StrInTextBox = "Sending I - Request..." + "  " + "OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //        //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "4")
        //    {
        //        StrInTextBox = "Response UA frame  - ...(OK)";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        // progressBar1.Value = progressBar1.Value + 10;
        //        // richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "0")
        //    {
        //        StrInTextBox = "Received UA frame  - ...NOT OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        // progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    ////realyconnectdisconectnotok///
        //    if (e.ProgressPercentage.ToString() == "-1")
        //    {
        //        StrInTextBox = "Received Action Response  - ..NOT OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    ///connect///
        //    if (e.ProgressPercentage.ToString() == "4")
        //    {
        //        StrInTextBox = "Sending I - Action..." + " " + "OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    if (e.ProgressPercentage.ToString() == "5")
        //    {
        //        StrInTextBox = "Received Action Response  - ..OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    ///highdisc
        //    if (e.ProgressPercentage.ToString() == "6")
        //    {
        //        StrInTextBox = "Sending I - Disc......OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    if (e.ProgressPercentage.ToString() == "7")
        //    {
        //        StrInTextBox = "Received Disc frame  - ..";

        //        StrInTextBox = StrInTextBox + "......OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    ////highdiscNOTOK
        //    if (e.ProgressPercentage.ToString() == "-2")
        //    {
        //        StrInTextBox = "Received Disc frame  - ..";

        //        StrInTextBox = StrInTextBox + "......NOT OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    //// StrInTextBox = "Asscoication Established..";
        //    if (e.ProgressPercentage.ToString() == "8")
        //    {
        //        StrInTextBox = "Asscoication Established..";


        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }//  //
        //    if (e.ProgressPercentage.ToString() == "-3")
        //    {


        //        StrInTextBox = "Server is not responding...";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;

        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //}

        //private void backgroundWorker2_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        //{
        //    progressBar1.Value = 100;
        //    // richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    if (success == true && connection.Connected == false && net == false)
        //    {
        //        richTextBox1.SelectionColor = Color.Red;
        //        StrInTextBox = "Client is not responding!!!!!!!";

        //        richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
        //    }
        //    else if (success == false && connection.Connected == false && net == false)
        //    {
        //        richTextBox1.SelectionColor = Color.Red;
        //        StrInTextBox = "Client is not responding!!!!!!!";

        //        richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
        //    }
        //    if (backrelay == true && connectiontype == "connect")
        //    {
        //        // progressBar1.Value = 100;
        //        StrInTextBox = "Operation Executed";
        //        richTextBox1.SelectionColor = Color.Red;
        //        richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
        //        newline = true;
        //        String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

        //        StrInTextBox = "Relayconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
        //        Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
        //        Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
        //        Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
        //        Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
        //        Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
        //        Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

        //        TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
        //        Int32 seconds = (int)tt.TotalSeconds;

        //        listBox1.Items.Add(StrInTextBox);





        //        var result = new StringBuilder();

        //        result.Append(StrInTextBox.ToString());
        //        StrInTextBox = "";
        //        string mt = "Relayconnect" + "_" + seconds.ToString();
        //        StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + "", false);
        //        objWriter.WriteLine(result.ToString());
        //        objWriter.Close();
        //    }
        //    if (backrelay == true && connectiontype == "disconnect")
        //    {
        //        // progressBar1.Value = 100;
        //        StrInTextBox = "Operation Executed";
        //        richTextBox1.SelectionColor = Color.Red;
        //        richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
        //        newline = true;
        //        String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

        //        StrInTextBox = "Relaydisconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
        //        Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
        //        Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
        //        Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
        //        Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
        //        Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
        //        Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

        //        TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
        //        Int32 seconds = (int)tt.TotalSeconds;

        //        listBox1.Items.Add(StrInTextBox);

        //        StrInTextBox = "";



        //        var result = new StringBuilder();

        //        result.Append(StrInTextBox.ToString());
        //        string mt = "Relaydisconnect" + "_" + seconds.ToString();
        //        StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + "", false);
        //        objWriter.WriteLine(result.ToString());
        //        objWriter.Close();
        //    }
        //    backgroundWorker2.CancelAsync();
        //}

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void backgroundWorker3_DoWork_1(object sender, DoWorkEventArgs e)
        {
            // backautorelayconnect();
        }

        private void backgroundWorker3_ProgressChanged_1(object sender, ProgressChangedEventArgs e)
        {
            if (e.ProgressPercentage.ToString() == "1")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";

            }
            if (e.ProgressPercentage.ToString() == "2")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received UA frame  - ...(OK)";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                // progressBar1.Value = progressBar1.Value + 10;
                // richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "0")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received UA frame  - ...NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                // progressBar1.Value = progressBar1.Value + 10;
            }
            ////realyconnectdisconectnotok///
            if (e.ProgressPercentage.ToString() == "-1")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received Action Response  - ..NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ///connect///
            if (e.ProgressPercentage.ToString() == "4")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Sending I - Action..." + " " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            if (e.ProgressPercentage.ToString() == "5")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received Action Response  - ..OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ///highdisc
            if (e.ProgressPercentage.ToString() == "6")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Sending I - Disc......OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            if (e.ProgressPercentage.ToString() == "7")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ////highdiscNOTOK
            if (e.ProgressPercentage.ToString() == "-2")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ////
        }

        private void backgroundWorker3_RunWorkerCompleted_1(object sender, RunWorkerCompletedEventArgs e)
        {
            if (backrelay == true)
            {
                // progressBar1.Value = 100;
                StrInTextBox = "Operation Executed";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                newline = true;
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

                StrInTextBox = "Relayconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
                Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
                Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
                Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
                Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
                Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
                Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

                TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                Int32 seconds = (int)tt.TotalSeconds;

                listBox1.Items.Add(StrInTextBox);

                StrInTextBox = "";



                var result = new StringBuilder();

                result.Append(StrInTextBox.ToString());
                string mt = "Relayconnect" + "_" + seconds.ToString();
                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + "", false);
                objWriter.WriteLine(result.ToString());
                objWriter.Close();
            }
            if (success == true && connection.Connected == false && net == false)
            {
                attempt++;

                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                if (attempt == 3)
                {
                    backgroundWorker3.RunWorkerAsync();
                }
            }
            progressBar1.Value = 100;
        }
        Int32 attempt = 0;
        private void backgroundWorker4_DoWork_1(object sender, DoWorkEventArgs e)
        {
            //  richTextBox1.Clear();
            //  backrelaydisconnect();

        }

        private void backgroundWorker4_RunWorkerCompleted_1(object sender, RunWorkerCompletedEventArgs e)
        {
            if (backrelay == true)
            {
                //  progressBar1.Value = 100;
                StrInTextBox = "Operation Executed";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                newline = true;
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");
                //  PCDownloadingDate = DateTime.Now.Day.ToString()+"/" + DateTime.Now.Month.ToString()+"/" + DateTime.Now.Year.ToString() + DateTime.Now.Hour.ToString() + DateTime.Now.Minute.ToString() + DateTime.Now.Second.ToString();
                StrInTextBox = "Relaydisconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
                Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
                Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
                Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
                Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
                Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
                Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

                TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                Int32 seconds = (int)tt.TotalSeconds;

                listBox1.Items.Add(StrInTextBox);

                StrInTextBox = "";



                var result = new StringBuilder();
                //foreach (DataRow row in dt11.Rows)
                //{
                //    for (int i = 0; i < dt11.Columns.Count; i++)
                //    {
                //        result.Append(row[i].ToString());
                //        result.Append(i == dt11.Columns.Count - 1 ? "\n" : "       ,");
                //    }
                //    result.AppendLine();
                //}
                result.Append(StrInTextBox.ToString());
                string mt = "Relaydisconnect" + "_" + seconds.ToString();
                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + "", false);
                objWriter.WriteLine(result.ToString());
                objWriter.Close();
            }
            if (success == true && connection.Connected == false && net == false)
            {
                attempt++;
                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                if (attempt == 3)
                {
                    backgroundWorker4.RunWorkerAsync();
                }
            }
            progressBar1.Value = 100;
        }

        private void backgroundWorker4_ProgressChanged_1(object sender, ProgressChangedEventArgs e)
        {
            if (e.ProgressPercentage.ToString() == "1")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
                //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "2")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received UA frame  - ...(OK)";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                // progressBar1.Value = progressBar1.Value + 10;
                // richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "0")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received UA frame  - ...NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                // progressBar1.Value = progressBar1.Value + 10;
            }
            ////realyconnectdisconectnotok///
            if (e.ProgressPercentage.ToString() == "-1")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received Action Response  - ..NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ///connect///
            if (e.ProgressPercentage.ToString() == "4")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Sending I - Action..." + " " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            if (e.ProgressPercentage.ToString() == "5")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received Action Response  - ..OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ///highdisc
            if (e.ProgressPercentage.ToString() == "6")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Sending I - Disc......OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            if (e.ProgressPercentage.ToString() == "7")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ////highdiscNOTOK
            if (e.ProgressPercentage.ToString() == "-2")
            {
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ////
        }

        string logpath;
        string[] Blist;
        string dbpath = @"C:\AEWBCS\Smart_BCS\1PH\" + Login_Page.bcsversion;
        private void PUSH_EVENT_Load(object sender, EventArgs e)
        {
            this.Text = "PUSH  " + Login_Page.bcsversion + "  _ " + Login_Page.boardname;
            string path = @"C:\PUSH\" + Login_Page.boardname + "\\event";
            if (!Directory.Exists(path))
            {
                DirectoryInfo di = Directory.CreateDirectory(path);
            }
            string Name = @"C:\PUSH\"+Login_Page.boardname+"\\event\\UB.txt";
            if (!File.Exists(Name))
            {
                FileStream fs = File.Create(Name, 1024);
                fs.Close();
            }
            string sr = @"C:\PUSH\"+Login_Page.boardname+"\\event\\UB.txt";
            Blist = File.ReadAllLines(sr);
            pathlog = DateTime.Now.ToShortDateString();
            
            
            //string pathh = @"C:\PUSHLOG";
            //if (!Directory.Exists(pathh))
            //{
            //    DirectoryInfo di = Directory.CreateDirectory(pathh);
            //}
            DirectoryInfo d = new DirectoryInfo(@"C:\PUSH\" + Login_Page.boardname + "");
            FileInfo[] Files = d.GetFiles("*");
            string str = "";
            foreach (FileInfo file in Files)
            {
                string[] hh = new string[0];
                string[] rtch = new string[0];
                hh = file.Name.Split('_', '\r');
                rtch = hh[1].Split('-', '\r');
                string mode = rtch[1].Remove(1, 4);
                // mtr = hh[0];
                Int32 sc = Convert.ToInt32(rtch[0]);
                DateTime date3, date2;
                date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                date2 = date2.AddSeconds(sc);
                string lastdate = date2.ToShortDateString() + " " + date2.ToLongTimeString();
                StrInTextBox = hh[0] + "  updated on " + " " + lastdate + " " + "ago-" + mode;
                listBox1.Items.Add(StrInTextBox);
            }
            string foldername1 = "PUSHLOG";


            if (!Directory.Exists(@"C:\PUSH\" + Login_Page.boardname + "" + foldername1+""))
            {
                Directory.CreateDirectory(@"C:\PUSH\" + Login_Page.boardname + "" + foldername1 + "");
            }
            logpath = @"C:\PUSH\" + Login_Page.boardname + "" + foldername1+"" + "\\PUSHLOG\\" + DateTime.Now.ToString("dd-MM-yyyy") + ".text";
            byte[] byteArray = null;
            System.Text.StringBuilder hexNumbers = new System.Text.StringBuilder();
            byteArray = null;
            hexNumbers = new System.Text.StringBuilder();
            byteArray = System.Text.ASCIIEncoding.ASCII.GetBytes(ek);
            for (int i = 0; i <= byteArray.Length - 1; i++)
            {
                hexNumbers.Append(byteArray[i].ToString("x"));

            }
            
            hexek = hexNumbers.ToString();

            //byteArray = null;
            //hexNumbers = new System.Text.StringBuilder();
            //byteArray = System.Text.ASCIIEncoding.ASCII.GetBytes(hlkey);
            //for (int i = 0; i <= byteArray.Length - 1; i++)
            //{
            //    hexNumbers.Append(byteArray[i].ToString("x"));

            //}

            //hexhk = hexNumbers.ToString();
         //   comboBox1.SelectedIndex = 0;
         //   comboBox1.Enabled = false;
            string TXTpathh = @"C:\PUSH\" + Login_Page.boardname + "\\event\\event.txt";
            if (File.Exists(TXTpathh))
            {
             TXTpathh = @"C:\\PUSH\"+ Login_Page.boardname + "\\event\\event.txt";
            string[] lines = System.IO.File.ReadAllLines(TXTpathh);
            string[] ll = new string[0];
            dataGridView2.Rows.Clear();
            int rowIndex = 0;
            dt11 = new DataTable();

            dt11.Columns.Add("SrNo");
            dt11.Columns.Add("MeterSerialNumber");

            dt11.Columns.Add("LastGasp");
            dt11.Columns.Add("First_Breath");
            dt11.Columns.Add("Periodic_Push");
            dt11.Columns.Add("Status");
            DataRow dt11row = dt11.NewRow();
            for (int i = 0; i < lines.Length; i++)
            {
                if (lines[i] != "")
                {
                    dataGridView2.Rows.Add();
                    ll = lines[i].Split(',', '\r');
                    dataGridView2.Rows[rowIndex].Cells[0].Value = ll[0].Trim();
                    dataGridView2.Rows[rowIndex].Cells[1].Value = ll[1].Trim();
                    dataGridView2.Rows[rowIndex].Cells[2].Value = ll[2].Trim();
                    dataGridView2.Rows[rowIndex].Cells[3].Value = ll[3].Trim();
                    dataGridView2.Rows[rowIndex].Cells[4].Value = ll[4].Trim();
                    string gg = ll[1].Trim();
                    if (Convert.ToInt32(Array.IndexOf(Blist, gg)) == -1)
                    {
                        dataGridView2.Rows[rowIndex].Cells[5].Value = "Unblock";
                        dataGridView2.Rows[rowIndex].Cells[5].Style.BackColor = Color.Green;

                    }
                    else
                    {
                        dataGridView2.Rows[rowIndex].Cells[5].Value = "Block";
                        dataGridView2.Rows[rowIndex].Cells[5].Style.BackColor = Color.Red;

                    }
                    rowIndex++;
                   // dt11.Rows.Add(dt11row.ItemArray);
                }
            }
        }
           // dataGridView2.DataSource = dt11;
        }
        string hexek = "";
        string hexhk = "";
        private void richTextBox1_TextChanged(object sender, EventArgs e)
        {

        }
        string[] param;
        private void comboBox1_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            progressBar1.Value = 0;
            if (comboBox1.SelectedIndex == 0)
            {
                string srhelp = @"C:\AEWBCS\Terra_V1.0.5\list.txt";

                param = File.ReadAllLines(srhelp);
                stserver = false;
                Control.CheckForIllegalCrossThreadCalls = false;
                backgroundWorker1.WorkerSupportsCancellation = false;
                  
                backgroundWorker1.RunWorkerAsync();
                //tid1 = new Thread(new ThreadStart(ListenData));


                //tid1.Start();
            }
            else
                if (comboBox1.SelectedIndex == 1)
                {
                    connectiontype = "counter";
                    //  progressBar1.Value = 0;
                    // association();
                    net = false;
                    if (tl == null || tl.Server.Connected == false)
                    {
                        newline = true;
                        richTextBox1.SelectionColor = Color.Blue;
                        StrInTextBox = "server will automatically revert in 30sec";

                        richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                        backgroundWorker2.RunWorkerAsync();
                       // backgroundWorker5.RunWorkerAsync();
                        //  association();
                    }
                  

                }
        }

      

    

        //private void backgroundWorker2_ProgressChanged_1(object sender, ProgressChangedEventArgs e)
        //{
        //    if (e.ProgressPercentage.ToString() == "1")
        //    {
        //        StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;

        //        //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "10")
        //    {
        //        StrInTextBox = left + " " + "cycle completed";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;

        //        //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "2")
        //    {
        //        StrInTextBox = "Received UA frame  - ...(OK)";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        // progressBar1.Value = progressBar1.Value + 10;
        //        // richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "3")
        //    {
        //        StrInTextBox = "Sending I - Request..." + "  " + "OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //        //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "4")
        //    {
        //        StrInTextBox = "Response UA frame  - ...(OK)";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        // progressBar1.Value = progressBar1.Value + 10;
        //        // richTextBox1.Text = Environment.NewLine + StrInTextBox;
        //    }
        //    if (e.ProgressPercentage.ToString() == "0")
        //    {
        //        StrInTextBox = "Received UA frame  - ...NOT OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        // progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    ////realyconnectdisconectnotok///
        //    if (e.ProgressPercentage.ToString() == "-1")
        //    {
        //        StrInTextBox = "Received Action Response  - ..NOT OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    ///connect///
        //    if (e.ProgressPercentage.ToString() == "4")
        //    {
        //        StrInTextBox = "Sending I - Action..." + " " + "OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    if (e.ProgressPercentage.ToString() == "5")
        //    {
        //        StrInTextBox = "Received Action Response  - ..OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    ///highdisc
        //    if (e.ProgressPercentage.ToString() == "6")
        //    {
        //        StrInTextBox = "Sending I - Disc......OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    if (e.ProgressPercentage.ToString() == "7")
        //    {
        //        StrInTextBox = "Received Disc frame  - ..";

        //        StrInTextBox = StrInTextBox + "......OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    ////highdiscNOTOK
        //    if (e.ProgressPercentage.ToString() == "-2")
        //    {
        //        StrInTextBox = "Received Disc frame  - ..";

        //        StrInTextBox = StrInTextBox + "......NOT OK";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //    //// StrInTextBox = "Asscoication Established..";
        //    if (e.ProgressPercentage.ToString() == "8")
        //    {
        //        StrInTextBox = "Asscoication Established..";


        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;
        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }//  //
        //    if (e.ProgressPercentage.ToString() == "-3")
        //    {


        //        StrInTextBox = "Server is not responding...";
        //        richTextBox1.AppendText(Environment.NewLine);
        //        richTextBox1.AppendText(StrInTextBox);
        //        StrInTextBox = "";
        //        if (progressBar1.Value >= 90)
        //            progressBar1.Value = 10;
        //        progressBar1.Value = progressBar1.Value + 10;

        //        //  progressBar1.Value = progressBar1.Value + 10;
        //    }
        //}

        private void backgroundWorker2_RunWorkerCompleted_1(object sender, RunWorkerCompletedEventArgs e)
        {
            progressBar1.Value = 100;
            // richTextBox1.Text = Environment.NewLine + StrInTextBox;
            if (success == true && connection.Connected == false && net == false)
            {
                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            }
            else if (success == false && connection.Connected == false && net == false)
            {
                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            }
            if (backrelay == true && connectiontype == "connect")
            {
                // progressBar1.Value = 100;
                StrInTextBox = "Operation Executed";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                newline = true;
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

                StrInTextBox = "Relayconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
                Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
                Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
                Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
                Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
                Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
                Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

                TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                Int32 seconds = (int)tt.TotalSeconds;

                listBox1.Items.Add(StrInTextBox);





                var result = new StringBuilder();

                result.Append(StrInTextBox.ToString());
                StrInTextBox = "";
                string mt = "Relayconnect" + "_" + seconds.ToString();
                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + "", false);
                objWriter.WriteLine(result.ToString());
                objWriter.Close();
            }
            if (backrelay == true && connectiontype == "disconnect")
            {
                // progressBar1.Value = 100;
                StrInTextBox = "Operation Executed";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                newline = true;
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

                StrInTextBox = "Relaydisconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
                Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
                Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
                Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
                Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
                Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
                Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

                TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                Int32 seconds = (int)tt.TotalSeconds;

                listBox1.Items.Add(StrInTextBox);

                StrInTextBox = "";



                var result = new StringBuilder();

                result.Append(StrInTextBox.ToString());
                string mt = "Relaydisconnect" + "_" + seconds.ToString();
                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + "", false);
                objWriter.WriteLine(result.ToString());
                objWriter.Close();
            }
           // backgroundWorker2.CancelAsync();
        }

        public void push()
        {
            
            backgroundWorker1.RunWorkerAsync();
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
        string asciii = "";
        Int32 cntt = 1;
        string logg = "";
        string pathlog = "";
        int logsr = 1;
        bool stradd ;
        private void backgroundWorker1_DoWork(object sender, DoWorkEventArgs e)
        {
            stradd = true;
            pathlog = DateTime.Now.ToShortDateString();
           
           while (true)
            {
                //ListenData();
                if (backgroundWorker1.CancellationPending)
                {
                    e.Cancel = true;
                   
                    return;
                }
                tl.Start();

                newline = true;
                StrInTextBox = "";
                StrInTextBox = "Server Start Listening";
                this.Invoke(new EventHandler(DisplayText));
               
                Buffer1 = new string[0];

                int bytes1 = 0;
                bool dwnldsuccess = true;

                try
                {
                    tcpclnt = tl.AcceptTcpClient();
                    if (tcpclnt.Connected == true)
                    {
                        string[] rcvArray1 = new string[0];
                        string[] raes1 = new string[0];
                        Array.Clear(recivbuf, 0, recivbuf.Length);
                        try
                        {
                            tcpclnt.Client.ReceiveTimeout = 15000;
                            Buffer7 = new string[0];
                            logg = "";
                            int hh = tcpclnt.Client.Receive(recivbuf);
                            if (recivbuf.Length != 0)
                            {
                                for (int i = 0; i <= hh; i++)
                                {
                                    string data = int.Parse(recivbuf[i].ToString()).ToString("X");
                                    if (data.Length == 1)
                                        data = "0" + data;
                                    logg = logg + " " + data;
                                    Array.Resize(ref rcvArray1, rcvArray1.Length + 1);
                                    rcvArray1[rcvArray1.Length - 1] = data;
                                    Array.Resize(ref raes1, raes1.Length + 1);
                                    raes1[raes1.Length - 1] = data;
                                }

                                String PCDownloadingDatee = DateTime.Now.ToLongTimeString();
                                String PCDownloadingDatee1 = DateTime.Now.ToShortDateString();
                                string pcfulldate = PCDownloadingDatee1+" " + PCDownloadingDatee;
                              //  PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
                              //  txttime = PCDownloadingDate;
                                var result = new StringBuilder();
                                result.Append(logg.ToString());
                                // result.AppendLine();
                               // string mt = txttime+" "+ logsr.ToString()+"-"+ pathlog;
                                string mt =  logsr.ToString() + "-" + pathlog;
                                File.AppendAllText(logpath, Convert.ToString(pcfulldate+"\r\n"+""+ logsr.ToString() + "-" + result.ToString()) + "\r\n");
                                //StreamWriter objWriter = new StreamWriter("C:\\PUSHLOG\\" + mt + ".txt", true);
                                //objWriter.WriteLine(result.ToString());
                                //objWriter.Close();
                                logsr++;

                            }
                            if (rcvArray1.Length != 0 && dwnldsuccess == true)
                            {
                                if ((rcvArray1[0]!= "41" && rcvArray1[1]!= "54"))
                                {


                                    string chckdata = "";
                                    string enformat = "";
                                    string hexValue = "";
                                    string chlastdata = "";

                                    Int32 lenn = (Int32.Parse(rcvArray1[7], NumberStyles.HexNumber));
                                    try
                                    {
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
                                           
                                            Chilkat.Global glob = new Chilkat.Global();
                                            bool success1 = glob.UnlockBundle("Anything for 30-day trial");
                                            if (success1 == true)
                                            {
                                                
                                                int status = glob.UnlockStatus;


                                                Chilkat.Crypt2 crypt = new Chilkat.Crypt2();
                                                // Set the encryption algorithm to "AES"	
                                                crypt.CryptAlgorithm = "aes";
                                                // Indicate that the Galois/Counter Mode (GCM) should be used:
                                                crypt.CipherMode = "gcm";
                                                // KeyLength may be 128, 192, 256
                                                crypt.KeyLength = 128;
                                                // This is the 128-bit AES secret key (in hex format)
                                                string K = hexek;
                                                IV = IV + hexValue;///ALL

                                                string AAD = enformat + hexek;




                                                byte[] key = HexStringToByteArray(K);

                                                byte[] nonce = HexStringToByteArray(IV);
                                                byte[] aad = HexStringToByteArray(AAD);
                                                byte[] ciphertext;
                                                byte[] tag;
                                                ciphertext = Encrypt(PT, key, nonce, aad, out tag);
                                                string ctResult = ByteArrayToHexString(ciphertext);
                                                ctResult = ctResult.Substring(0, PT.Length);
                                                string tResult = ByteArrayToHexString(tag);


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
                                                DataFieldName = "Push ID";

                                                ConvertForAllDatatype(DataFieldName);
                                                if (DataFieldName == "Push ID")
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
                                                    //  dataAscii = "0.0.25.9.1.255";
                                                }
                                                if (dataAscii == "00.00.19.09.00.FF.")
                                                {
                                                    asciii = dataAscii;
                                                    backgroundWorker1.WorkerReportsProgress = true;
                                                    backgroundWorker1.ReportProgress(1);

                                                }
                                                else if (dataAscii == "00.04.19.09.00.FF.")
                                                {

                                                    backgroundWorker1.WorkerReportsProgress = true;
                                                    backgroundWorker1.ReportProgress(2);
                                                }
                                            }
                                            else
                                            {
                                                datafinish = false;
                                                StrInTextBox = "";
                                                backgroundWorker1.WorkerReportsProgress = true;
                                                backgroundWorker1.ReportProgress(3);
                                                //StrInTextBox = "AES-GCM DLL Corruptted or expired...";
                                                //this.Invoke(new EventHandler(DisplayText));
                                            }

                                        }
                                        else
                                        {
                                            StrInTextBox = "";
                                            backgroundWorker1.WorkerReportsProgress = true;
                                            backgroundWorker1.ReportProgress(4);


                                        }
                                    }
                                    catch (Exception o)
                                    {
                                        checksrn = true;
                                        backgroundWorker1.WorkerReportsProgress = true;
                                        backgroundWorker1.ReportProgress(5);

                                

                                    }
                                }
                                else
                                {
                                    StrInTextBox = "";
                                    backgroundWorker1.WorkerReportsProgress = true;
                                    backgroundWorker1.ReportProgress(8);
                                }
                            }
                            else
                            {
                                StrInTextBox = "";
                                backgroundWorker1.WorkerReportsProgress = true;
                                backgroundWorker1.ReportProgress(7);
                            }

                        }
                        catch (Exception o)
                        {
                            checksrn = true;

                            backgroundWorker1.WorkerReportsProgress = true;
                            backgroundWorker1.ReportProgress(6);

                            
                        }
                    }
                }
                catch (Exception o)
                {

                    newline = true;
                    StrInTextBox = "STOP Listening..........";
                   
                    this.Invoke(new EventHandler(DisplayText));
                    //  tid1.Abort();

                    //  break;


                }
            }
        }

        private void button1_Click_1(object sender, EventArgs e)
        {
            
            
           tl.Stop();
           backgroundWorker1.WorkerSupportsCancellation = true;

           backgroundWorker1.CancelAsync();
               stserver = true;
           
        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            string srhelp = @"C:\AEWBCS\Smart_BCS\1PH\"+ Login_Page.boardname + "\\list.txt";
            Help.ShowHelp(this, srhelp);
            string[] lines = File.ReadAllLines(srhelp);
           
            param = File.ReadAllLines(srhelp);
          
           
        }

        private void listBox1_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            string mtr = listBox1.SelectedItem.ToString();
            string[] hh = new string[0];
            string[] hhh = new string[0];
            string[] ar = new string[1] { " " };

            hh = mtr.Split(' ', '\r');
            hhh = hh[0].Split('.', '\r');
            string et = hh[7].Remove(0, 3);
            Int32 yr = Convert.ToInt32(hh[5].ToString().Substring(6, 4).ToString());
            Int32 mn = Convert.ToInt32(hh[5].ToString().Substring(3, 2).ToString());
            Int32 day = Convert.ToInt32(hh[5].ToString().Substring(0, 2).ToString());
            Int32 hr = Convert.ToInt32(hh[6].ToString().Substring(0, 2).ToString());
            Int32 min = Convert.ToInt32(hh[6].ToString().Substring(3, 2).ToString());
            Int32 sec = Convert.ToInt32(hh[6].ToString().Substring(6, 2).ToString());

            TimeSpan tt = new DateTime(yr, mn, day, hr, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
            Int32 seconds = (int)tt.TotalSeconds;
            string sr = hhh[0].ToString() + "_" + seconds.ToString()+et;
            string path = "C:\\PUSH\\" + sr + ".txt";
            string[] lines = System.IO.File.ReadAllLines(path);
            string[] ll = new string[0]; 
            dt11 = new DataTable();


            dt11.Columns.Add("Parameter");

            dt11.Columns.Add("OBIS");
            dt11.Columns.Add("Value");
            DataRow dt11row = dt11.NewRow();
            for (int i = 0; i < lines.Length;i++ )
            {
                if(lines[i]!="")
                {
                    ll = lines[i].Split(',', '\r');
                dt11row["Parameter"] = ll[0].Trim();
                dt11row["OBIS"] = ll[1].Trim();
                dt11row["Value"] = ll[2].Trim();

                dt11.Rows.Add(dt11row.ItemArray);
                }
            }

            dataGridView1.DataSource = dt11;
            dataGridView1.Columns[0].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            dataGridView1.Columns[0].Width = 200;
            dataGridView1.Columns[1].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            dataGridView1.Columns[1].Width = 200;
            dataGridView1.Columns[2].AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
            dataGridView1.Columns[2].Width = 200;
            for (int i = 0; i < dataGridView1.Rows.Count; i++)
            {
                if (dataGridView1.Rows[i].Cells[2].Value.ToString() == "Occur")
                {
                    dataGridView1.Rows[i].DefaultCellStyle.BackColor = Color.LightGreen;
                }
            }
            var result = new StringBuilder();
            foreach (DataRow row in dt11.Rows)
            {
                for (int i = 0; i < dt11.Columns.Count; i++)
                {
                    result.Append(row[i].ToString());
                    result.Append(i == dt11.Columns.Count - 1 ? "\n" : "       ,");
                }
                result.AppendLine();
            }

            ///noofevent
            
          //  System.Diagnostics.Process.Start("notepad.exe", path);
        }

        private void contextMenuStrip1_Opening(object sender, CancelEventArgs e)
        {

        }

        private void clearLogToolStripMenuItem_Click(object sender, EventArgs e)
        {
             DialogResult dialogresult = MessageBox.Show("Do you want to continue to Erase All Log", "Attention !!!", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation);
             if (dialogresult == DialogResult.Yes)
             {
                 listBox1.Items.Clear();
                 string path = @"C:\PUSH";
                
                 System.IO.DirectoryInfo di = new DirectoryInfo(path);

                 foreach (FileInfo file in di.GetFiles())
                 {
                     file.Delete();
                 }
                 File.Delete(@"C:\PUSH\\"+ Login_Page.boardname + "\\event\\event.txt");
               //  if (Directory.Exists(path))
               //  {
               //     Directory.Delete(path,true);
                // }
                 dataGridView2.Rows.Clear();
             }
        }

        private void backgroundWorker2_ProgressChanged(object sender, ProgressChangedEventArgs e)
        {
            if (e.ProgressPercentage.ToString() == "1")
            {
                StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;

                //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "10")
            {
                StrInTextBox = left + " " + "cycle completed";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;

                //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "2")
            {
                StrInTextBox = "Received UA frame  - ...(OK)";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                // progressBar1.Value = progressBar1.Value + 10;
                // richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "3")
            {
                StrInTextBox = "Sending I - Request..." + "  " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
                //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "4")
            {
                StrInTextBox = "Response UA frame  - ...(OK)";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                // progressBar1.Value = progressBar1.Value + 10;
                // richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "0")
            {
                StrInTextBox = "Received UA frame  - ...NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                // progressBar1.Value = progressBar1.Value + 10;
            }
            ////realyconnectdisconectnotok///
            if (e.ProgressPercentage.ToString() == "-1")
            {
                StrInTextBox = "Received Action Response  - ..NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ///connect///
            if (e.ProgressPercentage.ToString() == "4")
            {
                StrInTextBox = "Sending I - Action..." + " " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            if (e.ProgressPercentage.ToString() == "5")
            {
                StrInTextBox = "Received Action Response  - ..OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ///highdisc
            if (e.ProgressPercentage.ToString() == "6")
            {
                StrInTextBox = "Sending I - Disc......OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            if (e.ProgressPercentage.ToString() == "7")
            {
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ////highdiscNOTOK
            if (e.ProgressPercentage.ToString() == "-2")
            {
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            //// StrInTextBox = "Asscoication Established..";
            if (e.ProgressPercentage.ToString() == "8")
            {
                StrInTextBox = "Asscoication Established..";


                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }//  //
            if (e.ProgressPercentage.ToString() == "-3")
            {


                StrInTextBox = "Server is not responding...";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;

                //  progressBar1.Value = progressBar1.Value + 10;
            }
        }

        private void backgroundWorker2_RunWorkerCompleted(object sender, RunWorkerCompletedEventArgs e)
        {
            progressBar1.Value = 100;
            // richTextBox1.Text = Environment.NewLine + StrInTextBox;
            if (success == true && connection.Connected == false && net == false)
            {
                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            }
            else if (success == false && connection.Connected == false && net == false)
            {
                richTextBox1.SelectionColor = Color.Red;
                StrInTextBox = "Client is not responding!!!!!!!";

                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
            }
            if (backrelay == true && connectiontype == "connect")
            {
                // progressBar1.Value = 100;
                StrInTextBox = "Operation Executed";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                newline = true;
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

                StrInTextBox = "Relayconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
                Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
                Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
                Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
                Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
                Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
                Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

                TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                Int32 seconds = (int)tt.TotalSeconds;

                listBox1.Items.Add(StrInTextBox);





                var result = new StringBuilder();

                result.Append(StrInTextBox.ToString());
                StrInTextBox = "";
                string mt = "Relayconnect" + "_" + seconds.ToString();
                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + "", false);
                objWriter.WriteLine(result.ToString());
                objWriter.Close();
            }
            if (backrelay == true && connectiontype == "disconnect")
            {
                // progressBar1.Value = 100;
                StrInTextBox = "Operation Executed";
                richTextBox1.SelectionColor = Color.Red;
                richTextBox1.SelectedText = Environment.NewLine + StrInTextBox;
                newline = true;
                String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm:ss");

                StrInTextBox = "Relaydisconnect" + "  updated on " + " " + PCDownloadingDate + " " + "ago";
                Int32 yr = Convert.ToInt32(PCDownloadingDate.ToString().Substring(6, 4).ToString());
                Int32 mn = Convert.ToInt32(PCDownloadingDate.ToString().Substring(3, 2).ToString());
                Int32 day = Convert.ToInt32(PCDownloadingDate.ToString().Substring(0, 2).ToString());
                Int32 hh = Convert.ToInt32(PCDownloadingDate.ToString().Substring(11, 2).ToString());
                Int32 min = Convert.ToInt32(PCDownloadingDate.ToString().Substring(14, 2).ToString());
                Int32 sec = Convert.ToInt32(PCDownloadingDate.ToString().Substring(17, 2).ToString());

                TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                Int32 seconds = (int)tt.TotalSeconds;

                listBox1.Items.Add(StrInTextBox);

                StrInTextBox = "";



                var result = new StringBuilder();

                result.Append(StrInTextBox.ToString());
                string mt = "Relaydisconnect" + "_" + seconds.ToString();
                StreamWriter objWriter = new StreamWriter("C:\\PUSH\\" + mt + "", false);
                objWriter.WriteLine(result.ToString());
                objWriter.Close();
            }
            backgroundWorker2.CancelAsync();
        }

        private void backgroundWorker5_ProgressChanged(object sender, ProgressChangedEventArgs e)
        {
            if (e.ProgressPercentage.ToString() == "1")
            {
                StrInTextBox = "Sending I - COSEMOpenRequest..." + "  " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;

                //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "10")
            {
                StrInTextBox = left + " " + "cycle completed";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;

                //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "2")
            {
                StrInTextBox = "Received UA frame  - ...(OK)";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                // progressBar1.Value = progressBar1.Value + 10;
                // richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "3")
            {
                StrInTextBox = "Sending I - Request..." + "  " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
                //  richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "4")
            {
                StrInTextBox = "Response UA frame  - ...(OK)";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                // progressBar1.Value = progressBar1.Value + 10;
                // richTextBox1.Text = Environment.NewLine + StrInTextBox;
            }
            if (e.ProgressPercentage.ToString() == "0")
            {
                StrInTextBox = "Received UA frame  - ...NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                // progressBar1.Value = progressBar1.Value + 10;
            }
            ////realyconnectdisconectnotok///
            if (e.ProgressPercentage.ToString() == "-1")
            {
                StrInTextBox = "Received Action Response  - ..NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ///connect///
            if (e.ProgressPercentage.ToString() == "4")
            {
                StrInTextBox = "Sending I - Action..." + " " + "OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            if (e.ProgressPercentage.ToString() == "5")
            {
                StrInTextBox = "Received Action Response  - ..OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ///highdisc
            if (e.ProgressPercentage.ToString() == "6")
            {
                StrInTextBox = "Sending I - Disc......OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            if (e.ProgressPercentage.ToString() == "7")
            {
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            ////highdiscNOTOK
            if (e.ProgressPercentage.ToString() == "-2")
            {
                StrInTextBox = "Received Disc frame  - ..";

                StrInTextBox = StrInTextBox + "......NOT OK";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }
            //// StrInTextBox = "Asscoication Established..";
            if (e.ProgressPercentage.ToString() == "8")
            {
                StrInTextBox = "Asscoication Established..";


                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                //  progressBar1.Value = progressBar1.Value + 10;
            }//  //
            if (e.ProgressPercentage.ToString() == "-3")
            {


                StrInTextBox = "Server is not responding...";
                richTextBox1.AppendText(Environment.NewLine);
                richTextBox1.AppendText(StrInTextBox);
                StrInTextBox = "";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;

                //  progressBar1.Value = progressBar1.Value + 10;
            }
        }

        private void backgroundWorker5_DoWork(object sender, DoWorkEventArgs e)
        {
            if (connectiontype == "counter")
            {
                association();
            }
            if (relaymode != "automode" && connectiontype == "connect")
            {
                backautorelayconnect();
            }
            if (relaymode != "automode" && connectiontype == "disconnect")
            {
                backrelaydisconnect();
            }
            if (relaymode == "automode" && connectiontype == "connect")
            {
                while (total > left)
                {
                    // textBox6.Text = left.ToString();
                    //  richTextBox1.Clear();

                    if (relaymode == "automode" && connectiontype == "connect")
                    {

                        backautorelayconnect();
                    }
                    if (backrelay == true)
                    {
                        connectiontype = "disconnect";
                        if (textBox4.Text != "")
                        {
                            Int32 dl = (Convert.ToInt32(textBox4.Text)) * 1000;

                            WaitNSeconds(dl);
                        }
                        else
                        {
                            Int32 dl = 2000;

                            WaitNSeconds(dl);
                        }
                        attempt = 0;
                        //   richTextBox1.Clear();
                        if (relaymode == "automode" && connectiontype == "disconnect")
                        {
                            //if (backgroundWorker2.IsBusy == true)
                            //{

                            //    if (backgroundWorker2.IsBusy == false)
                            //    {
                            //        backgroundWorker2.RunWorkerAsync();
                            //    }

                            //}
                            //else if (backgroundWorker2.IsBusy == false)
                            //{
                            //    backgroundWorker2.RunWorkerAsync();
                            //}
                            backrelaydisconnect();
                        }
                        if (backrelay == true)
                        {
                            backgroundWorker2.ReportProgress(10);
                            connectiontype = "connect";
                            left++;
                        }
                    }
                    else if (backrelay == false && attempt == 3)
                    {
                        total = left;
                        backgroundWorker2.ReportProgress(-3);

                    }
                    else if (backrelay == false && attempt < 3)
                    {
                        attempt++;
                    }
                }
            }
        }

        private void checkBox1_CheckedChanged_1(object sender, EventArgs e)
        {

        }

        private void button4_Click(object sender, EventArgs e)
        {

        }

        private void Disconnect_Click(object sender, EventArgs e)
        {

        }

        private void textBox1_TextChanged_1(object sender, EventArgs e)
        {

        }

        private void button2_Click_1(object sender, EventArgs e)
        {
            tl = new TcpListener(IPAddress.IPv6Any, port);
            progressBar1.Value = 0;
          //  AEWBCS\Smart_BCS\1PH
            string srhelp = @"C:\AEWBCS\Smart_BCS\1PH\" + Login_Page.boardname + "\\list.txt";


            param = File.ReadAllLines(srhelp);
            stserver = false;
            Control.CheckForIllegalCrossThreadCalls = false;
            backgroundWorker1.WorkerSupportsCancellation = false;

            backgroundWorker1.RunWorkerAsync();
        }

        private void button3_Click_1(object sender, EventArgs e)
        {
            dt11 = new DataTable();


            dt11.Columns.Add("Parameter");

            dt11.Columns.Add("OBIS");
            dt11.Columns.Add("Value");


            DataRow dt11row = dt11.NewRow();

            Buffer1 = new string[2] { "244","548"};
            int buf8 = 0;
            string serialno = "";
            float ValueToUpdate1;
            string srhelp = @"C:\AEWBCS\Smart_BCS\1PH\" + Login_Page.boardname + "\\list.txt";
            param = File.ReadAllLines(srhelp);
            for (int i = 1; i < Buffer1.Length; i++)
            {
                dt11row = dt11.NewRow();
                dataAscii = "";
                FieldData = Buffer1[i];
                //
                string[] pr = new string[0];
                string[] prm = param[buf8].Split('$');
                //if (prm[0] != "Cum kWh (Import)" && prm[0] != "Cum kVAh (Import)" && prm[0] != "Cum kWh (Export)" && prm[0] != "Cum kVAh (Export)")
                //{
                //    pr = prm[0].Split('(');
                //    DataFieldName = pr[0].Trim();
                //}
                //else
                //{
                DataFieldName = prm[0].Trim();
                //}

                ObisCodeunit(DataFieldName);
                ConvertForAllDatatype(DataFieldName);
                if (pr.Length == 2)
                {
                    DataFieldName = DataFieldName + " " + "(" + pr[1];
                }
                else
                {

                }
                ObisCodeunitinst(DataFieldName);
                DataFieldName = DataFieldName + " " + data;
                if (DataFieldName == "Push ID")
                {
                    dataAscii = "";
                    logicalnm = "";
                    string dtypeobsis = FieldData.Substring(0, 2);
                    obslen = 0;

                    for (int h = 1; h <= 6; h++)
                    {
                        string vl = (FieldData.Substring(obslen, 2));
                        if (vl == "00")
                        {

                        }
                        obb = obb + vl;
                        logicalnm = logicalnm + vl + ".";
                        obslen = obslen + 2;
                    }
                    dataAscii = logicalnm;
                    dataAscii = "0.0.25.9.0.255";
                }

                if (prm[1] == "0")
                {

                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                    Buffer7[Buffer7.Length - 1] = dataAscii;


                }
                if (prm[1] == "1")
                {

                    float ByteValueInDec = Int64.Parse(dataAscii);

                    ValueToUpdate1 = ByteValueInDec / 10;
                    dataAscii = ValueToUpdate1.ToString();
                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                    Buffer7[Buffer7.Length - 1] = dataAscii;

                }
                if (prm[1] == "2")
                {

                    float ByteValueInDec = Int64.Parse(dataAscii);

                    ValueToUpdate1 = ByteValueInDec / 100;
                    dataAscii = ValueToUpdate1.ToString();
                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                    Buffer7[Buffer7.Length - 1] = dataAscii;

                }
                if (prm[1] == "3")
                {

                    float ByteValueInDec = Int64.Parse(dataAscii);

                    ValueToUpdate1 = ByteValueInDec / 1000;
                    dataAscii = ValueToUpdate1.ToString();
                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                    Buffer7[Buffer7.Length - 1] = dataAscii;

                }
                if (prm[1] == "4")
                {

                    float ByteValueInDec = Int64.Parse(dataAscii);

                    ValueToUpdate1 = ByteValueInDec / 10000;
                    dataAscii = ValueToUpdate1.ToString();
                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                    Buffer7[Buffer7.Length - 1] = dataAscii;

                }
                if (prm[1] == "5")
                {

                    float ByteValueInDec = Int64.Parse(dataAscii);

                    ValueToUpdate1 = ByteValueInDec / 100000;
                    dataAscii = ValueToUpdate1.ToString();
                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                    Buffer7[Buffer7.Length - 1] = dataAscii;

                }
                if (DataFieldName == "Device ID")
                {

                    data = "0.0.96.1.2.255";
                }
                dt11row["Parameter"] = DataFieldName;
                dt11row["OBIS"] = data;
                dt11row["Value"] = dataAscii;



                dt11.Rows.Add(dt11row.ItemArray);

                buf8++;
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            
        }

        private void copyLogToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string s1 = "";
            foreach (object item in listBox1.Items) s1 += item.ToString() + "\r\n";
            Clipboard.SetText(s1);
        }

        private void linkLabel2_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {

        }

        private void contextMenuStrip2_Opening(object sender, CancelEventArgs e)
        {

        }

        private void toolStripMenuItem1_Click(object sender, EventArgs e)
        {
            string mtr = dataGridView2.CurrentCell.Value.ToString();
            if (mtr != "")
            {
                // StreamWriter objWriter =File.AppendText("C:\\PUSH\\event\\UB.txt");
                StreamWriter objWriter = new FileInfo("C:\\PUSH\\" + Login_Page.boardname + "\\event\\UB.txt").AppendText();
                objWriter.WriteLine(mtr.ToString());
                objWriter.Close();
            }
            //   Int32 gg = Convert.ToInt32(Array.IndexOf(Blist, mtr));
            Int32 gg = dataGridView2.CurrentCell.RowIndex;
            dataGridView2.Rows[gg].Cells[5].Value = "Block";
            dataGridView2.Rows[gg].Cells[5].Style.BackColor = Color.Red;
        }

        private void toolStripMenuItem2_Click(object sender, EventArgs e)
        {
            string mtr = dataGridView2.CurrentCell.Value.ToString();
            // string sr = @"C:\PUSH\event\UB.txt";
            // blocklist = File.ReadAllLines(sr);
            List<string> lst = File.ReadAllLines(@"C:\PUSH\"+ Login_Page.boardname + "\\event\\UB.txt").Where(arg => !string.IsNullOrWhiteSpace(arg)).ToList();
            lst.RemoveAll(x => x.Split('.')[0].Equals(mtr));
            File.WriteAllLines(@"C:\PUSH\"+ Login_Page.boardname + "\\event\\UB.txt", lst);
            //  Int32 gg = Convert.ToInt32(Array.IndexOf(Blist, mtr));
            Int32 gg = dataGridView2.CurrentCell.RowIndex;
            dataGridView2.Rows[gg].Cells[5].Value = "Unblock";
            dataGridView2.Rows[gg].Cells[5].Style.BackColor = Color.Green;
        }

      

       

      
      

      

       
    }
}

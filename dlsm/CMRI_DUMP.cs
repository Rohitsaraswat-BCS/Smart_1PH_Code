using System;
using System.Configuration;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO.Ports;
using System.Data.OleDb;
using System.Threading;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.IO;
using System.Globalization;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using System.Data.OleDb;
using System.Security.Cryptography;

namespace dlsm
{
    public partial class CMRI_DUMP : Form
    {
        public CMRI_DUMP()
        {
            InitializeComponent();
        }
        string[] formports = new string[0];

        string asciiString = "";
        string Error_TextfileName = "";
        public string ConvertHextoAscii(string HexString, string asciiString)
        {

            for (int i = 0; i < HexString.Length; i += 2)
            {
                if (HexString.Length >= i + 2)
                {
                    String hs = HexString.Substring(i, 2);
                    if (hs != "20")
                    {
                        asciiString = asciiString + System.Convert.ToChar(System.Convert.ToUInt32(HexString.Substring(i, 2), 16)).ToString();
                    }
                }
            }
            return asciiString;
        }
        private void CMRI_DUMP_Load(object sender, EventArgs e)
        {
            String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
            uint h = 256;
            string foldername1 = "DLMS_BCS_Error";
            //if (!Directory.Exists(@"C:\AEWBCS\HPSEB\" + foldername1))
            if (!Directory.Exists(@"C:\\AEWBCS\\Ordain_V1.1.10\\" + foldername1))
            {
                Directory.CreateDirectory(@"C:\\AEWBCS\\Ordain_V1.1.10\\" + foldername1);
            }
            Error_TextfileName = @"C:\AEWBCS\Ordain_V1.1.10\" + "\\DLMS_BCS_Error\\" + DateTime.Now.ToString("dd-MM-yyyy(h-mm-sstt)") + ".text";
            string hx = "F7E4";
            ushort intVal = Convert.ToUInt16(hx, 16);    // intVal = 65280
            ushort twosComp = (ushort)(~intVal + 1);          // twosComp = 256

            //  string hh = h.ToString();


            string[] ports = SerialPort.GetPortNames();
            //  string[] formports = SerialPort.GetPortNames();
            foreach (string port in ports)
            {
                Array.Resize(ref formports, formports.Length + 1);
                formports[formports.Length - 1] = port;

                comboBox1.Items.Add(port);


            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            serialPort1.Dispose();
            serialPort1.Close();
            try
            {
                if (!serialPort1.IsOpen)
                {
                    serialPort1.Close();
                }
                serialPort1.PortName = comboBox1.SelectedItem.ToString();
                label2.Text = serialPort1.PortName + " is Open.";
                serialPort1.Open();
                MessageBox.Show("" + serialPort1.PortName + " is Initialized ");

            }
            // give a message, if the port is not available:
            catch (Exception o)
            {
                File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                MessageBox.Show("Serial port " + serialPort1.PortName +
                   " cannot be opened!", "RS232 tester",
                   MessageBoxButtons.OK, MessageBoxIcon.Warning);
                //cmbComSelect.SelectedText = "";
                MessageBox.Show("Select serial port!");
            }
        }
        string mode = "";
        string[] modeupary = new string[0];
        string modeup;
        public void aewextractmeterlist()
        {
            makarry = new string[0];
            mtrary = new string[0];
            srary = new string[0];
            datary = new string[0];
            rtcary = new string[0];
            tbyteary = new string[0];
            cmriidary = new string[0];
            manuary = new string[0];
            mttypeupary = new string[0];
            categoryupary = new string[0];
            modeupary = new string[0];
            cnt = 0;
            make = "";
            mtrsr = "";
            srno = "";
            dat = "";
            rtc = "";
            tbyte = "";
            manf = "";
            cmriid = "";
            category = "";
            mode = "";
            mttype = "";
            makeup = "";
            srup = "";
            datup = "";
            mtrup = "";
            tbyteup = "";
            rtcup = "";
            cmriidup = "";
            manfup = "";
            mttypeup = "";
            categoryup = "";
            modeup = "";
            if (rcvArray.Length > 1)
            {
                for (int r = 0; r < rcvArray.Length; r++)
                {
                    if (progressBar1.Value >= 90)
                        progressBar1.Value = 10;
                    progressBar1.Value = progressBar1.Value + 10;
                    try
                    {

                        if (rcvArray[r] != "7C" && cnt == 0)
                        {
                            //string make = rcvArray[r] + rcvArray[r + 1] + rcvArray[r + 2] + rcvArray[r + 3] + rcvArray[r + 4] + rcvArray[r + 5] + rcvArray[r + 6] + rcvArray[r + 7] + rcvArray[r + 8] + rcvArray[r + 9] + rcvArray[r + 10] + rcvArray[r + 11] + rcvArray[r+12];
                            make = make + rcvArray[r];
                            // string mtrsr = 
                        }
                        if (rcvArray[r] == "7C")
                        {
                            cnt++;
                        }
                        if (rcvArray[r] != "7C" && cnt == 1)
                        {
                            mtrsr = mtrsr + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && cnt == 2)
                        {
                            srno = srno + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && cnt == 3)
                        {
                            dat = dat + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && cnt == 4)
                        {
                            rtc = rtc + rcvArray[r];
                        }
                        //if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 5)
                        //{
                        //    tbyte = tbyte + rcvArray[r];

                        //}
                        if (rcvArray[r] != "7C" && cnt == 5)
                        {
                            cmriid = cmriid + rcvArray[r];

                        }
                        if (rcvArray[r] != "7C" && cnt == 6)
                        {
                            manf = manf + rcvArray[r];
                            // manf = "Allied Engineering Works Pvt Ltd";
                            //mttype = mttype + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && cnt == 7)
                        {
                            mttype = mttype + rcvArray[r];

                        }
                        if (rcvArray[r] != "7C" && cnt == 8)
                        {
                            category = category + rcvArray[r];
                            // mode = mode + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && cnt == 9)
                        {
                            mode = mode + rcvArray[r];

                        }
                        /// if (cnt == 9 && category.Length == 4)
                        if ((rcvArray[r] == "7C" && rcvArray[r + 1] == "7E" && rcvArray[r + 2] == "0D" && r < rcvArray.Length) || (rcvArray[r] != "0D" && rcvArray[r + 1] != "0A" && r == rcvArray.Length - 1))
                        {
                            cnt = 0;
                            string rtcupdated = "";

                            r = r + 2;
                            //  makeup = ConvertHextoAscii(make, makeup);
                            FieldData = make;
                            ConvertForAllDatatype("make");
                            makeup = dataAscii;
                            dataAscii = "";
                            // srup = ConvertHextoAscii(srno, srup);
                            FieldData = srno;
                            ConvertForAllDatatype("srno");
                            srup = dataAscii;
                            dataAscii = "";
                            // datup = ConvertHextoAscii(dat, datup);
                            FieldData = dat;
                            ConvertForAllDatatype("dat");
                            datup = dataAscii;
                            dataAscii = "";
                            // mtrup = ConvertHextoAscii(mtrsr, mtrup);
                            FieldData = mtrsr;
                            ConvertForAllDatatype("MeterSerialNo");
                            mtrup = dataAscii;
                            dataAscii = "";
                            //  tbyteup = ConvertHextoAscii(tbyte, tbyteup);
                            // rtcup = ConvertHextoAscii(rtc, rtcup);
                            FieldData = rtc;
                            ConvertForAllDatatype("Real Time Clock (Date and Time)");
                            rtcup = dataAscii;
                            dataAscii = "";
                            //  cmriidup = ConvertHextoAscii(cmriid, cmriidup);
                            FieldData = cmriid;
                            ConvertForAllDatatype("CMRIID");
                            cmriidup = dataAscii;
                            dataAscii = "";
                            //  manfup = ConvertHextoAscii(manf, manfup);
                            FieldData = manf;
                            ConvertForAllDatatype("Metermanfucaror");
                            manfup = "Ällied Engineering Works Pvt Ltd";
                            dataAscii = "";
                            //  mttypeup = ConvertHextoAscii(mttype, mttypeup);
                            FieldData = mttype;
                            ConvertForAllDatatype("METER TYPE");
                            mttypeup = dataAscii;
                            dataAscii = "";
                            FieldData = category;
                            ConvertForAllDatatype("Category");
                            categoryup = dataAscii;
                            dataAscii = "";
                            FieldData = mode;
                            if (FieldData == "52")
                            {

                                modeup = "Optical";
                            }
                            else
                            {
                                //  modeup = "Optical";
                                modeup = "RJ/RS232";
                            }

                            if (mttypeup == "5")
                            {
                                mttypeup = "1-Ph,2-Wire,Static Watt-Hour Smart Meter";

                            }
                            else if (mttypeup == "4")
                            {
                                mttypeup = "3P-4W";
                            }
                            //else
                            //{
                            //    mttypeup = "N/A";
                            //}
                            // categoryup = ConvertHextoAscii(category, categoryup);
                            if (categoryup == null || categoryup == "")
                            {
                                categoryup = "N/A";
                            }
                            if (makeup == "")
                            {
                                makeup = "N/A";
                            }
                            Array.Resize(ref makarry, makarry.Length + 1);
                            makarry[makarry.Length - 1] = makeup;
                            if (srup == "")
                            {
                                srup = "N/A";
                            }
                            Array.Resize(ref srary, srary.Length + 1);
                            srary[srary.Length - 1] = srup;
                            if (datup == "")
                            {
                                datup = "N/A";
                            }
                            Array.Resize(ref datary, datary.Length + 1);
                            datary[datary.Length - 1] = datup;
                            if (mtrup == "")
                            {
                                mtrup = "N/A";
                            }
                            Array.Resize(ref mtrary, mtrary.Length + 1);
                            mtrary[mtrary.Length - 1] = mtrup;
                            if (tbyteup == "")
                            {
                                tbyteup = "N/A";
                            }
                            Array.Resize(ref tbyteary, tbyteary.Length + 1);
                            tbyteary[tbyteary.Length - 1] = tbyteup;
                            if (cmriidup == "")
                            {
                                cmriidup = "N/A";
                            }
                            Array.Resize(ref cmriidary, cmriidary.Length + 1);
                            cmriidary[cmriidary.Length - 1] = cmriidup;
                            if (rtcup == "")
                            {
                                rtcup = "N/A";
                            }
                            Array.Resize(ref rtcary, rtcary.Length + 1);
                            rtcary[rtcary.Length - 1] = rtcup;
                            if (mttypeup == "")
                            {
                                mttypeup = "N/A";
                            }
                            Array.Resize(ref mttypeupary, mttypeupary.Length + 1);
                            mttypeupary[mttypeupary.Length - 1] = mttypeup;
                            if (manfup == "")
                            {
                                manfup = "N/A";
                            }
                            Array.Resize(ref manuary, manuary.Length + 1);
                            manuary[manuary.Length - 1] = manfup;
                            if (makeup == "")
                            {
                                makeup = "N/A";
                            }
                            Array.Resize(ref categoryupary, categoryupary.Length + 1);
                            categoryupary[categoryupary.Length - 1] = categoryup;
                            Array.Resize(ref modeupary, modeupary.Length + 1);
                            modeupary[modeupary.Length - 1] = modeup;
                            make = "";
                            mtrsr = "";
                            srno = "";
                            dat = "";
                            rtc = "";
                            tbyte = "";
                            manf = "";
                            cmriid = "";
                            category = "";
                            mode = "";
                            mttype = "";
                            makeup = "";
                            srup = "";
                            datup = "";
                            mtrup = "";
                            tbyteup = "";
                            rtcup = "";
                            cmriidup = "";
                            manfup = "";
                            mttypeup = "";
                            categoryup = "";
                            modeup = "";
                            //Array.Resize(ref makarry, makarry.Length + 1);
                            //makarry[makarry.Length - 1] = make;
                        }

                    }
                    catch (Exception o)
                    {
                        File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                        //makeup = ConvertHextoAscii(make, makeup);
                        //srup = ConvertHextoAscii(srno, srup);
                        //datup = ConvertHextoAscii(dat, datup);
                        //mtrup = ConvertHextoAscii(mtrsr, mtrup);
                        //tbyteup = ConvertHextoAscii(tbyte, tbyteup);
                        //rtcup = ConvertHextoAscii(rtc, rtcup);
                        //Array.Resize(ref makarry, makarry.Length + 1);
                        //makarry[makarry.Length - 1] = makeup;
                        //Array.Resize(ref srary, srary.Length + 1);
                        //srary[srary.Length - 1] = srup;
                        //Array.Resize(ref datary, datary.Length + 1);
                        //datary[datary.Length - 1] = datup;
                        //Array.Resize(ref mtrary, mtrary.Length + 1);
                        //mtrary[mtrary.Length - 1] = mtrup;
                        //Array.Resize(ref tbyteary, tbyteary.Length + 1);
                        //tbyteary[tbyteary.Length - 1] = tbyteup;
                        //Array.Resize(ref rtcary, rtcary.Length + 1);
                        //rtcary[rtcary.Length - 1] = rtcup;
                        makeup = ConvertHextoAscii(make, makeup);
                        srup = ConvertHextoAscii(srno, srup);
                        datup = ConvertHextoAscii(dat, datup);
                        mtrup = ConvertHextoAscii(mtrsr, mtrup);
                        tbyteup = ConvertHextoAscii(tbyte, tbyteup);
                        rtcup = ConvertHextoAscii(rtc, rtcup);
                        cmriidup = ConvertHextoAscii(cmriid, cmriidup);
                        manfup = ConvertHextoAscii(manf, manfup);
                        mttypeup = ConvertHextoAscii(mttype, mttypeup);
                        modeup = ConvertHextoAscii(mode, modeup);
                        if (mttypeup == "5")
                        {
                            mttypeup = "1-Ph,2-Wire,Static Watt-Hour Smart Meter";

                        }
                        else if (mttypeup == "4")
                        {
                            mttypeup = "3P-4W";
                        }
                        else
                        {
                            mttypeup = "N/A";
                        }
                        categoryup = ConvertHextoAscii(category, categoryup);
                        if (categoryup == null || categoryup == "")
                        {
                            categoryup = "N/A";
                        }
                        if (makeup == "")
                        {
                            makeup = "N/A";
                        }
                        Array.Resize(ref makarry, makarry.Length + 1);
                        makarry[makarry.Length - 1] = makeup;
                        if (srup == "")
                        {
                            srup = "N/A";
                        }
                        Array.Resize(ref srary, srary.Length + 1);
                        srary[srary.Length - 1] = srup;
                        if (datup == "")
                        {
                            datup = "N/A";
                        }
                        Array.Resize(ref datary, datary.Length + 1);
                        datary[datary.Length - 1] = datup;
                        if (mtrup == "")
                        {
                            mtrup = "N/A";
                        }
                        Array.Resize(ref mtrary, mtrary.Length + 1);
                        mtrary[mtrary.Length - 1] = mtrup;
                        if (tbyteup == "")
                        {
                            tbyteup = "N/A";
                        }
                        Array.Resize(ref tbyteary, tbyteary.Length + 1);
                        tbyteary[tbyteary.Length - 1] = tbyteup;
                        if (cmriidup == "")
                        {
                            cmriidup = "N/A";
                        }
                        Array.Resize(ref cmriidary, cmriidary.Length + 1);
                        cmriidary[cmriidary.Length - 1] = cmriidup;
                        if (rtcup == "")
                        {
                            rtcup = "N/A";
                        }
                        Array.Resize(ref rtcary, rtcary.Length + 1);
                        rtcary[rtcary.Length - 1] = rtcup;
                        if (mttypeup == "")
                        {
                            mttypeup = "N/A";
                        }
                        Array.Resize(ref mttypeupary, mttypeupary.Length + 1);
                        mttypeupary[mttypeupary.Length - 1] = mttypeup;
                        if (manfup == "")
                        {
                            manfup = "N/A";
                        }
                        Array.Resize(ref manuary, manuary.Length + 1);
                        manuary[manuary.Length - 1] = manfup;
                        if (makeup == "")
                        {
                            makeup = "N/A";
                        }
                        Array.Resize(ref categoryupary, categoryupary.Length + 1);
                        categoryupary[categoryupary.Length - 1] = categoryup;
                        if (modeup == "R")
                        {
                            modeup = "RJ/RS232";
                        }
                        else
                        {
                            modeup = "Optical";
                        }
                        Array.Resize(ref modeupary, modeupary.Length + 1);
                        modeupary[modeupary.Length - 1] = modeup;
                    }

                }

                DataTable dt = new DataTable();

                dt.Columns.Add("SR");
                dt.Columns.Add("Meter Serial");

                dt.Columns.Add("Real Time Clock (Date and Time)");
                //   dt.Columns.Add("Device_Name");
                dt.Columns.Add("MAKE");
                dt.Columns.Add("Data Type");
                dt.Columns.Add("Length");
                dt.Columns.Add("CMRIID");
                //  dt.Columns.Add("MAKE");
                dt.Columns.Add("Device_Name");
                dt.Columns.Add("METER TYPE");
                dt.Columns.Add("Category");
                dt.Columns.Add("Mode");
                StringBuilder sb = new StringBuilder();
                //if (comboBox3.SelectedIndex == 1)
                //{
                //    //var index = Array.FindIndex(rcvArray, x => x.Equals("01"));
                //    for (int i = 48; i < 61; i++)
                //        sb.Append((Convert.ToInt32(rcvArray[i])).ToString("X"));
                //    for (int r = 0; r < srary.Length; r++)
                //        analogic_cmri_id.Add(sb.ToString());
                //}
                for (int r = 0; r < srary.Length; r++)
                {
                    DataRow dt11row = dt.NewRow();

                    dt11row["SR"] = srary[r];
                    dt11row["Meter Serial"] = mtrary[r];
                    dt11row["Real Time Clock (Date and Time)"] = rtcary[r];
                    // dt11row["Device_Name"] = makarry[r];
                    dt11row["MAKE"] = manuary[r];
                    dt11row["Data Type"] = datary[r];
                    dt11row["Length"] = tbyteary[r];
                    if (cmriidary[r] == "N/A")
                    {
                        cmriidary[r] = "0000000";
                    }
                    //if (comboBox3.SelectedIndex == 1)
                    //{

                    //    dt11row["CMRIID"] = cmriidary[r];
                    //}
                    //else
                    //{
                    dt11row["CMRIID"] = cmriidary[r];
                    //  }

                    dt11row["Device_Name"] = makarry[r];
                    dt11row["METER TYPE"] = mttypeupary[r];
                    dt11row["Category"] = categoryupary[r];
                    dt11row["Mode"] = modeupary[r];
                    dt.Rows.Add(dt11row.ItemArray);


                }
                dataGridView1.DataSource = dt;

            }


        }

        public void Aewlist()
        {
            realdata = true;
            rcvArray = new string[0];
            string data = "";
            byte[] file = new byte[1] { 0x4C };
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(file, 0, file.Length);
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            serialPort1.ReadTimeout = 4000;
            while (true)
            {
                try
                {

                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                        data = "";
                    }

                }
                catch (Exception o)
                {
                    // File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                    file = new byte[1] { 0x4B };
                    if (!serialPort1.IsOpen)
                        serialPort1.Open();
                    serialPort1.BaseStream.Flush();
                    serialPort1.DiscardInBuffer();
                    serialPort1.DiscardOutBuffer();
                    serialPort1.Write(file, 0, file.Length);
                    if (rcvArray.Length != 0)
                    {
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        aewextractmeterlist();
                        // extractmeterlist();
                    }
                    else
                        MessageBox.Show("Try again", "Message", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    progressBar1.Value = 100;
                    break;
                }
            }
        }
        private void button2_Click(object sender, EventArgs e)
        {
            progressBar1.Value = 0;
            // start();

            Aewlist();
            //   }
            if (progressBar1.Value <= 90)
                progressBar1.Value = 100;
        }
        public void start()
        {
            string data = "";
            byte[] file = new byte[1] { 0x24 };
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(file, 0, file.Length);
            serialPort1.ReadTimeout = 6000;
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            while (true)
            {
                try
                {

                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (data.Contains("06") && data.Length == 2)
                    {
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        shake();
                        break;
                    }
                }
                catch (TimeoutException t)
                {
                    //success = false;
                    File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                    MessageBox.Show("TRY AGAIN!!!!");
                    break;
                }
            }
        }
        public void shake()
        {
            string data = "";
            byte[] file = new byte[1] { 0x31 };
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(file, 0, file.Length);
            serialPort1.ReadTimeout = 6000;
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            while (true)
            {
                try
                {
                    //  serialPort1.ReadTimeout = 7000;
                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (data.Contains("06") && data.Length == 2)
                    {
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        map();
                        break;
                    }
                }
                catch (TimeoutException t)
                {
                    //success = false;
                    File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                    MessageBox.Show("TRY AGAIN!!!!");
                    break;
                }
            }
        }
        string datalen = "";
        Int32 dattlen;
        public void map()
        {
            string data = "";
            datalen = "";
            dattlen = 0;
            byte[] file = new byte[50] { 0x4C, 0x4F, 0x47, 0x49, 0x43, 0x41, 0x4C, 0x2E, 0x4D, 0x41, 0x50, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A };
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(file, 0, file.Length);
            serialPort1.ReadTimeout = 6000;
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            while (true)
            {
                try
                {
                    //     serialPort1.ReadTimeout = 7000;
                    if (progressBar1.Value >= 90)
                        progressBar1.Value = 10;
                    progressBar1.Value = progressBar1.Value + 10;
                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (data.Contains("0A") && data.Length > 2)
                    {
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        string dd = data.Remove(data.Length - 2, 2);
                        datalen = ConvertHextoAscii(dd, datalen);
                        dattlen = Convert.ToInt32(datalen);
                        list();
                        break;
                    }
                }
                catch (TimeoutException t)
                {
                    File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                    //success = false;
                    MessageBox.Show("TRY AGAIN!!!!");
                    break;
                }
            }
        }
        bool realdata;
        string[] rcvArray = new string[0];
        public void list()
        {
            rcvArray = new string[0];
            string data = "";
            byte[] file = new byte[1] { 0x06 };
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(file, 0, file.Length);
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            while (true)
            {
                try
                {
                    serialPort1.ReadTimeout = 3000;
                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (data == "FF")
                    {
                        // shake();
                        realdata = false;
                    }
                    if (data != "FF")
                    {
                        // shake();
                        realdata = true;
                    }
                    if (realdata)
                    {
                        Array.Resize(ref rcvArray, rcvArray.Length + 1);
                        rcvArray[rcvArray.Length - 1] = data;
                        data = "";
                    }

                }
                catch (Exception o)
                {
                    File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                    if (rcvArray.Length == dattlen)
                    {
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        extractmeterlist();
                    }
                    else
                    {
                        MessageBox.Show("TRY AGAIN!!!!");
                    }
                    //success = false;

                    break;
                }
            }
        }
        string make = "";
        string mtrsr = "";
        string srno = "";
        string dat = "";
        string rtc = "";
        string tbyte = "";
        string cmriid = "";
        string manf = "";
        string mttype = "";
        string category = "";
        string makeup;
        string mtrup;
        string srup;
        string datup;
        string rtcup;
        string tbyteup;
        string cmriidup;
        string manfup;
        string mttypeup;
        string categoryup;
        int cnt = 0;
        string[] makarry = new string[0];
        string[] mtrary = new string[0];
        string[] srary = new string[0];
        string[] datary = new string[0];
        string[] rtcary = new string[0];
        string[] tbyteary = new string[0];
        string[] cmriidary = new string[0];
        string[] manuary = new string[0];
        string[] mttypeupary = new string[0];
        string[] categoryupary = new string[0];
        public void extractmeterlist()
        {
            makarry = new string[0];
            mtrary = new string[0];
            srary = new string[0];
            datary = new string[0];
            rtcary = new string[0];
            tbyteary = new string[0];
            cmriidary = new string[0];
            manuary = new string[0];
            mttypeupary = new string[0];
            categoryupary = new string[0];

            cnt = 0;
            make = "";
            mtrsr = "";
            srno = "";
            dat = "";
            rtc = "";
            tbyte = "";
            manf = "";
            cmriid = "";
            category = "";
            mttype = "";
            makeup = "";
            srup = "";
            datup = "";
            mtrup = "";
            tbyteup = "";
            rtcup = "";
            cmriidup = "";
            manfup = "";
            mttypeup = "";
            categoryup = "";
            if (rcvArray.Length > 1)
            {
                for (int r = 0; r < rcvArray.Length; r++)
                {
                    if (progressBar1.Value >= 90)
                        progressBar1.Value = 10;
                    progressBar1.Value = progressBar1.Value + 10;
                    try
                    {

                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 0)
                        {
                            //string make = rcvArray[r] + rcvArray[r + 1] + rcvArray[r + 2] + rcvArray[r + 3] + rcvArray[r + 4] + rcvArray[r + 5] + rcvArray[r + 6] + rcvArray[r + 7] + rcvArray[r + 8] + rcvArray[r + 9] + rcvArray[r + 10] + rcvArray[r + 11] + rcvArray[r+12];
                            make = make + rcvArray[r];
                            // string mtrsr = 
                        }
                        if (rcvArray[r] == "7C")
                        {
                            cnt++;
                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 1)
                        {
                            mtrsr = mtrsr + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 2)
                        {
                            srno = srno + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 3)
                        {
                            dat = dat + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 4)
                        {
                            rtc = rtc + rcvArray[r];
                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 5)
                        {
                            tbyte = tbyte + rcvArray[r];

                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 6)
                        {
                            cmriid = cmriid + rcvArray[r];

                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 7)
                        {
                            manf = manf + rcvArray[r];

                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 8)
                        {
                            mttype = mttype + rcvArray[r];

                        }
                        if (rcvArray[r] != "7C" && rcvArray[r] != "0D" && rcvArray[r] != "0A" && cnt == 9)
                        {
                            category = category + rcvArray[r];

                        }
                        /// if (cnt == 9 && category.Length == 4)
                        if ((rcvArray[r] == "0D" && rcvArray[r + 1] == "0A" && r < rcvArray.Length) || (rcvArray[r] != "0D" && rcvArray[r + 1] != "0A" && r == rcvArray.Length - 1))
                        {
                            cnt = 0;
                            makeup = ConvertHextoAscii(make, makeup);
                            srup = ConvertHextoAscii(srno, srup);
                            datup = ConvertHextoAscii(dat, datup);
                            mtrup = ConvertHextoAscii(mtrsr, mtrup);
                            tbyteup = ConvertHextoAscii(tbyte, tbyteup);
                            rtcup = ConvertHextoAscii(rtc, rtcup);
                            cmriidup = ConvertHextoAscii(cmriid, cmriidup);
                            manfup = ConvertHextoAscii(manf, manfup);
                            mttypeup = ConvertHextoAscii(mttype, mttypeup);
                            if (mttypeup == "5")
                            {
                                mttypeup = "1-Ph,2-Wire,Static Watt-Hour Smart Meter";

                            }
                            else if (mttypeup == "4")
                            {
                                mttypeup = "3P-4W";
                            }
                            else
                            {
                                mttypeup = "N/A";
                            }
                            categoryup = ConvertHextoAscii(category, categoryup);
                            if (categoryup == null || categoryup == "")
                            {
                                categoryup = "N/A";
                            }
                            if (makeup == "")
                            {
                                makeup = "N/A";
                            }
                            Array.Resize(ref makarry, makarry.Length + 1);
                            makarry[makarry.Length - 1] = makeup;
                            if (srup == "")
                            {
                                srup = "N/A";
                            }
                            Array.Resize(ref srary, srary.Length + 1);
                            srary[srary.Length - 1] = srup;
                            if (datup == "")
                            {
                                datup = "N/A";
                            }
                            Array.Resize(ref datary, datary.Length + 1);
                            datary[datary.Length - 1] = datup;
                            if (mtrup == "")
                            {
                                mtrup = "N/A";
                            }
                            Array.Resize(ref mtrary, mtrary.Length + 1);
                            mtrary[mtrary.Length - 1] = mtrup;
                            if (tbyteup == "")
                            {
                                tbyteup = "N/A";
                            }
                            Array.Resize(ref tbyteary, tbyteary.Length + 1);
                            tbyteary[tbyteary.Length - 1] = tbyteup;
                            if (cmriidup == "")
                            {
                                cmriidup = "N/A";
                            }
                            Array.Resize(ref cmriidary, cmriidary.Length + 1);
                            cmriidary[cmriidary.Length - 1] = cmriidup;
                            if (rtcup == "")
                            {
                                rtcup = "N/A";
                            }
                            Array.Resize(ref rtcary, rtcary.Length + 1);
                            rtcary[rtcary.Length - 1] = rtcup;
                            if (mttypeup == "")
                            {
                                mttypeup = "N/A";
                            }
                            Array.Resize(ref mttypeupary, mttypeupary.Length + 1);
                            mttypeupary[mttypeupary.Length - 1] = mttypeup;
                            if (manfup == "")
                            {
                                manfup = "N/A";
                            }
                            Array.Resize(ref manuary, manuary.Length + 1);
                            manuary[manuary.Length - 1] = manfup;
                            if (makeup == "")
                            {
                                makeup = "N/A";
                            }
                            Array.Resize(ref categoryupary, categoryupary.Length + 1);
                            categoryupary[categoryupary.Length - 1] = categoryup;
                            make = "";
                            mtrsr = "";
                            srno = "";
                            dat = "";
                            rtc = "";
                            tbyte = "";
                            manf = "";
                            cmriid = "";
                            category = "";
                            mttype = "";
                            makeup = "";
                            srup = "";
                            datup = "";
                            mtrup = "";
                            tbyteup = "";
                            rtcup = "";
                            cmriidup = "";
                            manfup = "";
                            mttypeup = "";
                            categoryup = "";
                            //Array.Resize(ref makarry, makarry.Length + 1);
                            //makarry[makarry.Length - 1] = make;
                        }
                    }
                    catch (Exception o)
                    {
                        File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                        //makeup = ConvertHextoAscii(make, makeup);
                        //srup = ConvertHextoAscii(srno, srup);
                        //datup = ConvertHextoAscii(dat, datup);
                        //mtrup = ConvertHextoAscii(mtrsr, mtrup);
                        //tbyteup = ConvertHextoAscii(tbyte, tbyteup);
                        //rtcup = ConvertHextoAscii(rtc, rtcup);
                        //Array.Resize(ref makarry, makarry.Length + 1);
                        //makarry[makarry.Length - 1] = makeup;
                        //Array.Resize(ref srary, srary.Length + 1);
                        //srary[srary.Length - 1] = srup;
                        //Array.Resize(ref datary, datary.Length + 1);
                        //datary[datary.Length - 1] = datup;
                        //Array.Resize(ref mtrary, mtrary.Length + 1);
                        //mtrary[mtrary.Length - 1] = mtrup;
                        //Array.Resize(ref tbyteary, tbyteary.Length + 1);
                        //tbyteary[tbyteary.Length - 1] = tbyteup;
                        //Array.Resize(ref rtcary, rtcary.Length + 1);
                        //rtcary[rtcary.Length - 1] = rtcup;
                        makeup = ConvertHextoAscii(make, makeup);
                        srup = ConvertHextoAscii(srno, srup);
                        datup = ConvertHextoAscii(dat, datup);
                        mtrup = ConvertHextoAscii(mtrsr, mtrup);
                        tbyteup = ConvertHextoAscii(tbyte, tbyteup);
                        rtcup = ConvertHextoAscii(rtc, rtcup);
                        cmriidup = ConvertHextoAscii(cmriid, cmriidup);
                        manfup = ConvertHextoAscii(manf, manfup);
                        mttypeup = ConvertHextoAscii(mttype, mttypeup);
                        if (mttypeup == "5")
                        {
                            mttypeup = "1-Ph,2-Wire,Static Watt-Hour Smart Meter";

                        }
                        else if (mttypeup == "4")
                        {
                            mttypeup = "3P-4W";
                        }
                        else
                        {
                            mttypeup = "N/A";
                        }
                        categoryup = ConvertHextoAscii(category, categoryup);
                        if (categoryup == null || categoryup == "")
                        {
                            categoryup = "N/A";
                        }
                        if (makeup == "")
                        {
                            makeup = "N/A";
                        }
                        Array.Resize(ref makarry, makarry.Length + 1);
                        makarry[makarry.Length - 1] = makeup;
                        if (srup == "")
                        {
                            srup = "N/A";
                        }
                        Array.Resize(ref srary, srary.Length + 1);
                        srary[srary.Length - 1] = srup;
                        if (datup == "")
                        {
                            datup = "N/A";
                        }
                        Array.Resize(ref datary, datary.Length + 1);
                        datary[datary.Length - 1] = datup;
                        if (mtrup == "")
                        {
                            mtrup = "N/A";
                        }
                        Array.Resize(ref mtrary, mtrary.Length + 1);
                        mtrary[mtrary.Length - 1] = mtrup;
                        if (tbyteup == "")
                        {
                            tbyteup = "N/A";
                        }
                        Array.Resize(ref tbyteary, tbyteary.Length + 1);
                        tbyteary[tbyteary.Length - 1] = tbyteup;
                        if (cmriidup == "")
                        {
                            cmriidup = "N/A";
                        }
                        Array.Resize(ref cmriidary, cmriidary.Length + 1);
                        cmriidary[cmriidary.Length - 1] = cmriidup;
                        if (rtcup == "")
                        {
                            rtcup = "N/A";
                        }
                        Array.Resize(ref rtcary, rtcary.Length + 1);
                        rtcary[rtcary.Length - 1] = rtcup;
                        if (mttypeup == "")
                        {
                            mttypeup = "N/A";
                        }
                        Array.Resize(ref mttypeupary, mttypeupary.Length + 1);
                        mttypeupary[mttypeupary.Length - 1] = mttypeup;
                        if (manfup == "")
                        {
                            manfup = "N/A";
                        }
                        Array.Resize(ref manuary, manuary.Length + 1);
                        manuary[manuary.Length - 1] = manfup;
                        if (makeup == "")
                        {
                            makeup = "N/A";
                        }
                        Array.Resize(ref categoryupary, categoryupary.Length + 1);
                        categoryupary[categoryupary.Length - 1] = categoryup;
                    }

                }

                DataTable dt = new DataTable();

                dt.Columns.Add("SR");
                dt.Columns.Add("Meter Serial");

                dt.Columns.Add("Real Time Clock (Date and Time)");
                //   dt.Columns.Add("Device_Name");
                dt.Columns.Add("MAKE");
                dt.Columns.Add("Data Type");
                dt.Columns.Add("Length");
                dt.Columns.Add("CMRIID");
                //  dt.Columns.Add("MAKE");
                dt.Columns.Add("Device_Name");
                dt.Columns.Add("Metertype");
                dt.Columns.Add("Category");

                for (int r = 0; r < srary.Length; r++)
                {
                    DataRow dt11row = dt.NewRow();

                    dt11row["SR"] = srary[r];
                    dt11row["Meter Serial"] = mtrary[r];
                    dt11row["Real Time Clock (Date and Time)"] = rtcary[r];
                    // dt11row["Device_Name"] = makarry[r];
                    dt11row["MAKE"] = manuary[r];
                    dt11row["Data Type"] = datary[r];
                    dt11row["Length"] = tbyteary[r];
                    dt11row["CMRIID"] = cmriidary[r];
                    //   dt11row["MAKE"] = manuary[r];
                    dt11row["Device_Name"] = makarry[r];
                    dt11row["Metertype"] = mttypeupary[r];
                    dt11row["Category"] = categoryupary[r];
                    dt.Rows.Add(dt11row.ItemArray);


                }
                dataGridView1.DataSource = dt;
                byte[] file = new byte[1] { 0x06 };
                if (!serialPort1.IsOpen)
                    serialPort1.Open();
                serialPort1.BaseStream.Flush();
                serialPort1.DiscardInBuffer();
                serialPort1.DiscardOutBuffer();
                serialPort1.Write(file, 0, file.Length);
            }


        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        public void allstart()
        {
            string data = "";
            byte[] file = new byte[1] { 0x24 };
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(file, 0, file.Length);
            serialPort1.ReadTimeout = 8000;
            while (true)
            {
                try
                {

                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (data.Contains("06") && data.Length == 2)
                    {
                        data = "";
                        byte[] file1 = new byte[1] { 0x32 };
                        if (!serialPort1.IsOpen)
                            serialPort1.Open();
                        serialPort1.BaseStream.Flush();
                        serialPort1.DiscardInBuffer();
                        serialPort1.DiscardOutBuffer();
                        serialPort1.Write(file1, 0, file1.Length);
                        while (true)
                        {
                            try
                            {
                                serialPort1.ReadTimeout = 6000;
                                int serialdata12 = serialPort1.ReadByte();
                                string DataInHex1 = serialdata12.ToString("X");
                                if (DataInHex1.Length == 1)
                                    DataInHex1 = "0" + DataInHex1;
                                data = data + DataInHex;
                                if (data.Contains("06") && data.Length == 2)
                                {
                                    alldwld();
                                    break;
                                }
                            }
                            catch (TimeoutException t)
                            {
                                File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                                break;
                            }
                        }
                        // shake();
                        //  break;
                    }
                }
                catch (TimeoutException t)
                {
                    File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                    //success = false;
                    MessageBox.Show("TRY AGAIN!!!!");
                    break;
                }
                break;
            }
        }
        public void selectdwld()
        {
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            try
            {
                string data = "";
                byte[] file = new byte[1] { 0x24 };
                if (!serialPort1.IsOpen)
                    serialPort1.Open();
                serialPort1.BaseStream.Flush();
                serialPort1.DiscardInBuffer();
                serialPort1.DiscardOutBuffer();
                serialPort1.Write(file, 0, file.Length);
                serialPort1.ReadTimeout = 8000;
                while (true)
                {
                    try
                    {

                        int serialdata1 = serialPort1.ReadByte();
                        string DataInHex = serialdata1.ToString("X");
                        if (DataInHex.Length == 1)
                            DataInHex = "0" + DataInHex;
                        data = data + DataInHex;
                        if (data.Contains("06") && data.Length == 2)
                        {
                            if (progressBar1.Value >= 90)
                                progressBar1.Value = 10;
                            progressBar1.Value = progressBar1.Value + 10;
                            data = "";
                            byte[] file1 = new byte[1] { 0x32 };
                            if (!serialPort1.IsOpen)
                                serialPort1.Open();
                            serialPort1.BaseStream.Flush();
                            serialPort1.DiscardInBuffer();
                            serialPort1.DiscardOutBuffer();
                            serialPort1.Write(file1, 0, file1.Length);
                            while (true)
                            {
                                try
                                {
                                    serialPort1.ReadTimeout = 6000;
                                    int serialdata12 = serialPort1.ReadByte();
                                    string DataInHex1 = serialdata12.ToString("X");
                                    if (DataInHex1.Length == 1)
                                        DataInHex1 = "0" + DataInHex1;
                                    data = data + DataInHex;
                                    if (data.Contains("06") && data.Length == 2)
                                    {
                                        if (progressBar1.Value >= 90)
                                            progressBar1.Value = 10;
                                        progressBar1.Value = progressBar1.Value + 10;
                                        dwld();
                                        break;
                                    }
                                }
                                catch (TimeoutException t)
                                {
                                    File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                                    break;
                                }
                            }
                            // shake();
                            //  break;
                        }
                    }
                    catch (TimeoutException t)
                    {
                        File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                        sucesss = false;
                        MessageBox.Show("TRY AGAIN!!!!");
                        break;
                    }
                    break;
                }
            }
            finally
            {
                serialPort1.Close();
            }
        }
        string dbpath = @"C:\AEWBCS\Smart_BCS\1PH\" + Login_Page.bcsversion;
        public void AEWexct()
        {
            Error_TextfileName = dbpath + "\\DLMS_BCS_Error\\" + DateTime.Now.ToString("dd-MM-yyyy(h-mm-sstt)") + ".text";
            List<byte> cmribytesread = new List<byte>();
            Int32 byteread; Int32 numberOfBytesToRead = 0;
            Byte[] newReceivedData = new Byte[0];
            Byte[] ENDData = new Byte[3] { 080, 069, 078 };
            label3.Visible = true;

            for (int r = 0; r < listall.Length; r++)
            {

                indsel = listall[r];
                Int32 indx = Int32.Parse(indsel.ToString());
                label3.Text = "CMRI is uploading Sr no   " + indx + "  plz do not remove CMRI!!!!!!!!";
                indx = indx - 1;
                try
                {
                    cmriidd = dataGridView1.Rows[indx].Cells[6].Value.ToString();
                }
                catch (Exception o)
                {
                    cmriidd = "";
                }
                string data = "";

                byte[] stf = encoding.GetBytes(indsel.ToString());

                rcvArray = new string[0];
                if (!serialPort1.IsOpen)
                    serialPort1.Open();
                serialPort1.BaseStream.Flush();
                serialPort1.DiscardInBuffer();
                serialPort1.DiscardOutBuffer();
                serialPort1.Write(stf, 0, stf.Length);
                newReceivedData = new Byte[0];
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                // cmribytesread = new List<byte>();
                byteread = 0; numberOfBytesToRead = 0;
                serialPort1.ReadTimeout = 4000;
                while (true)
                {

                    try
                    {

                        numberOfBytesToRead = serialPort1.BytesToRead;

                        //   newReceivedData = new byte[numberOfBytesToRead];
                        //    serialPort1.Read(newReceivedData, 0, numberOfBytesToRead);
                        byteread = serialPort1.ReadByte();

                        cmribytesread.Add(Convert.ToByte(byteread));
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;

                    }
                    catch (Exception ex)
                    {

                        var type = ex.GetType();
                        if (type.FullName == "System.TimeoutException" && cmribytesread.Count > 2)
                        {

                            sucesss = true;
                            cmribytesread.Add((ENDData[0]));
                            cmribytesread.Add((ENDData[1]));
                            cmribytesread.Add((ENDData[2]));

                            byte[] file = new byte[1] { 0x4B };
                            rcvArray = new string[0];
                            if (!serialPort1.IsOpen)
                                serialPort1.Open();
                            serialPort1.BaseStream.Flush();
                            serialPort1.DiscardInBuffer();
                            serialPort1.DiscardOutBuffer();
                            serialPort1.Write(file, 0, file.Length);
                            Thread.Sleep(1000);
                        }
                        else
                        {
                            // File.AppendAllText(Error_TextfileName, Convert.ToString(ex) + "\r\n");
                            sucesss = false;
                            //  r--;
                        }
                        break;

                    }

                }
            }
            if (sucesss == true)
            {
                label3.Text = "Extraction process start in BCS Now u can remove CMRI....";
                string nwdata = "";
                rcvArrayobs = new string[0];
                rcvArraydata = new string[0];
                atr = new string[0];
                byte[] newReceivedData1 = cmribytesread.ToArray();


                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;

                mastercounter = cmribytesread.Count;

                DatabaseInsertion(newReceivedData1, mastercounter);
                Array.Clear(newReceivedData, 0, newReceivedData.Length);
                mastercounter = 0;
            }
        }
        string indsel;
        bool strtseldata;
        bool sucesss;
        string dump = "";
        string dwnldmode = "";
        bool billdt = false;
        string[] modeall = new string[0];
        private void button4_Click(object sender, EventArgs e)
        {
            //  directAll();
            billdt = false;
            dump = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            dump = dump.Replace("-", "/");
            listall = new string[0];
            foreach (DataGridViewRow row in this.dataGridView1.Rows)
            {

                if (row.Cells[0].Value != null)

                    if (row.Cells[0].Selected.ToString().ToLower() == "true")
                    {
                        Array.Resize(ref listall, listall.Length + 1);
                        listall[listall.Length - 1] = row.Cells[0].Value.ToString();
                        cmriidd = row.Cells[6].Value.ToString();
                        Array.Resize(ref modeall, modeall.Length + 1);
                        modeall[modeall.Length - 1] = row.Cells[10].Value.ToString();

                    }
            }
            strtseldata = true;

            for (int r = 0; r < listall.Length; r++)
            {
                indsel = listall[r];
                dwnldmode = modeall[r];
                Int32 indx = Int32.Parse(indsel.ToString());
                indx = indx - 1;

                //  cmriidd = "1111111111111";
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                AEWexct();
            }
            if (progressBar1.Value <= 90)
                progressBar1.Value = 100;
            if (sucesss != false)
            {
                // allextract();
                MessageBox.Show("Extraction completed", "Message", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
                MessageBox.Show("Extraction not completed", "Message", MessageBoxButtons.OK, MessageBoxIcon.Information);
            if (progressBar1.Value <= 90)
                progressBar1.Value = 100;
        }
        System.Text.UTF8Encoding encoding = new System.Text.UTF8Encoding();
        Int32 legnhtdata;
        string cmriidd = "";
        String PCDownloadingDate = "";
        string[] listall = new string[0];
        public void dwld()
        {
            PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
            legnhtdata = 0;
            //  string mtsr1 = dataGridView1.SelectedRows.
            string data = "";

            //   string nm = listBox1
            //listall= dataGridView1.SelectedRows.ToString();
            // foreach (object obj in dataGridView1.CurrentRow)
            // {
            //     Array.Resize(ref listall, listall.Length + 1);
            //     listall[listall.Length - 1] = obj.ToString();
            // }
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            Int32 indx = Int32.Parse(indsel.ToString());
            indx = indx - 1;
            //   Int32 indx = Int32.Parse(dataGridView1.CurrentRow.Index.ToString());
            string f = dataGridView1.Rows[indx].Cells[0].Value.ToString();
            // string cmrirtc = dataGridView1.Rows[indx].Cells[0].Value.ToString();
            byte[] stf = encoding.GetBytes(f.ToString());
            cmriidd = dataGridView1.Rows[indx].Cells[6].Value.ToString();
            byte[] file = new byte[49] { 0x2E, 0x44, 0x41, 0x54, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A };
            for (int i = 0; i < file.Length; i++)
            {
                Array.Resize(ref stf, stf.Length + 1);
                stf[stf.Length - 1] = file[i];
            }
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(stf, 0, stf.Length);
            while (true)
            {
                try
                {
                    serialPort1.ReadTimeout = 7000;
                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (data.Contains("0A") && data.Length > 2)
                    {
                        //  legnhtdata = data
                        data = "";
                        string len = "";
                        byte[] file2 = new byte[1] { 0x06 };
                        if (!serialPort1.IsOpen)
                            serialPort1.Open();
                        serialPort1.BaseStream.Flush();
                        serialPort1.DiscardInBuffer();
                        serialPort1.DiscardOutBuffer();
                        serialPort1.Write(file2, 0, file2.Length);
                        while (true)
                        {
                            try
                            {
                                serialPort1.ReadTimeout = 6000;
                                int serialdata12 = serialPort1.ReadByte();
                                string DataInHex2 = serialdata12.ToString("X");
                                if (DataInHex2.Length == 1)
                                    DataInHex2 = "0" + DataInHex2;
                                data = data + DataInHex2;
                                len = len + System.Convert.ToChar(System.Convert.ToUInt32(DataInHex2, 16)).ToString();

                                if (data.Contains("0A") && data.Length > 2)
                                {
                                    if (progressBar1.Value >= 90)
                                        progressBar1.Value = 10;
                                    progressBar1.Value = progressBar1.Value + 10;
                                    // string h = (data.Substring(0, data.Length - 2));
                                    legnhtdata = Int32.Parse(len);
                                    exct();
                                    break;
                                }
                            }
                            catch (Exception o)
                            {
                                File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                                break;
                            }
                        }
                        break;
                    }
                }
                catch (TimeoutException t)
                {
                    File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                    sucesss = false;
                    MessageBox.Show("TRY AGAIN!!!!");
                    break;
                }
            }

        }
        public void alldwld()
        {
            PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
            legnhtdata = 0;
            //  string mtsr1 = dataGridView1.SelectedRows.
            string data = "";
            // Int32 indx = Int32.Parse(dataGridView1.CurrentRow.Index.ToString());
            Int32 indx = cntt;
            string f = dataGridView1.Rows[indx].Cells[0].Value.ToString();
            // string cmrirtc = dataGridView1.Rows[indx].Cells[0].Value.ToString();
            byte[] stf = encoding.GetBytes(f.ToString());
            cmriidd = dataGridView1.Rows[indx].Cells[6].Value.ToString();
            byte[] file = new byte[49] { 0x2E, 0x44, 0x41, 0x54, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A };
            for (int i = 0; i < file.Length; i++)
            {
                Array.Resize(ref stf, stf.Length + 1);
                stf[stf.Length - 1] = file[i];
            }
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(stf, 0, stf.Length);
            while (true)
            {
                try
                {
                    serialPort1.ReadTimeout = 7000;
                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (data.Contains("0A") && data.Length > 2)
                    {
                        //  legnhtdata = data
                        data = "";
                        string len = "";
                        byte[] file2 = new byte[1] { 0x06 };
                        if (!serialPort1.IsOpen)
                            serialPort1.Open();
                        serialPort1.BaseStream.Flush();
                        serialPort1.DiscardInBuffer();
                        serialPort1.DiscardOutBuffer();
                        serialPort1.Write(file2, 0, file2.Length);
                        while (true)
                        {
                            try
                            {
                                serialPort1.ReadTimeout = 6000;
                                int serialdata12 = serialPort1.ReadByte();
                                string DataInHex2 = serialdata12.ToString("X");
                                if (DataInHex2.Length == 1)
                                    DataInHex2 = "0" + DataInHex2;
                                data = data + DataInHex2;
                                len = len + System.Convert.ToChar(System.Convert.ToUInt32(DataInHex2, 16)).ToString();

                                if (data.Contains("0A") && data.Length > 2)
                                {
                                    // string h = (data.Substring(0, data.Length - 2));
                                    legnhtdata = Int32.Parse(len);
                                    exct();
                                    break;
                                }
                            }
                            catch (Exception o)
                            {
                                File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                                break;
                            }
                        }
                        break;
                    }
                }
                catch (TimeoutException t)
                {
                    File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                    //success = false;
                    MessageBox.Show("TRY AGAIN!!!!");
                    break;
                }
            }

        }
        Int32 noofmtr = 0;
        public void dwldall()
        {
            legnhtdata = 0;
            noofmtr = 0;
            //  string mtsr1 = dataGridView1.SelectedRows.
            string data = "";


            byte[] file = new byte[50] { 0x2A, 0x2E, 0x44, 0x41, 0x54, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A, 0x0A };
            //for (int i = 0; i < file.Length; i++)
            //{
            //    Array.Resize(ref stf, stf.Length + 1);
            //    stf[stf.Length - 1] = file[i];
            //}
            if (!serialPort1.IsOpen)
            {

                serialPort1.Open();
            }
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(file, 0, file.Length);
            serialPort1.ReadTimeout = 6000;
            while (true)
            {
                try
                {
                    //  serialPort1.ReadTimeout = 7000;
                    int serialdata1 = serialPort1.ReadByte();
                    string DataInHex = serialdata1.ToString("X");
                    if (DataInHex.Length == 1)
                        DataInHex = "0" + DataInHex;
                    data = data + DataInHex;
                    if (data.Contains("0A") && data.Length > 2)
                    {
                        string mtrno = data.Remove(data.Length - 2, 2);
                        noofmtr = Convert.ToInt32(mtrno);
                        //  legnhtdata = data
                        for (int i = 1; i <= noofmtr; i++)
                        {
                            data = "";
                            string len = "";

                            byte[] file2 = new byte[1] { 0x06 };
                            if (!serialPort1.IsOpen)
                                serialPort1.Open();
                            serialPort1.BaseStream.Flush();
                            serialPort1.DiscardInBuffer();
                            serialPort1.DiscardOutBuffer();
                            serialPort1.Write(file2, 0, file2.Length);
                            serialPort1.ReadTimeout = 6000;
                            while (true)
                            {
                                try
                                {
                                    //   serialPort1.ReadTimeout = 6000;
                                    int serialdata12 = serialPort1.ReadByte();
                                    string DataInHex2 = serialdata12.ToString("X");
                                    if (DataInHex2.Length == 1)
                                        DataInHex2 = "0" + DataInHex2;
                                    data = data + DataInHex2;
                                    if (data.Contains("2E4441540A") && data.Length > 2)
                                    {
                                        string sr = data.Remove(data.Length - 10, 10);
                                        Int32 chsr = Convert.ToInt32(sr);

                                        file2 = new byte[1] { 0x06 };
                                        if (!serialPort1.IsOpen)
                                            serialPort1.Open();
                                        serialPort1.BaseStream.Flush();
                                        serialPort1.DiscardInBuffer();
                                        serialPort1.DiscardOutBuffer();
                                        serialPort1.Write(file2, 0, file2.Length);
                                        serialPort1.ReadTimeout = 6000;
                                        data = "";
                                        while (true)
                                        {
                                            try
                                            {

                                                serialdata12 = serialPort1.ReadByte();
                                                DataInHex2 = serialdata12.ToString("X");
                                                if (DataInHex2.Length == 1)
                                                    DataInHex2 = "0" + DataInHex2;
                                                data = data + DataInHex2;
                                                len = len + System.Convert.ToChar(System.Convert.ToUInt32(DataInHex2, 16)).ToString();

                                                if (data.Contains("0A") && data.Length > 2)
                                                {
                                                    // string h = (data.Substring(0, data.Length - 2));
                                                    len = len.Replace("\n", "");
                                                    legnhtdata = Int32.Parse(len);
                                                    exct();
                                                    //      i++;
                                                    break;
                                                }
                                            }
                                            catch (Exception o)
                                            {
                                                File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                                                break;
                                            }
                                        }
                                        break;
                                    }
                                }
                                catch (Exception o)
                                {
                                    File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                                    break;
                                }
                            }
                        }
                    }
                }
                catch (TimeoutException t)
                {
                    File.AppendAllText(Error_TextfileName, Convert.ToString(t) + "\r\n");
                    //success = false;
                    MessageBox.Show("TRY AGAIN!!!!");
                    break;
                }
            }

        }
        string[] rcvArrayobs = new string[0];
        string[] rcvArraydata = new string[0];
        string[] atr = new string[0];
        Int32 mastercounter = 0;
        public void exct()
        {
            string data = "";
            byte[] file = new byte[1] { 0x06 };
            rcvArray = new string[0];
            if (!serialPort1.IsOpen)
                serialPort1.Open();
            serialPort1.BaseStream.Flush();
            serialPort1.DiscardInBuffer();
            serialPort1.DiscardOutBuffer();
            serialPort1.Write(file, 0, file.Length);
            Byte[] newReceivedData = new Byte[0];
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            while (true)
            {

                try
                {
                    int numberOfBytesToRead;
                    Thread.Sleep(100000);
                    numberOfBytesToRead = serialPort1.BytesToRead;
                    // string hh = serialPort1.ReadLine();
                    newReceivedData = new Byte[numberOfBytesToRead];
                    //  serialPort1.DataReceived +=
                    // new SerialDataReceivedEventHandler(_serialPort_DataReceived);
                    //   serialPort1.Read(newReceivedData, 0, legnhtdata);
                    serialPort1.Read(newReceivedData, 0, numberOfBytesToRead);
                    if (newReceivedData.Length == numberOfBytesToRead && legnhtdata == newReceivedData.Length)
                    {
                        sucesss = true;
                        break;
                    }
                    else
                    {
                        sucesss = false;
                        break;
                    }
                }
                catch (Exception o)
                {
                    File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                    sucesss = false;
                    break;
                }

            }
            if (sucesss == true)
            {
                string nwdata = "";
                rcvArrayobs = new string[0];
                rcvArraydata = new string[0];
                atr = new string[0];
                Byte[] newReceivedData1 = new Byte[0];
                int bytes = newReceivedData.Length;
                newReceivedData1 = new byte[bytes];

                Array.Copy(newReceivedData, 0, newReceivedData1, 0, newReceivedData.Length);
                file = new byte[1] { 0x06 };
                rcvArray = new string[0];
                if (!serialPort1.IsOpen)
                    serialPort1.Open();
                serialPort1.BaseStream.Flush();
                serialPort1.DiscardInBuffer();
                serialPort1.DiscardOutBuffer();
                serialPort1.Write(file, 0, file.Length);
                if (progressBar1.Value >= 90)
                    progressBar1.Value = 10;
                progressBar1.Value = progressBar1.Value + 10;
                mastercounter = newReceivedData.Length;

                DatabaseInsertion(newReceivedData1, mastercounter);
                Array.Clear(newReceivedData, 0, newReceivedData.Length);
                mastercounter = 0;
            }
        }
        void _serialPort_DataReceived(object sender, SerialDataReceivedEventArgs e)
        {
            int dataLength = serialPort1.BytesToRead;
            byte[] data = new byte[dataLength];
            int nbrDataRead = serialPort1.Read(data, 0, dataLength);
            if (nbrDataRead == 0)
                return;

            // Send data to whom ever interested
            //  if (NewSerialDataRecieved != null)
            //      NewSerialDataRecieved(this, new SerialDataEventArgs(data));
        }
        OleDbConnection con;
        OleDbCommand cmd;
        OleDbDataReader dr;
        OleDbDataAdapter adp;
        string receive_string;
        // string data;
        Int32 packetno = 0, serialno = 0;
        string TextfileName;
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        //   string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";

        public void DatabaseInsertion(byte[] newReceivedData11, int mastercounter)

        {
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string foldername1 = "DLMSBCSTextfile";
            if (!Directory.Exists(@"C:\AEWBCS\Ordain_V1.1.10\" + foldername1))
            {
                Directory.CreateDirectory(@"C:\AEWBCS\Ordain_V1.1.10\" + foldername1);
            }


            TextfileName = @"C:\AEWBCS\Ordain_V1.1.10\" + "\\DLMSBCSTextfile\\" + DateTime.Now.ToString("dd-MM-yyyy(h-mm-sstt)") + ".text";

            PCDownloadingDate = PCDownloadingDate.Replace("-", "/");
            con = new OleDbConnection(ConnectionString);

            con.Open();
            string dbQuery = "DELETE * FROM PORT ";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            string Indexz = "Select Count(*) from GeneralTbl";
            //c.Open();
            cmd = new OleDbCommand(Indexz, con);
            Indx = (Int32)cmd.ExecuteScalar();
            Indx = Indx + 1;
            if (Indx > 1)
            {
                string IndexValue11 = "Select [Index] from GeneralTbl order by Index desc";
                OleDbDataAdapter tempdaa = new OleDbDataAdapter(IndexValue11, con);
                DataTable tempdtt = new DataTable();

                tempdaa.Fill(tempdtt);
                string g1 = tempdtt.Rows[0][0].ToString();
                Indx = int.Parse(g1);
                Indx = Indx + 1;
            }

            string sql = "Delete from CMRIID where [Index] = " + Indx + "";
            cmd = new OleDbCommand(sql, con);
            cmd.ExecuteScalar();
            string board = dlsm.MDIParent1.boardd;
            sql = "UPDATE  GeneralTbl SET [RSDevice] =('" + board + "') WHERE [Index]=(" + Indx + ")";
            cmd = new OleDbCommand(sql, con);
            cmd.ExecuteScalar();
            string IndexValue = "INSERT INTO CMRIID ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
            sql = "UPDATE  CMRIID SET [Cmriid] =('" + cmriidd + "') WHERE [Index]=(" + Indx + ")";
            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
            cmd = new OleDbCommand(sql, con);

            cmd.ExecuteScalar();
            sql = "UPDATE  CMRIID SET [CMRIRTC] =('" + PCDownloadingDate + "') WHERE [Index]=(" + Indx + ")";
            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
            cmd = new OleDbCommand(sql, con);
            cmd.ExecuteScalar();

            try
            {
                receive_string = "";
                int srno = 1;
                int ir;

                if (newReceivedData11.Length > 1)
                {
                    string PCDownloadingDate1 = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
                    PCDownloadingDate1 = PCDownloadingDate1.Replace("-", "/");
                    data = cmriidd + "," + PCDownloadingDate;
                    sql = "Insert into port values(" + srno++ + ", '" + data + "')";
                    cmd = new OleDbCommand(sql, con);
                    cmd.ExecuteScalar();
                    data = "";
                    for (ir = 0; ir < newReceivedData11.Length; ir++)
                    {

                        string gg = newReceivedData11[ir].ToString("X");
                        if (gg.Length == 1)
                        {
                            gg = "0" + gg;
                        }
                        if (data == null)
                        {
                            data = data + gg;
                        }

                        if (data != null)
                        {
                            if (data.Length == 100 || data.Contains("532453") || (newReceivedData11[ir].ToString("X") == "53" && newReceivedData11[ir + 1].ToString("X") == "24" && newReceivedData11[ir + 2].ToString("X") == "53"))
                            {
                                if ((newReceivedData11[ir].ToString("X") == "53" && newReceivedData11[ir + 1].ToString("X") == "24" && newReceivedData11[ir + 2].ToString("X") == "53"))
                                {
                                    data = data + newReceivedData11[ir].ToString("X") + newReceivedData11[ir + 1].ToString("X") + newReceivedData11[ir + 2].ToString("X");
                                    ir = ir + 2;
                                }
                                else
                                {
                                    ir--;
                                    //  data = data + newReceivedData11[i].ToString("X");
                                }
                                if (progressBar1.Value >= 90)
                                    progressBar1.Value = 10;
                                progressBar1.Value = progressBar1.Value + 10;
                                sql = "Insert into port values(" + srno++ + ", '" + data + "')";
                                cmd = new OleDbCommand(sql, con);
                                cmd.ExecuteScalar();
                                data = "";
                            }
                            else
                            {
                                data = data + gg;
                            }
                        }
                        else
                        {
                            //data = data + gg;
                        }
                    }

                    if (ir == newReceivedData11.Length && data != "")
                    {
                        data = data + "532453";
                        sql = "Insert into port values(" + srno++ + ", '" + data + "')";
                        cmd = new OleDbCommand(sql, con);
                        cmd.ExecuteScalar();
                        data = "";
                    }
                    string query = "Select * from port";
                    OleDbDataAdapter da = new OleDbDataAdapter(query, con);
                    DataTable dtt = new DataTable();
                    da.Fill(dtt);
                    for (int i = 0; i < dtt.Rows.Count; i++)
                        File.AppendAllText(TextfileName, Convert.ToString(dtt.Rows[i][1]) + "\r\n");

                    if (progressBar1.Value >= 90)
                        progressBar1.Value = 10;
                    progressBar1.Value = progressBar1.Value + 10;
                    directAll();
                    serialPort1.Close();
                    string dt = "CMRI";

                }
                
                /********************************************************************************************/

                //   }
                con.Close();



                packetno = 0;
                serialno = 0;

            }
            catch (Exception o)
            {

                dbQuery = "DELETE * FROM PORT ";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                con.Close();

                serialno = 0;
            }
        }
        int cntt;
        private void button5_Click(object sender, EventArgs e)
        {
            // int cnt = 1;
            Int16 count = Convert.ToInt16(dataGridView1.Rows.Count);
            for (cntt = 0; cntt < count - 1; cntt++)
            {
                allstart();
            }
            MessageBox.Show("EXTRACTION COMPLETED");
            //string data = "";
            //byte[] file = new byte[1] { 0x24 };
            //if (!serialPort1.IsOpen)
            //    serialPort1.Open();
            //serialPort1.BaseStream.Flush();
            //serialPort1.DiscardInBuffer();
            //serialPort1.DiscardOutBuffer();
            //serialPort1.Write(file, 0, file.Length);
            //serialPort1.ReadTimeout = 8000;
            //while (true)
            //{
            //    try
            //    {

            //        int serialdata1 = serialPort1.ReadByte();
            //        string DataInHex = serialdata1.ToString("X");
            //        if (DataInHex.Length == 1)
            //            DataInHex = "0" + DataInHex;
            //        data = data + DataInHex;
            //        if (data.Contains("06") && data.Length == 2)
            //        {
            //            data = "";
            //            byte[] file1 = new byte[1] { 0x64 };
            //            if (!serialPort1.IsOpen)
            //                serialPort1.Open();
            //            serialPort1.BaseStream.Flush();
            //            serialPort1.DiscardInBuffer();
            //            serialPort1.DiscardOutBuffer();
            //            serialPort1.Write(file1, 0, file1.Length);
            //            while (true)
            //            {
            //                try
            //                {
            //                    serialPort1.ReadTimeout = 6000;
            //                    int serialdata12 = serialPort1.ReadByte();
            //                    string DataInHex1 = serialdata12.ToString("X");
            //                    if (DataInHex1.Length == 1)
            //                        DataInHex1 = "0" + DataInHex1;
            //                    data = data + DataInHex;
            //                    if (data.Contains("06") && data.Length == 2)
            //                    {
            //                        dwldall();
            //                        break;
            //                    }
            //                }
            //                catch (TimeoutException t)
            //                {
            //                    break;
            //                }
            //            }
            //            // shake();
            //            //  break;
            //        }
            //    }
            //    catch (TimeoutException t)
            //    {
            //        //success = false;
            //        MessageBox.Show("TRY AGAIN!!!!");
            //        break;
            //    }
            //    break;
            //}
        }

        private void button6_Click(object sender, EventArgs e)
        {
            con = new OleDbConnection(ConnectionString);
            //  c = new OleDbConnection();
            //  c.ConnectionString = BCSConnectionString;
            con.Open();
            DialogResult dialogresult = MessageBox.Show("Do you want to continue to Erase All Data", "Attention !!!", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation);
            if (dialogresult == DialogResult.Yes)
            {
                // c = new OleDbConnection();
                con = new OleDbConnection(ConnectionString);
                //  c = new OleDbConnection();
                //  c.ConnectionString = BCSConnectionString;
                con.Open();
                string dbQuery = "DELETE * FROM NamePlate_Details";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM CMRIID";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Instantaneousprofile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Instantaneousprofile1";///dayloadgraph
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM loadsurveygraph";///loadSurvaeygraph
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM LoadSuervay";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM LoadSuervay_Up";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM TransStatus";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM GeneralTbl";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Power_Tmp_Log";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Power_Tmp_Log_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Voltage_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Voltage_Temper_statusSort_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Current_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Current_Temper_statusSort_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Up_Voltage_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Up_Current_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Event_tamper";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Billing_Profile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Billing_Profile_Export";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Day_Load_Profile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM TODzones";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM TODzones_Up";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Active_calender";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_calender";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Active_Season";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_Season";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Active_Week";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_Week";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Active_TODzones";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_TODzones";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Programable_parameter";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM CMRIID";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM transction_tamper";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM nBilling_Profile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM NonRollOver_tamp";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM LoadSuervayMAXMIN";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM BiMode1Auto";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM BiMode2push";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM UniMode1Auto";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM UniMode2push";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                //cmd = new OleDbCommand(dbQuery, c);
                //cmd.ExecuteNonQuery();
                MessageBox.Show("Erasing Data Successfully...");
                cmd = new OleDbCommand(dbQuery, con);
                con.Close();

            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (serialPort1.IsOpen) serialPort1.Close();
            MessageBox.Show("Port Closed");
        }
        public static void WriteDefaultValues()
        {
            OpenFileDialog openFile = new OpenFileDialog();
            openFile.DefaultExt = "text";
            //    openFile.Filter = "";
            openFile.InitialDirectory = Application.StartupPath;
            openFile.ShowDialog();
            string FileName = openFile.FileName;
            using (BinaryWriter writer = new BinaryWriter(File.Open(FileName, FileMode.Create)))
            {
                writer.Write(1.250F);
                writer.Write(@"c:\Temp");
                writer.Write(10);
                writer.Write(true);
            }
        }
        string mtdata = "";
        public void directAll()
        {
            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            mtdata = "";
            String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            string datetimestamp = string.Format("{0:yyyy-MM-dd_hh-mm-ss-tt}.txt", DateTime.Now);


            excelpath = @"D:\" + datetimestamp + " OBSISCODE .xlsx";
            PCDownloadingDate = PCDownloadingDate.Replace("-", "/");

            con = new OleDbConnection(ConnectionString);
            string Qryy = "SELECT COUNT(*) FROM PORT";
            con.Open();
            cmd = new OleDbCommand(Qryy, con);
            Int32 TotalSerialN0 = (Int32)(cmd.ExecuteScalar());
            //  TotalSerialN0 = 550;
            string Indexz = "Select Count(*) from GeneralTbl";
            //c.Open();
            cmd = new OleDbCommand(Indexz, con);
            Indx = (Int32)cmd.ExecuteScalar();
            Indx = Indx + 1;
            if (Indx > 1)
            {
                string IndexValue11 = "Select [Index] from GeneralTbl order by Index desc";
                OleDbDataAdapter tempdaa = new OleDbDataAdapter(IndexValue11, con);
                DataTable tempdtt = new DataTable();
                tempdaa.Fill(tempdtt);
                string g1 = tempdtt.Rows[0][0].ToString();
                Indx = int.Parse(g1);
                Indx = Indx + 1;
            }
            string IndexValue = "INSERT INTO GeneralTbl ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
            string board = dlsm.MDIParent1.boardd;
            string sql = "UPDATE  GeneralTbl SET [RSDevice] =('" + board + "') WHERE [Index]=(" + Indx + ")";
            cmd = new OleDbCommand(sql, con);
            cmd.ExecuteScalar();


            IndexValue = "INSERT INTO TODzones ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
            IndexValue = "INSERT INTO Programable_parameter ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
            IndexValue = "INSERT INTO TransStatus ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
            sql = "UPDATE  CMRIID SET [BCSTIME] =('" + PCDownloadingDate + "') WHERE [Index]=(" + Indx + ")";
            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
            cmd = new OleDbCommand(sql, con);

            cmd.ExecuteScalar();
            for (int h = 2; h <= TotalSerialN0; h++)
            {


                string dbQuery = "select Port_data from PORT Where Serialno=" + h + " ";
                cmd = new OleDbCommand(dbQuery, con);
                string drq = cmd.ExecuteScalar().ToString();
                // for (int i = 0; i < dt.Rows.Count; i++)
                // {

                if (h == 1 && drq.Contains("532453"))
                {
                    //  h++;

                }
                if (h > 1)
                {
                    if (h == 186)
                    {

                    }
                    mtdata = mtdata + drq;
                    if (mtdata.Contains("532453"))
                    {

                        exctdatacmri(mtdata);
                        mtdata = "";
                    }
                    else
                    {
                        // h++;
                    }
                }

            }

            con.Close();
            serialPort1.Close();

        }
        UInt64 len;
        private void button7_Click(object sender, EventArgs e)
        {
            //  WriteDefaultValues();
            String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            OpenFileDialog openFile = new OpenFileDialog();
            openFile.DefaultExt = "text";
            openFile.Filter = "txt files (*.text)|*.text";
            openFile.Multiselect = true;
            openFile.InitialDirectory = Application.StartupPath;
            openFile.ShowDialog();
            string FileName1 = openFile.FileName;
            string[] FileName = openFile.SafeFileNames;

            con = new OleDbConnection(ConnectionString);
            con.Open();
            for (int y = 0; y < FileName.Length; y++)
            {
                DateTime t1 = DateTime.Now;
                string sql = "Delete from PORT";
                cmd = new OleDbCommand(sql, con);
                cmd.ExecuteScalar();

                int srno = 1;
                string pth = "C:\\AEWBCS\\Ordain_V1.1.10\\DLMSBCSTextfile\\" + FileName[y];
                string[] lines1 = File.ReadAllLines("" + FileName1 + "");
                string[] lines = File.ReadAllLines(pth);

                //  string[] lines = File.ReadAllLines("" + FileName + "");
                bool oldmeter = false, foundheader = false;

                //DataTable table = new DataTable("Port_Data");
                //table.Columns.Add("Serial Number");
                //table.Columns.Add("Data");
                //DataRow workRow = table.NewRow();
                //table.Rows.Add(workRow); 


                foreach (string line in lines)
                {


                    //workRow["Serial Number"] = srno;
                    //workRow["Data"] = line;
                    //   srno++;
                    //workRow = table.NewRow();
                    //table.Rows.Add(workRow);
                    sql = "Insert into PORT values(" + srno + ", '" + line + "')";
                    cmd = new OleDbCommand(sql, con);
                    cmd.ExecuteScalar();
                    srno++;



                }
                con = new OleDbConnection(ConnectionString);
                string Qryy = "SELECT COUNT(*) FROM PORT";
                con.Open();
                cmd = new OleDbCommand(Qryy, con);
                Int32 TotalSerialN0 = (Int32)(cmd.ExecuteScalar());
                //  TotalSerialN0 = 550;
                string Indexz = "Select Count(*) from GeneralTbl";
                //c.Open();
                cmd = new OleDbCommand(Indexz, con);
                Indx = (Int32)cmd.ExecuteScalar();
                Indx = Indx + 1;
                if (Indx > 1)
                {
                    string IndexValue11 = "Select [Index] from GeneralTbl order by Index desc";
                    OleDbDataAdapter tempdaa = new OleDbDataAdapter(IndexValue11, con);
                    DataTable tempdtt = new DataTable();
                    tempdaa.Fill(tempdtt);
                    string g1 = tempdtt.Rows[0][0].ToString();
                    Indx = int.Parse(g1);
                    Indx = Indx + 1;
                }
                string IndexValue = "INSERT INTO GeneralTbl ([Index]) VALUES(" + Indx + ")";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteScalar();
                //IndexValue = "INSERT INTO InstantaneousQty ([Index]) VALUES(" + Indx + ")";
                //cmd = new OleDbCommand(IndexValue, con);
                //cmd.ExecuteScalar();
                //  con.Close();
                IndexValue = "INSERT INTO Instantaneousprofile ([Index]) VALUES(" + Indx + ")";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteScalar();
                IndexValue = "INSERT INTO TODzones ([Index]) VALUES(" + Indx + ")";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteScalar();
                IndexValue = "INSERT INTO Programable_parameter ([Index]) VALUES(" + Indx + ")";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteScalar();
                IndexValue = "INSERT INTO TransStatus ([Index]) VALUES(" + Indx + ")";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteScalar();
                sql = "Delete from CMRIID where [Index] = " + Indx + "";
                cmd = new OleDbCommand(sql, con);
                cmd.ExecuteScalar();
                IndexValue = "INSERT INTO CMRIID ([Index]) VALUES(" + Indx + ")";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteScalar();
                int yy = 1;
                string dbQuery1 = "select Port_data from PORT Where Serialno=" + yy + " ";
                cmd = new OleDbCommand(dbQuery1, con);
                string drq1 = cmd.ExecuteScalar().ToString();
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };

                hh = drq1.Split(',');
                sql = "UPDATE  CMRIID SET [Cmriid] =('" + hh[0] + "') WHERE [Index]=(" + Indx + ")";
                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                cmd = new OleDbCommand(sql, con);

                cmd.ExecuteScalar();
                sql = "UPDATE  CMRIID SET [CMRIRTC] =('" + hh[1] + "') WHERE [Index]=(" + Indx + ")";
                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                cmd = new OleDbCommand(sql, con);

                cmd.ExecuteScalar();
                sql = "UPDATE  CMRIID SET [BCSTIME] =('" + PCDownloadingDate + "') WHERE [Index]=(" + Indx + ")";
                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                cmd = new OleDbCommand(sql, con);

                cmd.ExecuteScalar();
                for (int h = 2; h < TotalSerialN0; h++)
                {

                    //    if (h == 146)
                    //    {
                    //        //                    h = 110;

                    //    }
                    string dbQuery = "select Port_data from PORT Where Serialno=" + h + " ";
                    cmd = new OleDbCommand(dbQuery, con);
                    string drq = cmd.ExecuteScalar().ToString();
                    //  for (int h = 2; h < table.Rows.Count; h++)
                    //  {

                    if (h == 1 && drq.Contains("532453"))
                    {
                        //  h++;

                    }
                    if (h > 1)
                    {
                        // mtdata = mtdata + table.Rows[h][1].ToString();
                        mtdata = mtdata + drq.ToString();
                        if (mtdata.Contains("532453"))
                        {
                            exctdatacmri(mtdata);
                            mtdata = "";
                        }
                        else
                        {
                            // h++;
                        }
                    }
                }
                //  }
            }
            MessageBox.Show("EXTRACTION COMPLETED");
            con.Close();
            serialPort1.Close();
            //  workbook.SaveAs(excelpath, ConflictResolution: Excel.XlSaveConflictResolution.xlLocalSessionChanges);
            //workbook = appExl.Workbooks.Open(excelpath, Missing.Value, Missing.Value,
            //   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value,
            //   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value);
            //appExl.Visible = true;
            //appExl.UserControl = true;
        }
        bool again;
        string obsiatt = "";
        string[] obsisarrayup = new string[0];
        string vl = "";
        Int32 hisss = 0;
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
        string[] loadscl = new string[0];
        string[] loadpoint = new string[0];
        string[] Buffer81 = new string[0];
        string obsiscode;
        string obsiscodedatafilename;
        DataTable inst = new DataTable();
        string clidvl = "";
        string srlno = "";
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
        Int32 Indx;
        bool datast;
        bool exportdata;
        public void exctdatacmri(string obsisdata)

        {
            try
            {
                atbyte = byte.Parse(obsisdata.Substring(16, 2), NumberStyles.HexNumber);
                Int32 cll = Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber);

                clid = cll.ToString();
                logicalnm = "";

                obb = "";
                if (atbyte == 1)
                {
                    int obslen = 4;
                    string dtypeobsis = obsisdata.Substring(0, 2);
                    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                    for (int h = 1; h <= 6; h++)
                    {
                        string vll = (obsisdata.Substring(obslen, 2));
                        if (vll == "00")
                        {
                            // vl = "0";
                        }
                        obb = obb + vll;
                        logicalnm = logicalnm + vll + ".";
                        obslen = obslen + 2;
                    }
                    //string hh = logicalnm.Replace(".", "");
                    //string obb = logicalnm.Remove(0, logicalnm.Length);
                    ObisCode(obb);
                    DataFieldName = data;
                    valueobsis = DataFieldName;
                    obsiscodedatafilename = DataFieldName;
                    // rw++;
                    // col++;
                    // NwSheet.Cells[rw, col] = "Logical_Name";
                    // NwSheet.Cells[rw, col + 1] = DataFieldName;
                }
                if (atbyte == 2)
                {

                    if (clid == "7")
                    {
                        obslen = 4;
                        for (int h = 1; h <= 6; h++)
                        {
                            string vl = (obsisdata.Substring(obslen, 2));
                            if (vl == "00")
                            {
                                // vl = "0";
                            }
                            obb = obb + vl;
                            logicalnm = logicalnm + vl + ".";
                            obslen = obslen + 2;
                        }
                        //     col = 1;
                        //    rw++;
                        //   rw++;
                        // NwSheet.Cells[rw, col] = "OBSIS_CODE ";

                        //string hh = logicalnm.Replace(".", "");
                        //string obb = logicalnm.Remove(0, logicalnm.Length);
                        ObisCode(obb);
                        obsiscodedatafilename = data;
                        if (obsiscodedatafilename == "BILLING PROFILE")
                        {

                        }
                        //   NwSheet.Cells[rw, col] = obb + "(" + obsiscodedatafilename + ")";
                        obsisdata = obsisdata.Remove(0, 22);
                        Buffer1 = new string[0];
                        if (obsiscodedatafilename == "Instantaneous profile" || obsiscodedatafilename == "Day load PROFILE" || obsiscodedatafilename == "LOAD PROFILE" || obsiscodedatafilename == "MD BILLING PROFILE" || obsiscodedatafilename == "BILLING PROFILE Import" || obsiscodedatafilename == "BILLING PROFILE Export" || obsiscodedatafilename == "TAMPER PROFILE" || obsiscodedatafilename == "NONROLLOVER TAMPER LOG" || obsiscodedatafilename == "OTHER TAMPER LOG" || obsiscodedatafilename == "EVENT TAMPER LOG" || obsiscodedatafilename == "TRANSACTION TAMPER LOG" || obsiscodedatafilename == "POWER TAMPER LOG" || obsiscodedatafilename == "CURRENT TAMPER LOG" || obsiscodedatafilename == "VOLTAGE TAMPER LOG" || obsiscodedatafilename == "NONROLLOVER TAMP EVENT" || obsiscodedatafilename == "OTHER TAMPER EVENT" || obsiscodedatafilename == "TRANSACTION TAMP EVENT" || obsiscodedatafilename == "POWER TAMPER EVENT" || obsiscodedatafilename == "CURRENT TAMP EVENT" || obsiscodedatafilename == "VOLTAGE TAMP PROFILE")
                        {

                            obslen = 4;

                            Int32 oblnn = 0;
                            string obhis = "";
                            Int32 totalevent = 0;
                            //   if(obsiscodedatafilename!="")
                            //   {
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
                            hisss = oblnn;
                            for (int ll = 0; ll < oblnn;)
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
                                        if (obsisdata.Length > 0 && obsisdata != "532453")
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
                        if (obsiscodedatafilename == "Instantaneous scaler profile" || obsiscodedatafilename == "Day load PROFILE SCALER" || obsiscodedatafilename == "LOAD SURVEY SCALER" || obsiscodedatafilename == "MD BILLING SCALER" || obsiscodedatafilename == "BILLING SCALER Import" || obsiscodedatafilename == "BILLING SCALER Export" || obsiscodedatafilename == "TAMPER SCALER")
                        {

                            if (obsisdata.Length > 8)
                            {
                                obslen = 12;

                                //   FieldData = obsisdata.Substring(obslen, 8);
                                int lenn = 0;
                                Int32 oblnn = (Int32.Parse(obsisdata.Substring(6, 2), NumberStyles.HexNumber));
                                obsisdata = obsisdata.Remove(0, 8);
                                //ConvertForAllData(data);
                                for (int ll = 0; ll < oblnn;)
                                {
                                    FieldData = obsisdata.Substring(4, 8);
                                    Point(fltData);
                                    dataAscii = fltData;
                                    valueobsis = dataAscii;
                                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                    Buffer7[Buffer7.Length - 1] = dataAscii;
                                    if (obsiscodedatafilename == "LOAD SURVEY SCALER")
                                    {
                                        Array.Resize(ref loadpoint, loadpoint.Length + 1);
                                        loadpoint[loadpoint.Length - 1] = dataAscii;
                                    }
                                    obsisdata = obsisdata.Remove(lenn, obslen);
                                    ll = ll + 1;
                                }
                            }
                        }


                    }
                    else
                    {
                        obslen = 4;
                        for (int h = 1; h <= 6; h++)
                        {
                            string vll = (obsisdata.Substring(obslen, 2));
                            if (vll == "00")
                            {
                                // vl = "0";
                            }
                            obb = obb + vll;
                            logicalnm = logicalnm + vll + ".";
                            obslen = obslen + 2;
                        }
                        //  col = 1;
                        //  rw++;
                        //  rw++;
                        // NwSheet.Cells[rw, col] = "OBSIS_CODE ";
                        //  NwSheet.Cells[rw, col] = obb;
                        //string hh = logicalnm.Replace(".", "");
                        //string obb = logicalnm.Remove(0, logicalnm.Length);
                        ObisCode(obb);
                        obsiscodedatafilename = data;
                        obsisdata = obsisdata.Remove(0, 22);
                        obslen = 4;
                        if (obsiscodedatafilename != "")
                        {
                            dtypeobsis = obsisdata.Substring(0, 2);
                            DataType(dtypeobsis);

                            dtatype(obsisdata, obsiscode);
                            if (clid == "20")
                            {
                                data = "Calender";
                                // ConvertForAllData(data);
                                ConvertForAllDatatype(data);
                                data = "";
                                valueobsis = dataAscii;
                                dataAscii = dataAscii.Replace("\0", "");
                            }
                            else if (clid != "20" && obsiscodedatafilename != "")
                            {
                                //  ConvertForAllData(data);
                                ConvertForAllDatatype(data);
                                data = "";
                                valueobsis = dataAscii;
                            }
                        }
                        //  rw++;
                        //  //  col++;
                        //  NwSheet.Cells[rw, col] = "Value";
                        //  NwSheet.Cells[rw, col + 1] = dataAscii; MeterSerialNo
                        if (clid == "1" && obsiscodedatafilename != "")
                        {
                            if (obsiscodedatafilename == "Energy Type")
                            {
                                if (dataAscii == "0")
                                {
                                    dataAscii = "LAL";
                                }
                                else if (dataAscii == "1")
                                {
                                    dataAscii = "LAU";
                                }

                            }
                            if (obsiscodedatafilename == "Metering Mode")
                            {
                                if (dataAscii == "0")
                                {
                                    dataAscii = "Import";
                                }
                                else if (dataAscii == "1")
                                {
                                    dataAscii = "Export";
                                }

                            }
                            if (obsiscodedatafilename == "Billing Type")
                            {
                                if (dataAscii == "0")
                                {
                                    dataAscii = "Every Month";
                                }
                                else if (dataAscii == "1")
                                {
                                    dataAscii = "Odd Month";
                                }
                                else if (dataAscii == "2")
                                {
                                    dataAscii = "Even Month";
                                }
                            }
                            if (obsiscodedatafilename == "SERIAL NO")
                            {
                                srlno = dataAscii;
                                dataAscii = dataAscii.Replace("\0", "");
                            }
                            if (obsiscodedatafilename == "MeterSerialNo")
                            {
                                srlno = dataAscii;
                                dataAscii = dataAscii.Replace("\0", "");
                            }
                            if (obsiscodedatafilename == "Demand Period" || obsiscodedatafilename == "Profile Period")
                            {


                                dataAscii = ((Convert.ToInt32(dataAscii)) / 60).ToString();
                            }
                            try
                            {
                                string query = "UPDATE GeneralTbl SET [" + obsiscodedatafilename + "]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                            }
                            catch (Exception o)
                            {
                                File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                            }
                            if (obsiscodedatafilename == "Demand Period")
                            {
                                // string dm = ((Convert.ToInt32(dataAscii)) / 60).ToString();
                                string query = "UPDATE Programable_parameter SET [Demand Period]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                                //  srlno = dataAscii;
                            }
                            if (obsiscodedatafilename == "Profile Period")
                            {
                                //  string pd = ((Convert.ToInt32(dataAscii)) / 60).ToString();
                                string query = "UPDATE Programable_parameter SET [Profile Period]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                                //  srlno = dataAscii;
                            }
                            string RTCstatus = "";
                            string NVMstatus = "";
                            string pbat = "";
                            if (obsiscodedatafilename == "Phase Sequence")
                            {
                                string SupportedParaInBin = Convert.ToString(Convert.ToInt32(dataAscii), 2);
                                if (SupportedParaInBin == "0" || SupportedParaInBin == "00")
                                {
                                    SupportedParaInBin = "OK";
                                }
                                else
                                {
                                    SupportedParaInBin = "NOTOK";
                                }
                                string col4 = "Reversephase";
                                string query = "UPDATE TransStatus SET [" + col4 + "]=('" + SupportedParaInBin + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                            }
                            if (obsiscodedatafilename == "selfDiagnostic")
                            {
                                string nic = "";
                                string RTCbat = "";
                                string SupportedParaInBin = Convert.ToString(Convert.ToInt32(dataAscii), 2);
                                while (SupportedParaInBin.Length < 8)
                                    SupportedParaInBin = "0" + SupportedParaInBin;
                                if (SupportedParaInBin.Substring(7, 1) == "1")
                                    RTCbat = "OK";
                                else
                                    RTCbat = "NOTOK";
                                if (SupportedParaInBin.Substring(6, 1) == "1")
                                    RTCstatus = "OK";
                                else
                                    RTCstatus = "NOTOK";

                                if (SupportedParaInBin.Substring(5, 1) == "1")
                                    NVMstatus = "OK";
                                else
                                    NVMstatus = "NOTOK";
                                if (SupportedParaInBin.Substring(4, 1) == "1")
                                    pbat = "OK";
                                else
                                    pbat = "NOTOK";
                                if (SupportedParaInBin.Substring(0, 1) == "1")
                                    nic = "OK";
                                else
                                    nic = "NOTOK";
                                string col1 = "EpromStatus";
                                string col2 = "RtcStatus";
                                string col3 = "BatteryStatus";
                                string col4 = "Volatgephase";
                                string col5 = "Reversephase";
                                string query = "UPDATE TransStatus SET [" + col1 + "]=('" + NVMstatus + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                                query = "UPDATE TransStatus SET [" + col2 + "]=('" + RTCstatus + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                                query = "UPDATE TransStatus SET [" + col3 + "]=('" + pbat + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                                query = "UPDATE TransStatus SET [" + col4 + "]=('" + nic + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                                query = "UPDATE TransStatus SET [" + col5 + "]=('" + RTCbat + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                            }
                        }
                        else if (clid == "3")
                        {
                            clidvl = dataAscii;
                        }
                        else if (clid == "8" && obsiscodedatafilename != "")
                        {
                            string rtcc = "";
                            if (obsiscodedatafilename == "Real Time Clock (Date and Time)")
                            {
                                rtcc = dataAscii;
                                string date = rtcc.Substring(0, 10);
                                string col1 = "Date";
                                string query = "UPDATE GeneralTbl SET [" + col1 + "]=('" + date + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                                query = "UPDATE GeneralTbl SET [" + obsiscodedatafilename + "]=('" + rtcc + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();
                                query = "UPDATE Programable_parameter SET [Programbledate]=('" + rtcc + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();


                            }
                        }
                        //else if (clid == "20")
                        //{
                        //    string rtcc = "";
                        //    string IndexValue = "Select Max(Temp_Index) from Active_calender";
                        //    //   string IndexValue = "Select [Temp_Index] from Active_calender";
                        //    OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                        //    DataTable tempdtt1 = new DataTable();
                        //    tempdaa1.Fill(tempdtt1);
                        //    Int32 BillIndex;
                        //    //   string val = tempdtt1.Rows[0][0].ToString();
                        //    if (tempdtt1.Rows[0][0].ToString() != "")
                        //    {
                        //        int[] localIndexArray = new int[tempdtt1.Rows.Count];
                        //        for (int b = 0; b < tempdtt1.Rows.Count; b++)
                        //            localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                        //        BillIndex = 1;
                        //        if (localIndexArray.Length > 0)
                        //        {
                        //            Array.Sort(localIndexArray);
                        //            BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                        //        }
                        //    }
                        //    else
                        //    {
                        //        BillIndex = 1;
                        //    }
                        //    IndexValue = "INSERT INTO Active_calender ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                        //    cmd = new OleDbCommand(IndexValue, con);
                        //    cmd.ExecuteScalar();

                        //    rtcc = dataAscii;
                        //    string query = "UPDATE Active_calender SET [Calender]=('" + rtcc + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                        //    cmd = new OleDbCommand(query, con);
                        //    cmd.ExecuteScalar();
                        //    //   }
                        //}
                    }

                }
                dataAscii = "";
                //  vl = "";
                if (atbyte == 3)
                {
                    if (clid == "3")
                    {
                        int obslen = 4;
                        FieldData = obsisdata.Substring(obslen, 8);
                        if (obsiscodedatafilename != "" && FieldData != "")
                        {

                            Point(fltData);
                            dataAscii = fltData;
                            valueobsis = dataAscii;
                            //  rw++;
                            //  col++;
                            //   NwSheet.Cells[rw, col] = "Scaler_Unit";
                            //   NwSheet.Cells[rw, col + 1] = dataAscii;
                            vl = pointt(dataAscii, clidvl);
                        }

                        if (obsiscodedatafilename != "")
                        {

                            string query = "UPDATE InstantaneousQty SET [" + obsiscodedatafilename + "]=('" + vl + "') WHERE [Index]=(" + Indx + ")";
                            cmd = new OleDbCommand(query, con);
                            cmd.ExecuteScalar();
                        }
                        data = "";
                        data = "";
                    }
                    //if (clid == "20")
                    //{
                    //    string IndexValue = "Select Max(Temp_Index) from Active_Season";

                    //    OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                    //    DataTable tempdtt1 = new DataTable();
                    //    tempdaa1.Fill(tempdtt1);
                    //    int BillIndex;
                    //    if (tempdtt1.Rows[0][0].ToString() != "")
                    //    {
                    //        int[] localIndexArray = new int[tempdtt1.Rows.Count];
                    //        for (int b = 0; b < tempdtt1.Rows.Count; b++)
                    //            localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                    //        BillIndex = 1;
                    //        if (localIndexArray.Length > 0)
                    //        {
                    //            Array.Sort(localIndexArray);
                    //            BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                    //        }
                    //    }
                    //    else
                    //    {
                    //        BillIndex = 1;
                    //    }
                    //    IndexValue = "INSERT INTO Active_Season ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                    //    cmd = new OleDbCommand(IndexValue, con);
                    //    cmd.ExecuteScalar();

                    //    Int32 stweek = 0;
                    //    Int32 lsweek = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));

                    //    obsisdata = obsisdata.Remove(0, 8);
                    //    //////
                    //    while (stweek < lsweek)
                    //    {
                    //        int lennn = 0;
                    //        dtypeobsis = obsisdata.Substring(0, 2);
                    //        obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));

                    //        lennn = obslen;
                    //        DataType(dtypeobsis);

                    //        dtatype(obsisdata, obsiscode);
                    //        obsisdata = obsisdata.Remove(0, 4);
                    //        if (clid == "20")
                    //        {
                    //            data = "Calender";
                    //        }
                    //        ConvertForAllData(data);
                    //        data = "";
                    //        valueobsis = dataAscii;
                    //        dataAscii = dataAscii.Replace("\0", "");
                    //        string query = "UPDATE Active_Season SET [Calender]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //        cmd = new OleDbCommand(query, con);
                    //        cmd.ExecuteScalar();
                    //        dataAscii = "";
                    //        obsisdata = obsisdata.Remove(0, lennn * 2);
                    //        ///rtc//
                    //        dtypeobsis = obsisdata.Substring(0, 2);
                    //        obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                    //        lennn = obslen;
                    //        DataType(dtypeobsis);

                    //        dtatype(obsisdata, obsiscode);
                    //        obsisdata = obsisdata.Remove(0, 4);
                    //        if (clid == "20")
                    //        {
                    //            data = "Real Time Clock (Date and Time)";
                    //        }
                    //        ConvertForAllData(data);
                    //        data = "";
                    //        valueobsis = dataAscii;
                    //        dataAscii = dataAscii.Replace("\0", "");
                    //        query = "UPDATE Active_Season SET [Active_time]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //        cmd = new OleDbCommand(query, con);
                    //        cmd.ExecuteScalar();
                    //        dataAscii = "";
                    //        obsisdata = obsisdata.Remove(0, lennn * 2);
                    //        ///week//
                    //        dtypeobsis = obsisdata.Substring(0, 2);
                    //        obslen = Convert.ToInt16(obsisdata.Substring(2, 2));
                    //        lennn = obslen;
                    //        DataType(dtypeobsis);

                    //        dtatype(obsisdata, obsiscode);
                    //        obsisdata = obsisdata.Remove(0, 4);
                    //        if (clid == "20")
                    //        {
                    //            data = "Week";
                    //        }
                    //        ConvertForAllData(data);
                    //        data = "";
                    //        valueobsis = dataAscii;
                    //        dataAscii = dataAscii.Replace("\0", "");
                    //        query = "UPDATE Active_Season SET [week]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //        cmd = new OleDbCommand(query, con);
                    //        cmd.ExecuteScalar();
                    //        dataAscii = "";
                    //        obsisdata = obsisdata.Remove(0, lennn * 2);
                    //        if (obsisdata.Length > 4)
                    //        {
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //            BillIndex++;
                    //            IndexValue = "INSERT INTO Active_Season ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                    //            cmd = new OleDbCommand(IndexValue, con);
                    //            cmd.ExecuteScalar();
                    //        }
                    //        stweek++;
                    //    }
                    //}
                    if (clid == "7")
                    {
                        obslen = 4;
                        for (int h = 1; h <= 6; h++)
                        {
                            string vll = (obsisdata.Substring(obslen, 2));
                            if (vll == "00")
                            {
                                // vl = "0";
                            }
                            obb = obb + vll;
                            logicalnm = logicalnm + vll + ".";
                            obslen = obslen + 2;
                        }
                        //   col = 1;
                        //   rw++;
                        //   rw++;

                        ObisCode(obb);
                        obsiscodedatafilename = data;
                        //   NwSheet.Cells[rw, col] = obb + "(" + obsiscodedatafilename + ")";
                        obsisdata = obsisdata.Remove(0, 22);
                        Int32 noofobsis = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                        int bufflen = 0;
                        for (int t = 12; t < obsisdata.Length;)
                        {
                            string obclid = obsisdata.Substring(t, 2);

                            string obdata = obsisdata.Substring(t + 6, 2) + "." + obsisdata.Substring(t + 8, 2) + "." + obsisdata.Substring(t + 10, 2) + "." + obsisdata.Substring(t + 12, 2) + "." + obsisdata.Substring(t + 14, 2) + "." + obsisdata.Substring(t + 16, 2);
                            string obdata1 = obsisdata.Substring(t + 6, 2) + obsisdata.Substring(t + 8, 2) + obsisdata.Substring(t + 10, 2) + obsisdata.Substring(t + 12, 2) + obsisdata.Substring(t + 14, 2) + obsisdata.Substring(t + 16, 2);
                            if (obdata.Length == 17 && obsisdata.Substring(t + 18, 2) == "0F")
                            {
                                obsiatt = obsisdata.Substring(t + 20, 2);
                                Array.Resize(ref obsisarray, obsisarray.Length + 1);
                                obsisarray[obsisarray.Length - 1] = obclid + obsiatt + obdata;
                                ObisCode(obdata1);
                                DataFieldName = data;
                                valueobsis = DataFieldName;
                                Array.Resize(ref Buffer8, Buffer8.Length + 1);
                                Buffer8[Buffer8.Length - 1] = DataFieldName;
                                if (obsiscodedatafilename == "Instantaneous scaler profile" || obsiscodedatafilename == "Day load PROFILE SCALER" || obsiscodedatafilename == "LOAD SURVEY SCALER" || obsiscodedatafilename == "MD BILLING SCALER" || obsiscodedatafilename == "BILLING SCALER Import" || obsiscodedatafilename == "BILLING SCALER Export" || obsiscodedatafilename == "TAMPER SCALER")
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
                        if (obsiscodedatafilename == "VOLTAGE TAMP PROFILE")
                        {

                        }
                        if (obsiscodedatafilename == "VOLTAGE TAMPER LOG")
                        {

                        }
                        if (obsiscodedatafilename == "LOAD SURVEY SCALER")
                        {
                            loadscl = new string[obsisarray.Length];
                            Array.Copy(obsisarray, loadscl, obsisarray.Length);
                        }
                        if (obsiscodedatafilename == "Instantaneous profile" || obsiscodedatafilename == "Day load PROFILE" || obsiscodedatafilename == "LOAD PROFILE" || obsiscodedatafilename == "MD BILLING PROFILE" || obsiscodedatafilename == "BILLING PROFILE Import" || obsiscodedatafilename == "BILLING PROFILE Export" || obsiscodedatafilename == "TAMPER PROFILE" || obsiscodedatafilename == "NONROLLOVER TAMPER LOG" || obsiscodedatafilename == "OTHER TAMPER LOG" || obsiscodedatafilename == "EVENT TAMPER LOG" || obsiscodedatafilename == "TRANSACTION TAMPER LOG" || obsiscodedatafilename == "POWER TAMPER LOG" || obsiscodedatafilename == "CURRENT TAMPER LOG" || obsiscodedatafilename == "VOLTAGE TAMPER LOG" || obsiscodedatafilename == "NONROLLOVER TAMP EVENT" || obsiscodedatafilename == "OTHER TAMPER EVENT" || obsiscodedatafilename == "TRANSACTION TAMP EVENT" || obsiscodedatafilename == "POWER TAMPER EVENT" || obsiscodedatafilename == "CURRENT TAMP EVENT" || obsiscodedatafilename == "VOLTAGE TAMP PROFILE")
                        {

                            if (Buffer1.Length >= 1)
                            {
                                int buf8 = 0;
                                if (obsiscodedatafilename == "LOAD PROFILE")
                                {
                                    Buffer81 = new string[Buffer8.Length];
                                    Array.Copy(Buffer8, Buffer81, Buffer8.Length);
                                }
                                for (bufflen = 0; bufflen < Buffer1.Length; bufflen++)
                                {

                                    FieldData = Buffer1[bufflen];
                                    DataFieldName = Buffer8[buf8];
                                    //   ConvertForAllData(DataFieldName);
                                    ConvertForAllDatatype(DataFieldName);
                                    Array.Resize(ref Buffer7, Buffer7.Length + 1);
                                    Buffer7[Buffer7.Length - 1] = dataAscii;
                                    if (buf8 == Buffer8.Length - 1)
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


                        int hisch = 0;
                        int add = 0;

                        Int32 indd;
                        if (obsiscodedatafilename == "Instantaneous profile")
                        {
                            for (int i = 0; i < obsisarray.Length; i++)
                            {
                                Array.Resize(ref instprofile, instprofile.Length + 1);
                                instprofile[instprofile.Length - 1] = obsisarray[i] + "_" + Buffer7[i];
                            }

                        }
                        if (obsiscodedatafilename == "Instantaneous scaler profile")
                        {
                            obsisarrayup = new string[0];
                            for (int i = 0; i < obsisarray.Length; i++)
                            {
                                Array.Resize(ref instprofilesclr, instprofilesclr.Length + 1);
                                instprofilesclr[instprofilesclr.Length - 1] = obsisarray[i] + "_" + Buffer7[i];
                                Array.Resize(ref obsisarrayup, obsisarrayup.Length + 1);
                                obsisarrayup[obsisarrayup.Length - 1] = obsisarray[i].Remove(0, 4);
                            }

                        }
                        string[] instt = new string[0];
                        vl = "";
                        string pfsign = "";
                        if (instprofilesclr.Length != 0 && instprofile.Length != 0)
                        {
                            //File.AppendAllText(TextfileName, "\r\n");

                            //File.AppendAllText(TextfileName, "CMRI" + "\r\n");
                            //File.AppendAllText(TextfileName, ("Cmriid" + "#" + "DIRECT-METER"));
                            //File.AppendAllText(TextfileName, ",");
                            //File.AppendAllText(TextfileName, ("CMRIRTC" + "#" + "DIRECT-METER"));
                            //File.AppendAllText(TextfileName, ",");
                            //File.AppendAllText(TextfileName, ("BCSTIME" + "#" + "DIRECT-METER"));
                            //File.AppendAllText(TextfileName, ",");
                            //File.AppendAllText(TextfileName, ("DUMPTIME" + "#" + "DIRECT-METER" + "\r\n"));
                            //File.AppendAllText(TextfileName, "CMRI End" + "\r\n");
                            //File.AppendAllText(TextfileName, "Instant" + "\r\n");
                            string IndexValue = "Select Max(Index) from Instantaneousprofile";
                            // string IndexValue = "Select [LS_Index] from LoadSuervay";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }
                            IndexValue = "INSERT INTO Instantaneousprofile ([Index]) VALUES(" + Indx + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            for (int t = 0; t < instprofile.Length; t++)
                            {
                                try
                                {

                                    //if (t != 0)
                                    //{
                                    //    File.AppendAllText(TextfileName, ",");
                                    //}
                                    instt = instprofile[t].Split('_');
                                    if (obsisarray.Length == Buffer7.Length)
                                    {
                                        if (obsiscodedatafilename != "")
                                        {
                                            string obsis = instt[0].Replace('.', ' ');
                                            obsis = obsis.Remove(0, 2);
                                            obsiatt = obsis.Substring(0, 2);
                                            obsis = obsis.Remove(0, 2);

                                            obsis = obsis.Substring(0, 2) + obsis.Substring(3, 2) + obsis.Substring(6, 2) + obsis.Substring(9, 2) + obsis.Substring(12, 2) + obsis.Substring(15, 2);
                                            ObisCode(obsis);
                                            DataFieldName = data;
                                            string chinst = instt[0].Remove(0, 4);

                                            indd = Array.IndexOf(obsisarrayup, chinst);
                                            if (instt[1].Contains("Lead"))
                                            {
                                                vl = instt[1].Replace("Lead", "");
                                                vl = vl.Replace("-", "");
                                                pfsign = "Lead";
                                            }
                                            else if (instt[1].Contains("Lag"))
                                            {
                                                vl = instt[1].Replace("Lag", "");
                                                pfsign = "Lag";
                                            }
                                            else if (instt[1].Contains("Unity"))
                                            {
                                                vl = instt[1].Replace("Unity", "");
                                                pfsign = "Unity";
                                            }

                                            else
                                            {
                                                vl = instt[1];
                                            }

                                            if (indd != -1)
                                            {
                                                if (data != "Rising Demand kW Time(I)" && data != "Rising Demand kW Time(E)" && data != "Rising Demand kva Time(I)" && data != "Rising Demand kva Time(E)")
                                                {
                                                    vl = pointt(Buffer7[indd], vl);
                                                }
                                            }
                                        }



                                        if (data == "Signed Power Factor" || data == "System Power Factor(R-phase)" || data == "System Power Factor(Y-phase)" || data == "System Power Factor(B-phase)" || data == "INSTANT 3-PHASE PF")
                                        {
                                            if (pfsign == "Lead")
                                            {
                                                if (vl == "0" || vl == "0.00" || vl == "0.0")
                                                {
                                                    vl = "0";
                                                }
                                                else if (vl == "1.00" || vl == "1" || vl == "1.000" || vl == "1.0")
                                                {
                                                    vl = vl + "";
                                                }
                                                else
                                                {

                                                    vl = "-" + vl;
                                                }

                                            }
                                            if (pfsign == "Lag")
                                            {
                                                if (vl == "0" || vl == "0.00" || vl == "0.0")
                                                {
                                                    vl = "0";
                                                }
                                                else if (vl == "1.00" || vl == "1" || vl == "1.000" || vl == "1.0")
                                                {
                                                    vl = vl + "";
                                                }
                                                else
                                                {

                                                    vl = vl;
                                                }

                                            }
                                            if (pfsign == "Unity")
                                            {

                                                if (vl == "0" || vl == "0.00" || vl == "0.0")
                                                {
                                                    vl = "0";
                                                }
                                                else if (vl == "1.00" || vl == "1" || vl == "1.000" || vl == "1.0")
                                                {

                                                    vl = vl;
                                                }

                                                vl = vl;
                                            }

                                        }

                                        if (DataFieldName != "")
                                        {
                                            if (data == "Cumulative Power Failure Duration")
                                            {
                                                Int64 totalseconds = Convert.ToInt64(vl);
                                                TimeSpan tt = TimeSpan.FromSeconds(totalseconds);


                                                string nosupply = tt.Days.ToString() + "d" + " " + (tt.Hours.ToString()) + "h" + " " + (tt.Minutes.ToString()) + "m" + " " + (tt.Seconds.ToString()) + "s";

                                                //   vl = (tt.Hours.ToString()) + ":" + (tt.Minutes.ToString());
                                                string dayss = tt.Days.ToString() + " " + "Days";
                                                string query1y = "UPDATE GeneralTbl SET [PowerOFF]=('" + dayss + "') WHERE [Index]=(" + Indx + ")";
                                                cmd = new OleDbCommand(query1y, con);
                                                cmd.ExecuteScalar();
                                                query1y = "UPDATE GeneralTbl SET [nosupply]=('" + nosupply + "') WHERE [Index]=(" + Indx + ")";
                                                cmd = new OleDbCommand(query1y, con);
                                                cmd.ExecuteScalar();
                                            }
                                            if (DataFieldName == "Load Limit Function Status" && vl == "1")
                                            {
                                                vl = "Connected";
                                            }
                                            if (DataFieldName == "Load Limit Function Status" && vl == "0")
                                            {
                                                vl = "Disconnected";
                                            }
                                            if (DataFieldName == "Load Limit Value (kW)")
                                            {

                                                float ByteValueInDec = Int64.Parse(vl);
                                                float ValueToUpdate1 = ByteValueInDec / 1000;
                                                vl = ValueToUpdate1.ToString();
                                                //vl = "Disconnected";
                                            }
                                            if (DataFieldName == "Rising Demand kW Time(I)" || DataFieldName == "Rising Demand kW Time(E)" || DataFieldName == "Rising Demand kva Time(I)" || DataFieldName == "Rising Demand kva Time(E)")
                                            {
                                                string quy = "UPDATE Instantaneousprofile SET [Rising Demand kW Time(I)]=('" + vl + "'),[Rising Demand kW Time(E)]=('" + vl + "'),[Rising Demand kva Time(I)]=('" + vl + "'),[Rising Demand kva Time(E)]=('" + vl + "') WHERE [Index]=(" + Indx + ")";
                                                cmd = new OleDbCommand(quy, con);
                                                cmd.ExecuteScalar();

                                            }
                                            else
                                            {
                                                string query = "UPDATE Instantaneousprofile SET [" + DataFieldName + "]=('" + vl + "') WHERE [Index]=(" + Indx + ")";
                                                cmd = new OleDbCommand(query, con);
                                                cmd.ExecuteScalar();
                                            }

                                            //  File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                            vl = "";
                                        }

                                    }

                                }
                                catch (Exception o)
                                {
                                }
                            }
                            // File.AppendAllText(TextfileName, "\r\n");
                            //  File.AppendAllText(TextfileName, "Instant End");
                            obsisarrayup = new string[0];
                            DataFieldName = "MeterSerialNo";
                            string query1 = "UPDATE Instantaneousprofile SET [" + DataFieldName + "]=('" + srlno + "') WHERE [Index]=(" + Indx + ")";
                            cmd = new OleDbCommand(query1, con);
                            cmd.ExecuteScalar();
                            instprofilesclr = new string[0];
                            instprofile = new string[0];
                        }
                        if (obsiscodedatafilename == "LOAD PROFILE")
                        {
                            int g = 0;
                            if (Buffer7.Length > 1)
                            {
                                for (int i = 0; i < Buffer7.Length; i++)
                                {
                                    Array.Resize(ref loadprofile, loadprofile.Length + 1);
                                    loadprofile[loadprofile.Length - 1] = obsisarray[g] + "_" + Buffer7[i];
                                    g++;
                                    //   if (g == 4)
                                    if (g == hisss)
                                    {
                                        g = 0;
                                    }
                                }
                            }
                            Buffer7 = new string[0]; ;
                        }
                        if (obsiscodedatafilename == "LOAD SURVEY SCALER")
                        {
                            obsisarrayup = new string[0];
                            for (int i = 0; i < obsisarray.Length; i++)
                            {
                                Array.Resize(ref loadprofilesclr, loadprofilesclr.Length + 1);
                                loadprofilesclr[loadprofilesclr.Length - 1] = obsisarray[i] + "_" + Buffer7[i];
                                Array.Resize(ref obsisarrayup, obsisarrayup.Length + 1);
                                obsisarrayup[obsisarrayup.Length - 1] = obsisarray[i].Remove(0, 4);
                            }

                        }
                        instt = new string[0];
                        vl = "";
                        int lsind = 0;
                        int chh = 0;
                        Int32 loaddays = 0;
                        string revkwhI = "";
                        string revkwhE = "";
                        string revkvahI = "";
                        string revkvahE = "";
                        string MDKVAR = "";
                        string KvarhlagI = "";
                        string KvarhlagE = "";
                        string KvarhleadI = "";
                        string KvarhleadE = "";
                        if (loadprofilesclr.Length != 0 && loadprofile.Length != 0)
                        {
                            string sq = "SELECT [Profile Period] FROM GeneralTbl WHERE [Index]=(" + Indx + ")";
                            cmd = new OleDbCommand(sq, con);
                            string PCP = cmd.ExecuteScalar().ToString();

                            //   Array.Reverse(loadprofile);



                            string IndexValue = "Select Max(LS_Index) from LoadSuervay_Up";

                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }
                            //IndexValue = "INSERT INTO LoadSuervay_Up ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            //cmd = new OleDbCommand(IndexValue, con);
                            //cmd.ExecuteScalar();
                            DataTable dt11 = new DataTable();
                            DataRow dt11row = dt11.NewRow();
                            for (int r = 0; r < Buffer81.Length; r++)
                            {

                                dt11.Columns.Add(Buffer81[r]);
                            }
                            dt11.Columns.Add("Index");
                            dt11.Columns.Add("LS_Index");
                            dt11.Columns.Add("DATEONLY");
                            dt11.Columns.Add("Lastdate");

                            dt11.Columns.Add("KW");

                            dt11.Columns.Add("KW(E)");

                            dt11.Columns.Add("Demand Kvar");

                            dt11.Columns.Add("Kva");

                            dt11.Columns.Add("Kva(E)");
                            dt11.Columns.Add("Avg PF");
                            dt11.Columns.Add("Avg PF(E)");

                            Int32 hislenn = loadprofile.Length;
                            for (int t = 0; t < loadprofile.Length; t++)
                            {
                                try
                                {


                                    instt = loadprofile[t].Split('_');
                                    if (loadscl.Length == loadprofilesclr.Length)
                                    {
                                        string chinst = instt[0].Remove(0, 4);
                                        indd = Array.IndexOf(obsisarrayup, chinst);
                                        vl = instt[1];
                                        if (indd != -1)
                                        {

                                            vl = pointt(loadpoint[indd], vl);
                                        }
                                    }
                                    if (obsiscodedatafilename != "")
                                    {
                                        string obsis = instt[0].Replace('.', ' ');
                                        obsis = obsis.Remove(0, 2);
                                        obsiatt = obsis.Substring(0, 2);
                                        obsis = obsis.Remove(0, 2);
                                        obsis = obsis.Substring(0, 2) + obsis.Substring(3, 2) + obsis.Substring(6, 2) + obsis.Substring(9, 2) + obsis.Substring(12, 2) + obsis.Substring(15, 2);
                                        ObisCode(obsis);
                                        DataFieldName = data;

                                        if (DataFieldName != "" && (vl != "NA" || vl == ""))
                                        {
                                            dt11row[DataFieldName] = vl;
                                            if (DataFieldName == "Real Time Clock (Date and Time)")
                                            {
                                                TimeSpan tt = new DateTime(Convert.ToInt32(vl.Substring(6, 4)), Convert.ToInt32(vl.Substring(3, 2)), Convert.ToInt32(vl.Substring(0, 2)), 0, 0, 0) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                Int32 seconds = (Int32)(tt.TotalSeconds);



                                                dt11row["DATEONLY"] = seconds;
                                                dt11row["Lastdate"] = vl.Substring(0, 10);
                                                vl = vl.Substring(0, 16);
                                            }


                                            if (DataFieldName == "BlockKwhI")
                                            {
                                                if (PCP == "30")
                                                {
                                                    revkwhI = (float.Parse(vl) * 2).ToString();
                                                    dt11row["BlockKwhI"] = (revkwhI).ToString();
                                                }
                                                else if (PCP == "15")
                                                {
                                                    revkwhI = (float.Parse(vl) * 4).ToString();
                                                    dt11row["BlockKwhI"] = (revkwhI).ToString();
                                                }

                                            }
                                            if (DataFieldName == "BlockKwhE")
                                            {
                                                if (PCP == "30")
                                                {
                                                    revkwhE = (float.Parse(vl) * 2).ToString();
                                                    dt11row["BlockKwhE"] = (revkwhE).ToString();
                                                }
                                                else if (PCP == "15")
                                                {
                                                    revkwhE = (float.Parse(vl) * 4).ToString();
                                                    dt11row["BlockKwhE"] = (revkwhE).ToString();
                                                }

                                            }
                                            if (DataFieldName == "BlockenergyKvarhlagI")
                                            {

                                                KvarhlagI = (float.Parse(vl)).ToString();
                                                dt11row["BlockenergyKvarhlagI"] = (KvarhlagI).ToString();

                                            }
                                            if (DataFieldName == "BlockenergyKvarhlagE")
                                            {

                                                KvarhlagE = (float.Parse(vl)).ToString();
                                                dt11row["BlockenergyKvarhlagE"] = (KvarhlagE).ToString();

                                            }
                                            if (DataFieldName == "BlockenergyKvarhleadI")
                                            {

                                                KvarhleadI = (float.Parse(vl)).ToString();
                                                dt11row["BlockenergyKvarhleadI"] = (KvarhleadI).ToString();

                                            }
                                            if (DataFieldName == "BlockenergyKvarhleadE")
                                            {

                                                KvarhleadE = (float.Parse(vl)).ToString();
                                                dt11row["BlockenergyKvarhleadE"] = (KvarhleadE).ToString();

                                            }
                                            if (DataFieldName == "BlockKvahI")
                                            {

                                                if (PCP == "30")
                                                {
                                                    revkvahI = (float.Parse(vl) * 2).ToString();
                                                    dt11row["BlockKvahI"] = (revkvahI).ToString();
                                                }
                                                else if (PCP == "15")
                                                {
                                                    revkvahI = (float.Parse(vl) * 4).ToString();
                                                    dt11row["BlockKvahI"] = (revkvahI).ToString();
                                                }
                                            }
                                            if (DataFieldName == "BlockKvahE")
                                            {

                                                if (PCP == "30")
                                                {
                                                    revkvahE = (float.Parse(vl) * 2).ToString();
                                                    dt11row["BlockKvahE"] = (revkvahE).ToString();
                                                }
                                                else if (PCP == "15")
                                                {
                                                    revkvahE = (float.Parse(vl) * 4).ToString();
                                                    dt11row["BlockKvahE"] = (revkvahE).ToString();
                                                }
                                            }
                                        }
                                        chh++;

                                        if (chh == hisss)
                                        {


                                            if (KvarhlagI != "" && KvarhleadI != "" && KvarhlagE != "" && KvarhleadE != "")
                                            {
                                                if (PCP == "30")
                                                {
                                                    string totalleadlag = ((float.Parse(KvarhlagI) + float.Parse(KvarhleadI)) * 2).ToString();
                                                    //sql = "UPDATE  LoadSuervay_Up SET [Demand Kvar] =('" + totalleadlag + "') WHERE [Index]=(" + Indx + ") and [LS_Index] = (" + BillIndex + ")";

                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    dt11row["Demand Kvar"] = (totalleadlag).ToString();

                                                }
                                                else if (PCP == "15")
                                                {
                                                    string totalleadlag = ((float.Parse(KvarhlagI) + float.Parse(KvarhleadI)) * 4).ToString();

                                                    dt11row["Demand Kvar"] = (totalleadlag).ToString();

                                                }
                                                if (revkwhI != "" && revkvahI != "")
                                                {
                                                    string pfI = ((float.Parse(revkwhI)) / (float.Parse(revkvahI))).ToString("0.0000");

                                                    if (pfI == "NaN" || pfI == "0.00")
                                                    {
                                                        pfI = "0.0000";
                                                    }
                                                    try
                                                    {
                                                        pfI = pfI.Remove(pfI.Length - 2, 2);
                                                    }
                                                    catch (Exception o)
                                                    {
                                                        pfI = "0.0000";
                                                        pfI = pfI.Remove(pfI.Length - 2, 2);
                                                    }
                                                    float pffI = float.Parse(pfI);
                                                    if (pffI > 1)
                                                    {
                                                        pfI = "1.00";
                                                    }

                                                    dt11row["Avg PFI"] = (pfI).ToString();

                                                }
                                                ///export
                                                if (revkwhE != "" && revkvahE != "")
                                                {
                                                    string pfE = ((float.Parse(revkwhE)) / (float.Parse(revkvahE))).ToString("0.0000");

                                                    if (pfE == "NaN" || pfE == "0.00")
                                                    {
                                                        pfE = "0.0000";
                                                    }
                                                    try
                                                    {
                                                        pfE = pfE.Remove(pfE.Length - 2, 2);
                                                    }
                                                    catch (Exception o)
                                                    {
                                                        pfE = "0.0000";
                                                        pfE = pfE.Remove(pfE.Length - 2, 2);
                                                    }
                                                    float pffE = float.Parse(pfE);
                                                    if (pffE > 1)
                                                    {
                                                        pfE = "1.00";
                                                    }
                                                    dt11row["Avg PFE"] = (pfE).ToString();



                                                }
                                            }
                                            dt11row["Index"] = Indx;
                                            dt11row["LS_Index"] = BillIndex;

                                            dt11.Rows.Add(dt11row.ItemArray);
                                            dt11row = dt11.NewRow();
                                            BillIndex++;
                                            revkvahI = "";
                                            revkwhI = "";
                                            revkvahE = "";
                                            revkwhE = "";
                                            hislenn = hislenn - hisss;
                                            if (progressBar1.Value >= 90)
                                                progressBar1.Value = 1;
                                            progressBar1.Value = progressBar1.Value + 1;

                                            if (hislenn >= hisss)
                                            {
                                                loaddays = loaddays + 1;
                                                //   BillIndex++;
                                                chh = 0;

                                            }
                                            else
                                            {
                                                for (int i = 0; i <= (dt11.Rows.Count - 1); i++)
                                                {
                                                    if (Login_Page.boardname == "intellismart" || Login_Page.boardname == "MGVCL" || Login_Page.boardname == "DGVCL" || Login_Page.boardname == "MSEDCL" || Login_Page.boardname == "GMR")
                                                    {
                                                        string Value = "INSERT INTO LoadSuervay_Up ([BlockKwhI],[BlockKwhE],[BlockKvahI],[BlockKvahE],[Average Voltage],[Real Time Clock (Date and Time)],[DATEONLY],[Lastdate],[Average Current],[Health Status],[LS_Index],[Index]) VALUES(" + dt11.Rows[i]["BlockKwhI"].ToString() + "," + dt11.Rows[i]["BlockKwhE"].ToString() + "," + dt11.Rows[i]["BlockKvahI"].ToString() + "," + dt11.Rows[i]["BlockKvahE"].ToString() + "," + dt11.Rows[i]["Average Voltage"].ToString() + ",'" + dt11.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'," + dt11.Rows[i]["DATEONLY"].ToString() + "," + dt11.Rows[i]["Lastdate"].ToString() + "," + dt11.Rows[i]["Average Current"].ToString() + "," + dt11.Rows[i]["Health Status"].ToString() + "," + dt11.Rows[i]["LS_Index"].ToString() + "," + dt11.Rows[i]["Index"].ToString() + ")";
                                                        cmd = new OleDbCommand(Value, con);
                                                        cmd.ExecuteScalar();
                                                    }
                                                    else
                                                    {
                                                        string Value = "INSERT INTO LoadSuervay_Up ([BlockKwhI],[BlockKwhE],[BlockKvahI],[BlockKvahE],[Average Voltage],[Real Time Clock (Date and Time)],[DATEONLY],[Lastdate],[Average Current],[Health Status],[Signal],[LS_Index],[Index]) VALUES(" + dt11.Rows[i]["BlockKwhI"].ToString() + "," + dt11.Rows[i]["BlockKwhE"].ToString() + "," + dt11.Rows[i]["BlockKvahI"].ToString() + "," + dt11.Rows[i]["BlockKvahE"].ToString() + "," + dt11.Rows[i]["Average Voltage"].ToString() + ",'" + dt11.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'," + dt11.Rows[i]["DATEONLY"].ToString() + "," + dt11.Rows[i]["Lastdate"].ToString() + "," + dt11.Rows[i]["Average Current"].ToString() + "," + dt11.Rows[i]["Health Status"].ToString() + "," + dt11.Rows[i]["Signal"].ToString() + "," + dt11.Rows[i]["LS_Index"].ToString() + "," + dt11.Rows[i]["Index"].ToString() + ")";
                                                        cmd = new OleDbCommand(Value, con);
                                                        cmd.ExecuteScalar();
                                                    }


                                                    if (progressBar1.Value >= 90)
                                                        progressBar1.Value = 1;
                                                    progressBar1.Value = progressBar1.Value + 1;
                                                }
                                                chh = 0;
                                            }

                                        }

                                    }

                                }
                                catch (Exception o)
                                {
                                    chh++;
                                }
                            }
                            loadprofile = new string[0];
                            loadprofilesclr = new string[0];
                        }
                        if (obsiscodedatafilename == "Day load PROFILE")
                        {
                            int g = 0;
                            if (Buffer7.Length > 1)
                            {
                                for (int i = 0; i < Buffer7.Length; i++)
                                {
                                    Array.Resize(ref dayprofile, dayprofile.Length + 1);
                                    dayprofile[dayprofile.Length - 1] = obsisarray[g] + "_" + Buffer7[i];
                                    g++;
                                    // if (g == 3)
                                    if (g == hisss)
                                    {
                                        g = 0;
                                    }
                                }
                            }

                        }
                        if (obsiscodedatafilename == "Day load PROFILE SCALER")
                        {
                            obsisarrayup = new string[0];
                            for (int i = 0; i < obsisarray.Length; i++)
                            {
                                Array.Resize(ref dayprofilesclr, dayprofilesclr.Length + 1);
                                dayprofilesclr[dayprofilesclr.Length - 1] = obsisarray[i] + "_" + Buffer7[i];
                                Array.Resize(ref obsisarrayup, obsisarrayup.Length + 1);
                                obsisarrayup[obsisarrayup.Length - 1] = obsisarray[i].Remove(0, 4);
                            }

                        }
                        instt = new string[0];
                        vl = "";
                        lsind = 0;
                        chh = 0;
                        if (dayprofilesclr.Length != 0 && dayprofile.Length != 0)
                        {
                            string IndexValue = "Select Max(LS_Index) from Day_Load_Profile";
                            // string IndexValue = "Select [LS_Index] from Day_Load_Profile";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }
                            IndexValue = "INSERT INTO Day_Load_Profile ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            Int32 hislenn = dayprofile.Length;
                            for (int t = 0; t < dayprofile.Length; t++)
                            {

                                instt = dayprofile[t].Split('_');
                                if (obsisarray.Length == Buffer7.Length)
                                {
                                    string chinst = instt[0].Remove(0, 4);
                                    indd = Array.IndexOf(obsisarrayup, chinst);
                                    vl = instt[1];
                                    if (indd != -1)
                                    {
                                        vl = pointt(Buffer7[indd], vl);
                                    }
                                }
                                if (obsiscodedatafilename != "")
                                {
                                    string obsis = instt[0].Replace('.', ' ');
                                    obsis = obsis.Remove(0, 2);
                                    obsiatt = obsis.Substring(0, 2);
                                    obsis = obsis.Remove(0, 2);
                                    obsis = obsis.Substring(0, 2) + obsis.Substring(3, 2) + obsis.Substring(6, 2) + obsis.Substring(9, 2) + obsis.Substring(12, 2) + obsis.Substring(15, 2);
                                    ObisCode(obsis);
                                    DataFieldName = data;
                                    ///checkcolumn///
                                    //string[] inital = new string[4] { null, null, "Day_Load_Profile", null };
                                    //DataTable dt = con.GetSchema("Columns", inital);

                                    //for (int j = 0; j < dt.Rows.Count; j++)
                                    //{
                                    //    string col = dt.Rows[j][3].ToString();
                                    //}
                                    //string new1 = DataFieldName;
                                    //string str = "Alter table Day_Load_Profile ADD " + new1 + " varchar(50) null";
                                    //cmd = new OleDbCommand(str, con);
                                    //cmd.ExecuteNonQuery();
                                    ///checkcolumnend///
                                    ////obsis = obsis.Remove(2, 1);
                                    //    string sql = "UPDATE Instant LoadSuervay [" + DataFieldName + "] =('" + vl + "'), [LS_Index] =(" + lsind + ")  WHERE [Index]=(" + Indx + ")";
                                    if (DataFieldName != "" && (vl != "NA" || vl == ""))
                                    {
                                        try
                                        {
                                            string sql = "UPDATE  Day_Load_Profile SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [LS_Index] = (" + BillIndex + ")";
                                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                            cmd = new OleDbCommand(sql, con);

                                            cmd.ExecuteScalar();
                                        }
                                        catch (Exception o)
                                        {
                                            File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                                        }
                                    }
                                    chh++;
                                    //    if (chh == 3)
                                    if (chh == hisss)
                                    {
                                        hislenn = hislenn - hisss;
                                        if ((hislenn) >= hisss)
                                        {
                                            BillIndex++;
                                            chh = 0;
                                            IndexValue = "INSERT INTO Day_Load_Profile ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                        else
                                        {
                                            chh = 0;
                                        }
                                    }

                                }


                            }
                            obsisarrayup = new string[0];
                            dayprofile = new string[0];
                            dayprofilesclr = new string[0];

                        }
                        if (obsiscodedatafilename == "EVENT TAMPER LOG" || obsiscodedatafilename == "POWER TAMPER LOG" || obsiscodedatafilename == "VOLTAGE TAMPER LOG" || obsiscodedatafilename == "CURRENT TAMPER LOG" || obsiscodedatafilename == "TRANSACTION TAMPER LOG" || obsiscodedatafilename == "OTHER TAMPER LOG" || obsiscodedatafilename == "NONROLLOVER TAMPER LOG")
                        {
                            hisss = obsisarray.Length;
                            int g = 0;
                            for (int i = 0; i < Buffer7.Length; i++)
                            {
                                Array.Resize(ref powerlogprofile, powerlogprofile.Length + 1);
                                powerlogprofile[powerlogprofile.Length - 1] = obsisarray[g] + "_" + Buffer7[i];
                                g++;
                                //  if (g == 6)
                                if (g == hisss)
                                {
                                    g = 0;
                                }
                            }

                        }

                        if (obsiscodedatafilename == "TAMPER SCALER")
                        {
                            obsisarrayup = new string[0];
                            for (int i = 0; i < obsisarray.Length; i++)
                            {
                                Array.Resize(ref powerlogprofilesclr, powerlogprofilesclr.Length + 1);
                                powerlogprofilesclr[powerlogprofilesclr.Length - 1] = obsisarray[i] + "_" + Buffer7[i];
                                Array.Resize(ref tampslrr, tampslrr.Length + 1);
                                tampslrr[tampslrr.Length - 1] = Buffer7[i];
                                Array.Resize(ref tampslr, tampslr.Length + 1);
                                tampslr[tampslr.Length - 1] = obsisarray[i];
                                Array.Resize(ref obsisarrayup, obsisarrayup.Length + 1);
                                obsisarrayup[obsisarrayup.Length - 1] = obsisarray[i].Remove(0, 4);
                            }

                        }
                        instt = new string[0];
                        vl = "";
                        lsind = 0;
                        chh = 0;

                        if (powerlogprofilesclr.Length != 0 && powerlogprofile.Length != 0 && obsiscodedatafilename == "POWER TAMPER LOG")
                        {

                            //  hisss = obsisarray.Length;
                            File.AppendAllText(TextfileName, "\r\n");
                            File.AppendAllText(TextfileName, "POWER TAMPER" + "\r\n");
                            string IndexValue = "Select Max(Temp_Index) from Power_Tmp_Log";
                            // string IndexValue = "Select [Temp_Index] from Power_Tmp_Log";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }
                            IndexValue = "INSERT INTO Power_Tmp_Log ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            DataFieldName = "Event Type";
                            vl = "Power failure";

                            Int32 hislenn = powerlogprofile.Length;
                            for (int t = 0; t < powerlogprofile.Length; t++)
                            {
                                try
                                {

                                    if (t != 0)
                                    {
                                        File.AppendAllText(TextfileName, ",");
                                    }
                                    instt = powerlogprofile[t].Split('_');
                                    if (tampslr.Length == tampslrr.Length)
                                    {
                                        string chinst = instt[0].Remove(0, 4);
                                        indd = Array.IndexOf(obsisarrayup, chinst);
                                        if (instt[1].Contains("Lead"))
                                        {
                                            vl = instt[1].Replace("Lead", "");
                                            vl = vl.Replace("-", "");
                                            pfsign = "Lead";
                                        }
                                        else if (instt[1].Contains("Lag"))
                                        {
                                            vl = instt[1].Replace("Lag", "");
                                            pfsign = "Lag";
                                        }
                                        else if (instt[1].Contains("Unity"))
                                        {
                                            vl = instt[1].Replace("Unity", "");
                                            pfsign = "Unity";
                                        }
                                        else
                                        {
                                            vl = instt[1];
                                        }
                                        if (indd != -1)
                                        {
                                            vl = pointt(tampslrr[indd], vl);
                                        }
                                    }
                                    if (obsiscodedatafilename != "")
                                    {
                                        string obsis = instt[0].Replace('.', ' ');
                                        obsis = obsis.Remove(0, 2);
                                        obsiatt = obsis.Substring(0, 2);
                                        obsis = obsis.Remove(0, 2);
                                        obsis = obsis.Substring(0, 2) + obsis.Substring(3, 2) + obsis.Substring(6, 2) + obsis.Substring(9, 2) + obsis.Substring(12, 2) + obsis.Substring(15, 2);
                                        ObisCode(obsis);
                                        DataFieldName = data;
                                        if (DataFieldName == "Power Factor")
                                        {

                                        }
                                        ////obsis = obsis.Remove(2, 1);
                                        if ((vl == "101" || vl == "102") && DataFieldName != "Event Sequence")
                                        {
                                            DataFieldName = "Event_Code";
                                        }
                                        if (DataFieldName == "Event_Code")
                                        {
                                            if (vl == "101")
                                            {
                                                string sat = "Occurrence";
                                                string coll = "Event_Status";
                                                string et = "Power Failure";
                                                string colll = "Event Type";
                                                //    string sql = "UPDATE Instant LoadSuervay [" + DataFieldName + "] =('" + vl + "'), [LS_Index] =(" + lsind + ")  WHERE [Index]=(" + Indx + ")";
                                                string sql = "UPDATE  Power_Tmp_Log SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                cmd = new OleDbCommand(sql, con);
                                                cmd.ExecuteScalar();
                                                File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                File.AppendAllText(TextfileName, ",");
                                                sql = "UPDATE  Power_Tmp_Log SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temp_index] = (" + BillIndex + ")";
                                                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                cmd = new OleDbCommand(sql, con);
                                                cmd.ExecuteScalar();
                                                File.AppendAllText(TextfileName, (colll + "#" + et));
                                                File.AppendAllText(TextfileName, ",");
                                            }
                                            else
                                            {
                                                string sat = "Restoration";
                                                string coll = "Event_Status";
                                                string et = "Power Failure";
                                                string colll = "Event Type";
                                                //    string sql = "UPDATE Instant LoadSuervay [" + DataFieldName + "] =('" + vl + "'), [LS_Index] =(" + lsind + ")  WHERE [Index]=(" + Indx + ")";
                                                string sql = "UPDATE  Power_Tmp_Log SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                cmd = new OleDbCommand(sql, con);
                                                cmd.ExecuteScalar();

                                                File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                File.AppendAllText(TextfileName, ",");
                                                sql = "UPDATE  Power_Tmp_Log SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temp_index] = (" + BillIndex + ")";
                                                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                cmd = new OleDbCommand(sql, con);
                                                cmd.ExecuteScalar();
                                                File.AppendAllText(TextfileName, (colll + "#" + et));
                                                File.AppendAllText(TextfileName, ",");
                                            }
                                        }
                                        //    string sql = "UPDATE Instant LoadSuervay [" + DataFieldName + "] =('" + vl + "'), [LS_Index] =(" + lsind + ")  WHERE [Index]=(" + Indx + ")";
                                        if (DataFieldName != "" && (vl != "NA" || vl == ""))
                                        {
                                            //File.AppendAllText(TextfileName, ",");
                                            string sql1 = "UPDATE  Power_Tmp_Log SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";

                                            cmd = new OleDbCommand(sql1, con);

                                            cmd.ExecuteScalar();
                                            if (DataFieldName == "Real Time Clock (Date and Time)")
                                            {
                                                Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                Int32 sec = Convert.ToInt32(vl.Substring(17, 2).ToString());
                                                //   Int32 sec = 0;
                                                TimeSpan tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                Int64 s = (Int64)tt.TotalSeconds;
                                            }
                                            File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                        }
                                        chh++;
                                        ////if (chh == 6)
                                        if (chh == hisss)
                                        {
                                            hislenn = hislenn - hisss;
                                            if ((hislenn) >= hisss)
                                            {
                                                BillIndex++;
                                                chh = 0;
                                                //  string ty = "Power failure";
                                                IndexValue = "INSERT INTO Power_Tmp_Log ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                cmd.ExecuteScalar();
                                                File.AppendAllText(TextfileName, ",");
                                                File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));
                                            }
                                            else
                                            {
                                                chh = 0;
                                            }
                                        }

                                    }

                                }
                                catch (Exception o)
                                {
                                    vl = "N/A";
                                    string sql1 = "UPDATE  Power_Tmp_Log SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                    cmd = new OleDbCommand(sql1, con);

                                    cmd.ExecuteScalar();
                                    chh++;
                                }
                            }
                            File.AppendAllText(TextfileName, "\r\n");
                            File.AppendAllText(TextfileName, "POWER TAMPER End");
                            // obsisarrayup = new string[0];
                            powerlogprofile = new string[0];
                            //  powerlogprofilesclr = new string[0];

                        }
                        string logtype = "";
                        if (powerlogprofilesclr.Length != 0 && powerlogprofile.Length > 1 && obsiscodedatafilename != "POWER TAMPER LOG")
                        {

                            //File.AppendAllText(TextfileName, "Other TAMPER" + "\r\n");
                            int BillIndextran = 1;
                            int BillIndex = 1;
                            int srr = 1;
                            if (obsiscodedatafilename == "TRANSACTION TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "TRANSACTION TAMPER" + "\r\n");
                                string IndexValue = "Select Max(Temper_index) from transction_tamper";
                                //  string IndexValue = "Select [Temper_index] from transction_tamper";
                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                                DataTable tempdtt1 = new DataTable();
                                tempdaa1.Fill(tempdtt1);
                                logtype = "transevent";
                                // int BillIndex;
                                if (tempdtt1.Rows[0][0].ToString() != "")
                                {
                                    int[] localIndexArray1 = new int[tempdtt1.Rows.Count];
                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                        localIndexArray1[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                    BillIndextran = 1;
                                    if (localIndexArray1.Length > 0)
                                    {
                                        Array.Sort(localIndexArray1);
                                        BillIndextran = localIndexArray1[localIndexArray1.Length - 1] + 1;
                                    }
                                }
                                else
                                {
                                    BillIndextran = 1;
                                }
                                IndexValue = "INSERT INTO transction_tamper ([Power Factor],[Index],[Temper_index]) VALUES('" + srr + "'," + Indx + "," + BillIndextran + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();

                            }
                            else if (obsiscodedatafilename == "EVENT TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "EVENT TAMPER" + "\r\n");
                                string IndexValue = "Select Max(Temper_index) from Event_tamper";
                                //  string IndexValue = "Select [Temper_index] from transction_tamper";
                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                                DataTable tempdtt1 = new DataTable();
                                tempdaa1.Fill(tempdtt1);
                                logtype = "eventtamp";
                                // int BillIndex;
                                if (tempdtt1.Rows[0][0].ToString() != "")
                                {
                                    int[] localIndexArray1 = new int[tempdtt1.Rows.Count];
                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                        localIndexArray1[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                    BillIndextran = 1;
                                    if (localIndexArray1.Length > 0)
                                    {
                                        Array.Sort(localIndexArray1);
                                        BillIndextran = localIndexArray1[localIndexArray1.Length - 1] + 1;
                                    }
                                }
                                else
                                {
                                    BillIndextran = 1;
                                }
                                IndexValue = "INSERT INTO Event_tamper ([Power Factor],[Index],[Temper_index]) VALUES('" + srr + "'," + Indx + "," + BillIndextran + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();

                            }
                            else if (obsiscodedatafilename == "OTHER TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "OTHER TAMPER" + "\r\n");
                                logtype = "Other";
                                string IndexValue = "Select Max(Temper_index) from Temper_statusSort";
                                // string IndexValue = "Select [Temper_index] from Temper_statusSort";
                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                                DataTable tempdtt1 = new DataTable();
                                tempdaa1.Fill(tempdtt1);
                                // int BillIndex;
                                if (tempdtt1.Rows[0][0].ToString() != "")
                                {
                                    int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                    BillIndex = 1;
                                    if (localIndexArray.Length > 0)
                                    {
                                        Array.Sort(localIndexArray);
                                        BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                    }
                                }
                                else
                                {
                                    BillIndex = 1;
                                }
                                IndexValue = "INSERT INTO Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }
                            else if (obsiscodedatafilename == "VOLTAGE TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "VOLTAGE TAMPER" + "\r\n");
                                logtype = "Voltage";
                                string IndexValue = "Select Max(Temper_index) from Voltage_Temper_statusSort";
                                // string IndexValue = "Select [Temper_index] from Temper_statusSort";
                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                                DataTable tempdtt1 = new DataTable();
                                tempdaa1.Fill(tempdtt1);
                                // int BillIndex;
                                if (tempdtt1.Rows[0][0].ToString() != "")
                                {
                                    int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                    BillIndex = 1;
                                    if (localIndexArray.Length > 0)
                                    {
                                        Array.Sort(localIndexArray);
                                        BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                    }
                                }
                                else
                                {
                                    BillIndex = 1;
                                }
                                IndexValue = "INSERT INTO Voltage_Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }
                            else if (obsiscodedatafilename == "CURRENT TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "CURRENT TAMPER" + "\r\n");
                                logtype = "Current";
                                string IndexValue = "Select Max(Temper_index) from Current_Temper_statusSort";
                                // string IndexValue = "Select [Temper_index] from Temper_statusSort";
                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                                DataTable tempdtt1 = new DataTable();
                                tempdaa1.Fill(tempdtt1);
                                // int BillIndex;
                                if (tempdtt1.Rows[0][0].ToString() != "")
                                {
                                    int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                    BillIndex = 1;
                                    if (localIndexArray.Length > 0)
                                    {
                                        Array.Sort(localIndexArray);
                                        BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                    }
                                }
                                else
                                {
                                    BillIndex = 1;
                                }
                                IndexValue = "INSERT INTO Current_Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }
                            else if (obsiscodedatafilename == "NONROLLOVER TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "NONROLLOVER TAMPER" + "\r\n");
                                logtype = "NONROLLOVER";
                                string IndexValue = "Select Max(Temper_index) from NonRollOver_tamp";
                                // string IndexValue = "Select [Temper_index] from Temper_statusSort";
                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                                DataTable tempdtt1 = new DataTable();
                                tempdaa1.Fill(tempdtt1);
                                // int BillIndex;
                                if (tempdtt1.Rows[0][0].ToString() != "")
                                {
                                    int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                    BillIndex = 1;
                                    if (localIndexArray.Length > 0)
                                    {
                                        Array.Sort(localIndexArray);
                                        BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                    }
                                }
                                else
                                {
                                    BillIndex = 1;
                                }
                                IndexValue = "INSERT INTO NonRollOver_tamp ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }
                            DataFieldName = "Event Type";
                            string tamptype = "";
                            string[] vhh = new string[0];
                            //      vl = obsiscodedatafilename;
                            //    string sql = "UPDATE  Temper_statusSort SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                            //  cmd = new OleDbCommand(sql, con);
                            //cmd.ExecuteScalar();
                            Int32 hislenn = powerlogprofile.Length;
                            int sr = 1;
                            for (int t = 0; t < powerlogprofile.Length; t++)
                            {
                                try
                                {
                                    if (t != 0)
                                    {
                                        File.AppendAllText(TextfileName, ",");
                                    }
                                    instt = powerlogprofile[t].Split('_');
                                    if (instt[1].Length > 12)
                                    {
                                        vhh = powerlogprofile[t + 1].Split('_');
                                        if (vhh[1].ToString() == "151" || vhh[1].ToString() == "152" || vhh[1].ToString() == "153" || vhh[1].ToString() == "154" || vhh[1].ToString() == "155" || vhh[1].ToString() == "156" || vhh[1].ToString() == "157" || vhh[1].ToString() == "158" || vhh[1].ToString() == "159" || vhh[1].ToString() == "160" || vhh[1].ToString() == "161" || vhh[1].ToString() == "162" || vhh[1].ToString() == "163" || vhh[1].ToString() == "164" || vhh[1].ToString() == "165" || vhh[1].ToString() == "166" || vhh[1].ToString() == "127" || vhh[1].ToString() == "182")
                                        {
                                            tamptype = "transevent";
                                            //  string IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "')WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                            //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                            //  cmd = new OleDbCommand(IndexValue, con);
                                            //cmd.ExecuteScalar();

                                            //   sr++;
                                        }
                                        else
                                        {
                                            tamptype = "allevent";
                                        }
                                    }
                                    if (tampslr.Length == tampslrr.Length)
                                    {
                                        string chinst = instt[0].Remove(0, 4);
                                        indd = Array.IndexOf(obsisarrayup, chinst);
                                        if (instt[1].Contains("Lead"))
                                        {
                                            vl = instt[1].Replace("Lead", "");
                                            vl = vl.Replace("-", "");
                                            pfsign = "Lead";
                                        }
                                        else if (instt[1].Contains("Lag"))
                                        {
                                            vl = instt[1].Replace("Lag", "");
                                            pfsign = "Lag";
                                        }
                                        else if (instt[1].Contains("Unity"))
                                        {
                                            vl = instt[1].Replace("Unity", "");
                                            pfsign = "Unity";
                                        }
                                        else
                                        {
                                            vl = instt[1];
                                        }
                                        if (indd != -1)
                                        {
                                            vl = pointt(tampslrr[indd], vl);
                                        }
                                    }
                                    if (obsiscodedatafilename != "")
                                    {
                                        string obsis = instt[0].Replace('.', ' ');
                                        obsis = obsis.Remove(0, 2);
                                        obsiatt = obsis.Substring(0, 2);
                                        obsis = obsis.Remove(0, 2);
                                        obsis = obsis.Substring(0, 2) + obsis.Substring(3, 2) + obsis.Substring(6, 2) + obsis.Substring(9, 2) + obsis.Substring(12, 2) + obsis.Substring(15, 2);
                                        ObisCode(obsis);
                                        DataFieldName = data;
                                        if (DataFieldName == "Power Factor")
                                        {
                                            if (pfsign == "Lead")
                                            {
                                                vl = vl;
                                            }
                                            if (pfsign == "Lag")
                                            {
                                                vl = vl;
                                            }
                                            if (pfsign == "Unity")
                                            {
                                                vl = "1.00";
                                                vl = vl;
                                            }
                                        }
                                        if ((vl == "81" || vl == "82" || vl == "889" || vl == "890" || vl == "891" || vl == "892" || vl == "23" || vl == "24" || vl == "201" || vl == "301" || vl == "302" || vl == "210" || vl == "209" || vl == "211" || vl == "212" || vl == "213" || vl == "214" || vl == "215" || vl == "216" || vl == "217" || vl == "218" || vl == "206" || vl == "251" || vl == "253" || vl == "202" || vl == "301" || vl == "205" || vl == "1" || vl == "2" || vl == "3" || vl == "4" || vl == "5" || vl == "6" || vl == "7" || vl == "8" || vl == "9" || vl == "10" || vl == "11" || vl == "12" || vl == "51" || vl == "52" || vl == "53" || vl == "54" || vl == "55" || vl == "56" || vl == "57" || vl == "58" || vl == "59" || vl == "60" || vl == "61" || vl == "62" || vl == "63" || vl == "64" || vl == "65" || vl == "66" || vl == "67" || vl == "68" || vl == "69" || vl == "70" || vl == "203" || vl == "204" || vl == "207" || vl == "208" || vl == "127" || vl == "182" || vl == "154" || vl == "151" || vl == "152" || vl == "153" || vl == "154" || vl == "155" || vl == "156" || vl == "157" || vl == "158" || vl == "159" || vl == "160" || vl == "161" || vl == "162" || vl == "163" || vl == "164" || vl == "165" || vl == "166" || vl == "213" || vl == "214" || vl == "21" || vl == "22") && (DataFieldName == "VOLTAGE TAMP PROFILE" || DataFieldName == "CURRENT TAMP EVENT" || DataFieldName == "NONROLLOVER TAMP EVENT" || DataFieldName == "OTHER TAMPER EVENT" || DataFieldName == "EVENT TAMPER EVENT" || DataFieldName == "TRANSACTION TAMP EVENT"))
                                        {
                                            DataFieldName = "Event_Code";
                                        }
                                        ////obsis = obsis.Remove(2, 1);
                                        if (DataFieldName == "Event_Code")
                                        {
                                            if (vl == "81" || vl == "889" || vl == "891" || vl == "217" || vl == "301" || vl == "23" || vl == "21" || vl == "201" || vl == "209" || vl == "211" || vl == "212" || vl == "213" || vl == "214" || vl == "215" || vl == "205" || vl == "251" || vl == "253" || vl == "69" || vl == "203" || vl == "207" || vl == "51" || vl == "154" || vl == "151" || vl == "152" || vl == "127" || vl == "182" || vl == "153" || vl == "155" || vl == "156" || vl == "157" || vl == "158" || vl == "159" || vl == "160" || vl == "161" || vl == "162" || vl == "163" || vl == "164" || vl == "165" || vl == "166" || vl == "214" || vl == "213" || vl == "51" || vl == "53" || vl == "55" || vl == "57" || vl == "59" || vl == "61" || vl == "63" || vl == "65" || vl == "67" || vl == "1" || vl == "3" || vl == "5" || vl == "7" || vl == "9" || vl == "11")
                                            {
                                                string sat = "Occurrence";
                                                string coll = "Event_Status";
                                                string et = "";
                                                string colll = "Event Type";
                                                if (vl == "209")
                                                {

                                                    et = "Plug in Communication";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "889")
                                                {

                                                    et = "Temperature-Rise";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "891")
                                                {

                                                    et = "ESD";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "211")
                                                {
                                                    // et = "Load Disconnected";
                                                    //  et = "Configuration Change";
                                                    et = "Post-Paid Mode";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "212")
                                                {
                                                    // et = "Load Disconnected";
                                                    //  et = "Configuration Change";
                                                    et = "Pre-Paid Mode";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + sat));
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "213")
                                                {
                                                    // et = "Load Disconnected";
                                                    // et = "Configuration Change";
                                                    et = "Forwarded Mode";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + sat));
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "214")
                                                {
                                                    // et = "Load Disconnected";
                                                    //   et = "Configuration Change";
                                                    et = "Import Export Mode";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + sat));
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "215")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "Overload";
                                                    //  sat = "Import Export Mode";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + sat));
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "301")
                                                {

                                                    et = "Load switch status Disconnected";
                                                    string sql = "UPDATE  Event_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    string sa = "Occurrence";
                                                    sql = "UPDATE  Event_tamper SET [" + coll + "] =('" + sa + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + sat));
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sa));
                                                }
                                                if (vl == "23")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "Voltage In Neutral";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "217")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "Two phase In";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "205")
                                                {
                                                    // et = "Very Low PF";
                                                    et = "Very Low PF";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "21")
                                                {
                                                    // et = "Very Low PF";
                                                    et = "Phase Sequence reversal";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "81")
                                                {

                                                    et = "Current-Mismatch";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "53")
                                                {
                                                    //////
                                                    //et = "Phase-Y CT Reverse";
                                                    //string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "_" + et));
                                                    //sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "_" + sat));
                                                    /////
                                                    et = "Phase-Y CT Reverse";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "55")
                                                {

                                                    //et = "Phase-B CT Reverse";
                                                    //string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "_" + et));
                                                    //sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "_" + sat));
                                                    et = "Phase-B CT Reverse";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "57")
                                                {

                                                    //et = "Phase-R CT Open";
                                                    //string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "_" + et));
                                                    //sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "_" + sat));
                                                    et = "Phase-R CT Open";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "59")
                                                {

                                                    //et = "Phase-Y CT Open";
                                                    //string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "_" + et));
                                                    //sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    //cmd = new OleDbCommand(sql, con);
                                                    //cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "_" + sat));
                                                    et = "Phase-Y CT Open";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "61")
                                                {



                                                    et = "Phase-B CT Open";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "63")
                                                {


                                                    et = "Current Unbalance";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "65")
                                                {


                                                    et = "CT Bypass";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "67")
                                                {


                                                    et = "Over Current";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "1")
                                                {


                                                    et = "R-Phase-VT Link Missing";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "3")
                                                {

                                                    et = "Y-Phase-VT Link Missing";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "5")
                                                {


                                                    et = "B-Phase-VT Link Missing";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "7")
                                                {


                                                    et = "Over Voltage";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "9")
                                                {


                                                    et = "Low Voltage";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "11")
                                                {


                                                    et = "Voltage Unbalance";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "69")
                                                {


                                                    et = "Earth";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "251")
                                                {
                                                    //  et = "Meter CoverOPEN";
                                                    et = "Meter Cover Open";
                                                    string sql = "UPDATE  NonRollOver_tamp SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  NonRollOver_tamp SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "253")
                                                {
                                                    //  et = "Meter CoverOPEN";
                                                    et = "Swtich Weld";
                                                    string sql = "UPDATE  NonRollOver_tamp SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  NonRollOver_tamp SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "154")
                                                {
                                                    //et = "Single Action Schedule";
                                                    et = "Single Action Schedule";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "153")
                                                {
                                                    //et = "Profile Capture Period";
                                                    et = "Profile Capture Period";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "152")
                                                {
                                                    // et = "Demand Integration Period";
                                                    et = "Demand Integration Period";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "151")
                                                {
                                                    //  et = "Real Time Clock";
                                                    et = "Real Time Clock";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "127")
                                                {
                                                    //  et = "Real Time Clock";
                                                    et = "Single action schedule for Instant Push";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "182")
                                                {
                                                    //  et = "Real Time Clock";
                                                    et = "Passive Relay time";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "155")
                                                {

                                                    // et = "Activity Calender";
                                                    et = "Activity Calender";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                ////if (vl == "213")
                                                ////{
                                                ////    // et = "Activity Calender";
                                                ////    et = "Uni-directional";
                                                ////    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                ////    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                ////    cmd = new OleDbCommand(sql, con);
                                                ////    cmd.ExecuteScalar();
                                                ////    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                ////    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                ////    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                ////    cmd = new OleDbCommand(sql, con);
                                                ////    cmd.ExecuteScalar();
                                                ////    File.AppendAllText(TextfileName, ",");
                                                ////    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                ////}
                                                ////if (vl == "214")
                                                ////{
                                                ////    // et = "Activity Calender";
                                                ////    et = "Bi-directional";
                                                ////    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                ////    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                ////    cmd = new OleDbCommand(sql, con);
                                                ////    cmd.ExecuteScalar();
                                                ////    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                ////    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                ////    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                ////    cmd = new OleDbCommand(sql, con);
                                                ////    cmd.ExecuteScalar();
                                                ////    File.AppendAllText(TextfileName, ",");
                                                ////    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                ////}
                                                if (vl == "157")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "New Firmware activated";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();

                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "158")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "Load Limit(kW) set";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "159")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "Load Limit Function Enabled";
                                                    sat = "Occurrence";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "160")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "Load Limit Function Disabled";
                                                    sat = "Occurrence";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "161")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "LLS secret (MR) change";
                                                    sat = "Occurrence";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "162")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "HLS Key (US) change";
                                                    sat = "Occurrence";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "163")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "HLS Key (FW) change";
                                                    sat = "Occurrence";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "164")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "Global Key (EK/AK) change";
                                                    sat = "Occurrence";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "165")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "ESWF change";
                                                    sat = "Occurrence";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "166")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "MRI Reset";
                                                    sat = "Occurrence";
                                                    string sql = "UPDATE  transction_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  transction_tamper SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }


                                                else if (vl == "51")
                                                {


                                                    et = "Phase-R CT Reverse";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                else if (vl == "201")
                                                {

                                                    et = "Magnet";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                else if (vl == "203")
                                                {

                                                    et = "Neutral Disturbance";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                else if (vl == "207")
                                                {

                                                    et = "Neutral Missing";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                //    string sql = "UPDATE Instant LoadSuervay [" + DataFieldName + "] =('" + vl + "'), [LS_Index] =(" + lsind + ")  WHERE [Index]=(" + Indx + ")";

                                            }
                                            else if (vl == "890" || vl == "82" || vl == "892" || vl == "218" || vl == "210" || vl == "302" || vl == "22" || vl == "24" || vl == "202" || vl == "302" || vl == "70" || vl == "204" || vl == "216" || vl == "208" || vl == "302" || vl == "206" || vl == "52" || vl == "54" || vl == "56" || vl == "58" || vl == "60" || vl == "62" || vl == "64" || vl == "66" || vl == "68" || vl == "2" || vl == "4" || vl == "6" || vl == "8" || vl == "10" || vl == "12")
                                            {
                                                string sat = "Restoration";
                                                string coll = "Event_Status";
                                                string et = "";
                                                string colll = "Event Type";
                                                if (vl == "24")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "Voltage In Neutral";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "218")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "Two phase In";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "302")
                                                {
                                                    // et = "Activity Calender";
                                                    et = "Load switch status Connected";
                                                    string sa = "Occurrence";
                                                    string sql = "UPDATE  Event_tamper SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Event_tamper SET [" + coll + "] =('" + sa + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sa));
                                                }
                                                if (vl == "22")
                                                {
                                                    // et = "Very Low PF";
                                                    et = "Phase Sequence reversal";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "210")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "Plug in Communication";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "890")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "Temperature-Rise";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "892")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "ESD";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "206")
                                                {

                                                    et = "Very Low PF";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "54")
                                                {


                                                    et = "Phase-Y CT Reverse";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "82")
                                                {


                                                    et = "Current-Mismatch";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "56")
                                                {


                                                    et = "Phase-B CT Reverse";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "58")
                                                {

                                                    et = "Phase-R CT Open";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "60")
                                                {


                                                    et = "Phase-Y CT Open";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "62")
                                                {


                                                    et = "Phase-B CT Open";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "64")
                                                {


                                                    et = "Current Unbalance";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "66")
                                                {


                                                    et = "CT Bypass";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "68")
                                                {


                                                    et = "Over Current";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "216")
                                                {
                                                    // et = "Load Disconnected";
                                                    et = "Overload";
                                                    //  sat = "Import Export Mode";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    //File.AppendAllText(TextfileName, (colll + "#" + sat));
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "2")
                                                {


                                                    et = "R-Phase-VT Link Missing";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "4")
                                                {


                                                    et = "Y-Phase-VT Link Missing";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "6")
                                                {

                                                    et = "B-Phase-VT Link Missing";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "8")
                                                {


                                                    et = "Over Voltage";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "10")
                                                {


                                                    et = "Low Voltage";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "12")
                                                {


                                                    et = "Voltage Unbalance";
                                                    string sql = "UPDATE  Voltage_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Voltage_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                if (vl == "70")
                                                {

                                                    et = "Earth";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                else if (vl == "202")
                                                {

                                                    et = "Magnet";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                else if (vl == "52")
                                                {


                                                    et = "Phase-R CT Reverse";
                                                    string sql = "UPDATE  Current_Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Current_Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                else if (vl == "204")
                                                {

                                                    et = "Neutral Disturbance";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    cmd.ExecuteScalar();
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }
                                                else if (vl == "208")
                                                {

                                                    et = "Neutral Missing";
                                                    string sql = "UPDATE  Temper_statusSort SET [" + colll + "] =('" + et + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (colll + "#" + et));
                                                    sql = "UPDATE  Temper_statusSort SET [" + coll + "] =('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, (coll + "#" + sat));
                                                }

                                            }
                                        }
                                        if (DataFieldName != "" && (vl != "NA" || vl == ""))
                                        {
                                            if (DataFieldName == "Event_Code")
                                            {
                                                File.AppendAllText(TextfileName, ",");
                                            }
                                            if (tamptype == "transevent")
                                            {
                                                string sql1 = "UPDATE  transction_tamper SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                cmd = new OleDbCommand(sql1, con);
                                                cmd.ExecuteScalar();
                                                File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                            }
                                            else
                                            {
                                                if (logtype == "eventtamp")
                                                {
                                                    string sql1 = "UPDATE  Event_tamper SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql1, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                                }
                                                else if (logtype == "Other")
                                                {
                                                    TimeSpan tt;
                                                    int s = 0;
                                                    if (DataFieldName == "Real Time Clock (Date and Time)")
                                                    {
                                                        if (vl.Length == 19)
                                                        {
                                                            Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                            Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                            Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                            Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                            Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                            Int32 sec = Convert.ToInt32(vl.Substring(17, 2).ToString());
                                                            tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                            s = (int)tt.TotalSeconds;
                                                            string sqll = "UPDATE  Temper_statusSort SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                            cmd = new OleDbCommand(sqll, con);

                                                            cmd.ExecuteScalar();
                                                        }
                                                        else
                                                        {
                                                            Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                            Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                            Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                            Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                            Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                            Int32 sec = 0;
                                                            tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                            s = (int)tt.TotalSeconds;
                                                            string sqll = "UPDATE  Temper_statusSort SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                            cmd = new OleDbCommand(sqll, con);

                                                            cmd.ExecuteScalar();
                                                        }
                                                        File.AppendAllText(TextfileName, ("Timesec" + "#" + s));
                                                        File.AppendAllText(TextfileName, ",");
                                                    }
                                                    //    string sql = "UPDATE Instant LoadSuervay [" + DataFieldName + "] =('" + vl + "'), [LS_Index] =(" + lsind + ")  WHERE [Index]=(" + Indx + ")";
                                                    string sql1 = "UPDATE  Temper_statusSort SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql1, con);
                                                    cmd.ExecuteScalar();


                                                    File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                                }
                                                else if (logtype == "Voltage")
                                                {
                                                    TimeSpan tt;
                                                    int s = 0;
                                                    if (DataFieldName == "Real Time Clock (Date and Time)")
                                                    {
                                                        if (vl.Length == 19)
                                                        {
                                                            Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                            Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                            Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                            Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                            Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                            Int32 sec = Convert.ToInt32(vl.Substring(17, 2).ToString());
                                                            tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                            s = (int)tt.TotalSeconds;
                                                            string sqll = "UPDATE  Voltage_Temper_statusSort SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                            cmd = new OleDbCommand(sqll, con);

                                                            cmd.ExecuteScalar();
                                                        }
                                                        else
                                                        {
                                                            Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                            Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                            Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                            Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                            Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                            Int32 sec = 0;
                                                            tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                            s = (int)tt.TotalSeconds;
                                                            string sqll = "UPDATE  Voltage_Temper_statusSort SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                            cmd = new OleDbCommand(sqll, con);

                                                            cmd.ExecuteScalar();
                                                        }
                                                        File.AppendAllText(TextfileName, ("Timesec" + "#" + s));
                                                        File.AppendAllText(TextfileName, ",");
                                                    }
                                                    string sql1 = "UPDATE  Voltage_Temper_statusSort SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql1, con);
                                                    cmd.ExecuteScalar();

                                                    File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                                }
                                                else if (logtype == "Current")
                                                {
                                                    TimeSpan tt;
                                                    int s = 0;
                                                    if (DataFieldName == "Real Time Clock (Date and Time)")
                                                    {
                                                        if (vl.Length == 19)
                                                        {
                                                            Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                            Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                            Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                            Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                            Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                            Int32 sec = Convert.ToInt32(vl.Substring(17, 2).ToString());
                                                            tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                            s = (int)tt.TotalSeconds;
                                                            string sqll = "UPDATE  Current_Temper_statusSort SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                            cmd = new OleDbCommand(sqll, con);

                                                            cmd.ExecuteScalar();
                                                        }
                                                        else
                                                        {
                                                            Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                            Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                            Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                            Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                            Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                            Int32 sec = 0;
                                                            tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                            s = (int)tt.TotalSeconds;
                                                            string sqll = "UPDATE  Current_Temper_statusSort SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                            cmd = new OleDbCommand(sqll, con);

                                                            cmd.ExecuteScalar();
                                                        }
                                                        File.AppendAllText(TextfileName, ("Timesec" + "#" + s));
                                                        File.AppendAllText(TextfileName, ",");
                                                    }
                                                    string sql1 = "UPDATE  Current_Temper_statusSort SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql1, con);
                                                    cmd.ExecuteScalar();

                                                    File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                                }
                                                else if (logtype == "NONROLLOVER")
                                                {
                                                    string sql1 = "UPDATE  NonRollOver_tamp SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sql1, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                                }
                                                // File.AppendAllText(TextfileName, (DataFieldName + "_" + vl));
                                            }
                                        }
                                        chh++;




                                        // if (chh == 6)
                                        if (chh == hisss)
                                        {
                                            hislenn = hislenn - hisss;
                                            if ((hislenn) >= hisss)
                                            {

                                                if (tamptype == "transevent")
                                                {
                                                    BillIndextran++;
                                                    srr++;
                                                    chh = 0;
                                                    string IndexValue = "INSERT INTO transction_tamper ([Power Factor],[Index],[Temper_index]) VALUES('" + srr + "'," + Indx + "," + BillIndextran + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    cmd.ExecuteScalar();
                                                    File.AppendAllText(TextfileName, ",");
                                                    File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));
                                                }
                                                else
                                                {
                                                    BillIndex++;
                                                    chh = 0;
                                                    if (logtype == "Other")
                                                    {
                                                        string IndexValue = "INSERT INTO Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        cmd.ExecuteScalar();
                                                        File.AppendAllText(TextfileName, ",");
                                                        File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));
                                                    }
                                                    else if (logtype == "Voltage")
                                                    {
                                                        string IndexValue = "INSERT INTO Voltage_Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        cmd.ExecuteScalar();
                                                        File.AppendAllText(TextfileName, ",");
                                                        File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));
                                                    }
                                                    else if (logtype == "eventtamp")
                                                    {
                                                        BillIndextran++;
                                                        srr++;
                                                        chh = 0;
                                                        string IndexValue = "INSERT INTO Event_tamper ([Power Factor],[Index],[Temper_index]) VALUES('" + srr + "'," + Indx + "," + BillIndextran + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        cmd.ExecuteScalar();
                                                        File.AppendAllText(TextfileName, ",");
                                                        File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));
                                                    }
                                                    else if (logtype == "Current")
                                                    {
                                                        string IndexValue = "INSERT INTO Current_Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        cmd.ExecuteScalar();
                                                        File.AppendAllText(TextfileName, ",");
                                                        File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));
                                                    }
                                                    else if (logtype == "NONROLLOVER")
                                                    {
                                                        string IndexValue = "INSERT INTO NonRollOver_tamp ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        cmd.ExecuteScalar();
                                                        File.AppendAllText(TextfileName, ",");
                                                        File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));
                                                    }
                                                }
                                            }
                                            else
                                            {
                                                chh = 0;
                                            }
                                        }

                                    }
                                }
                                catch (Exception o)
                                {
                                    vl = "NA";
                                    //if (tamptype == "transevent")
                                    //{
                                    //    string sql1 = "UPDATE  transction_tamper SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndextran + ")";
                                    //    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                    //    cmd = new OleDbCommand(sql1, con);
                                    //    cmd.ExecuteScalar();
                                    //    File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                    //}
                                    //else if (logtype == "NONROLLOVER")
                                    //{
                                    //    string sql1 = "UPDATE  NonRollOver_tamp SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                    //    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                    //    cmd = new OleDbCommand(sql1, con);
                                    //    cmd.ExecuteScalar();
                                    //    File.AppendAllText(TextfileName, (DataFieldName + "#" + vl));
                                    //}
                                    //else if (logtype == "Current")
                                    //{
                                    //    string sqll = "UPDATE  Current_Temper_statusSort SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                    //    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                    //    cmd = new OleDbCommand(sqll, con);

                                    //    cmd.ExecuteScalar();
                                    //}
                                    //else if (logtype == "Voltage")
                                    //{
                                    //    string sqll = "UPDATE  Voltage_Temper_statusSort SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                    //    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                    //    cmd = new OleDbCommand(sqll, con);

                                    //    cmd.ExecuteScalar();
                                    //}
                                    //else if (logtype == "Other")
                                    //{
                                    //    string sqll = "UPDATE  Temper_statusSort SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temper_index] = (" + BillIndex + ")";
                                    //    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                    //    cmd = new OleDbCommand(sqll, con);

                                    //    cmd.ExecuteScalar();
                                    //}
                                }

                            }
                            if (obsiscodedatafilename == "TRANSACTION TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "TRANSACTION TAMPER End");
                            }
                            if (obsiscodedatafilename == "OTHER TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "OTHER TAMPER End");
                            }
                            if (obsiscodedatafilename == "EVENT TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "EVENT TAMPER End");
                            }
                            else if (obsiscodedatafilename == "VOLTAGE TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "VOLTAGE TAMPER End");
                            }
                            else if (obsiscodedatafilename == "CURRENT TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "CURRENT TAMPER End");
                            }
                            else if (obsiscodedatafilename == "NONROLLOVER TAMPER LOG")
                            {
                                File.AppendAllText(TextfileName, "\r\n");
                                File.AppendAllText(TextfileName, "NONROLLOVER TAMPER  End");
                            }
                            //  obsisarrayup = new string[0];
                            powerlogprofile = new string[0];
                            //     powerlogprofilesclr = new string[0];

                        }
                        if (obsiscodedatafilename == "BILLING PROFILE Import")
                        {
                            if (Buffer7.Length > 1)
                            {
                                Int32 t = 0;
                                for (int i = 0; i < Buffer7.Length; i++)
                                {
                                    Array.Resize(ref billprofile, billprofile.Length + 1);
                                    billprofile[billprofile.Length - 1] = obsisarray[t] + "_" + Buffer7[i];
                                    t++;
                                    if (t == hisss)
                                    {
                                        t = 0;
                                    }
                                }
                            }
                            exportdata = false;
                        }
                        if (obsiscodedatafilename == "BILLING PROFILE Export")
                        {
                            if (Buffer7.Length > 1)
                            {
                                hisss = obsisarray.Length;
                                Int32 t = 0;
                                for (int i = 0; i < Buffer7.Length; i++)
                                {
                                    Array.Resize(ref billprofile, billprofile.Length + 1);
                                    billprofile[billprofile.Length - 1] = obsisarray[t] + "_" + Buffer7[i];
                                    t++;
                                    if (t == hisss)
                                    {
                                        t = 0;
                                    }
                                }
                            }
                            exportdata = true;
                        }
                        if (obsiscodedatafilename == "BILLING SCALER Import")
                        {
                            if (Buffer7.Length > 1)
                            {
                                for (int i = 0; i < obsisarray.Length; i++)
                                {
                                    Array.Resize(ref billprofilesclr, billprofilesclr.Length + 1);
                                    billprofilesclr[billprofilesclr.Length - 1] = obsisarray[i] + "_" + Buffer7[i];
                                    Array.Resize(ref obsisarrayup, obsisarrayup.Length + 1);
                                    obsisarrayup[obsisarrayup.Length - 1] = obsisarray[i].Remove(0, 4);
                                }
                            }

                        }
                        if (obsiscodedatafilename == "BILLING SCALER Export")
                        {
                            if (Buffer7.Length > 1)
                            {
                                obsisarrayup = new string[0];
                                for (int i = 0; i < obsisarray.Length; i++)
                                {
                                    Array.Resize(ref billprofilesclr, billprofilesclr.Length + 1);
                                    billprofilesclr[billprofilesclr.Length - 1] = obsisarray[i] + "_" + Buffer7[i];
                                    Array.Resize(ref obsisarrayup, obsisarrayup.Length + 1);
                                    obsisarrayup[obsisarrayup.Length - 1] = obsisarray[i].Remove(0, 4);
                                }
                            }


                        }
                        instt = new string[0];
                        vl = "";
                        if (billprofilesclr.Length != 0 && billprofile.Length != 0 && exportdata == false)
                        {



                            string IndexValue = "Select Max(Temp_Index) from Billing_Profile";

                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }

                            string his = "Present";
                            int ii = 0;
                            IndexValue = "INSERT INTO Billing_Profile ([Index],[Temp_Index],[History]) VALUES(" + Indx + "," + BillIndex + ",'" + his + "')";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            Int32 hislenn = billprofile.Length;
                            for (int t = 0; t < billprofile.Length; t++)
                            {
                                try
                                {

                                    instt = billprofile[t].Split('_');

                                    if (obsisarray.Length == billprofilesclr.Length)
                                    {
                                        string chinst = instt[0].Remove(0, 4);
                                        indd = Array.IndexOf(obsisarrayup, chinst);
                                        vl = instt[1];
                                        if (indd != -1)
                                        {
                                            if (!vl.Contains(":"))
                                            {
                                                vl = pointt(Buffer7[indd], vl);
                                            }
                                        }
                                    }

                                    if (obsiscodedatafilename != "")
                                    {
                                        string obsis = instt[0].Replace('.', ' ');
                                        obsis = obsis.Remove(0, 2);
                                        obsiatt = obsis.Substring(0, 2);
                                        obsis = obsis.Remove(0, 2);
                                        obsis = obsis.Substring(0, 2) + obsis.Substring(3, 2) + obsis.Substring(6, 2) + obsis.Substring(9, 2) + obsis.Substring(12, 2) + obsis.Substring(15, 2);
                                        ObisCode(obsis);
                                        DataFieldName = data;
                                        if (DataFieldName == "Total power on time")
                                        {
                                            vl = vl;
                                            if (vl != "")
                                            {
                                                int hrmin1 = Int32.Parse(vl);


                                                int Hr1 = hrmin1 / 60;
                                                string Hr2 = Hr1.ToString();
                                                if (Hr2.Length == 1)
                                                {
                                                    Hr2 = "0" + Hr2;
                                                }

                                                int Minte = hrmin1 % 60;
                                                string mmiinn = Minte.ToString();
                                                if (mmiinn.Length == 1)
                                                {
                                                    mmiinn = "0" + mmiinn;
                                                }
                                                vl = (Hr2) + " : " + (mmiinn) + " ";
                                            }
                                        }

                                        ObisCodeunit(DataFieldName);
                                        if (data == "")
                                        {
                                            vl = vl;
                                        }
                                        else
                                        {
                                            vl = vl + "   " + data;
                                        }
                                        if (DataFieldName != "")
                                        {
                                            TimeSpan tt;
                                            int s;
                                            if (DataFieldName == "Billing Date")
                                            {
                                                if (vl.Length == 19)
                                                {
                                                    Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                    Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                    Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                    Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                    Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                    Int32 sec = Convert.ToInt32(vl.Substring(17, 2).ToString());

                                                    tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                    s = (int)tt.TotalSeconds;
                                                    string sqll = "UPDATE  Billing_Profile SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sqll, con);

                                                    cmd.ExecuteScalar();
                                                }
                                                else
                                                {
                                                    Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                    Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                    Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                    Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                    Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                    Int32 sec = 0;
                                                    tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                    s = (int)tt.TotalSeconds;
                                                    string sqll = "UPDATE  Billing_Profile SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sqll, con);

                                                    cmd.ExecuteScalar();
                                                }
                                            }
                                            //if(DataFieldName=="Reset Mode")
                                            //{
                                            //    vl
                                            //}
                                            string sql = "UPDATE  Billing_Profile SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";

                                            cmd = new OleDbCommand(sql, con);

                                            cmd.ExecuteScalar();

                                        }
                                        chh++;
                                        if (chh == hisss)
                                        {
                                            hislenn = hislenn - hisss;
                                            if ((hislenn) >= hisss)
                                            {

                                                ii++;
                                                string gg = "H" + ii.ToString();
                                                BillIndex++;
                                                chh = 0;
                                                IndexValue = "INSERT INTO Billing_Profile ([Index],[Temp_Index],[History]) VALUES(" + Indx + "," + BillIndex + ",'" + gg + "')";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                cmd.ExecuteScalar();


                                                ii = ii - 1;


                                            }
                                            else
                                            {
                                                chh = 0;
                                            }
                                        }

                                    }

                                }
                                catch (Exception o)
                                {
                                    vl = "NA";
                                    string sql = "UPDATE  Billing_Profile SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                    cmd = new OleDbCommand(sql, con);
                                    cmd.ExecuteScalar();
                                    chh++;

                                }

                                string sqlll = "UPDATE  GeneralTbl SET [ResetCount] =('" + ii + "') WHERE [Index]=(" + Indx + ")";

                                cmd = new OleDbCommand(sqlll, con);
                                cmd.ExecuteScalar();
                            }

                            billprofilesclr = new string[0];
                            billprofile = new string[0];
                            obsisarrayup = new string[0];
                            Buffer1 = new string[0];
                            Buffer7 = new string[0];
                            Buffer8 = new string[0];
                            obsisarray = new string[0];
                        }
                        instt = new string[0];
                        vl = "";
                        if (billprofilesclr.Length != 0 && billprofile.Length != 0 && exportdata == true)
                        {




                            string IndexValue = "Select Max(Temp_Index) from Billing_Profile_Export";

                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }

                            string his = "Present";
                            int ii = 0;
                            IndexValue = "INSERT INTO Billing_Profile_Export ([Index],[Temp_Index],[History]) VALUES(" + Indx + "," + BillIndex + ",'" + his + "')";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            Int32 hislenn = billprofile.Length;
                            for (int t = 0; t < billprofile.Length; t++)
                            {
                                try
                                {

                                    instt = billprofile[t].Split('_');

                                    if (obsisarray.Length == billprofilesclr.Length)
                                    {
                                        string chinst = instt[0].Remove(0, 4);
                                        indd = Array.IndexOf(obsisarrayup, chinst);
                                        vl = instt[1];
                                        if (indd != -1)
                                        {
                                            if (!vl.Contains(":"))
                                            {
                                                vl = pointt(Buffer7[indd], vl);
                                            }
                                        }
                                    }
                                    //ObisCodeunit(DataFieldName);
                                    //if (data == "")
                                    //{
                                    //    vl = vl;
                                    //}
                                    //else
                                    //{
                                    //    vl = vl + "   " + data;
                                    //}
                                    if (obsiscodedatafilename != "")
                                    {
                                        string obsis = instt[0].Replace('.', ' ');
                                        obsis = obsis.Remove(0, 2);
                                        obsiatt = obsis.Substring(0, 2);
                                        obsis = obsis.Remove(0, 2);
                                        obsis = obsis.Substring(0, 2) + obsis.Substring(3, 2) + obsis.Substring(6, 2) + obsis.Substring(9, 2) + obsis.Substring(12, 2) + obsis.Substring(15, 2);
                                        ObisCode(obsis);
                                        DataFieldName = data;
                                        if (DataFieldName == "Total power on time")
                                        {
                                            vl = vl;
                                            if (vl != "")
                                            {
                                                int hrmin1 = Int32.Parse(vl);


                                                int Hr1 = hrmin1 / 60;
                                                string Hr2 = Hr1.ToString();
                                                if (Hr2.Length == 1)
                                                {
                                                    Hr2 = "0" + Hr2;
                                                }

                                                int Minte = hrmin1 % 60;
                                                string mmiinn = Minte.ToString();
                                                if (mmiinn.Length == 1)
                                                {
                                                    mmiinn = "0" + mmiinn;
                                                }
                                                vl = (Hr2) + " : " + (mmiinn) + " ";
                                            }
                                        }

                                        ObisCodeunit(DataFieldName);
                                        if (data == "")
                                        {
                                            vl = vl;
                                        }
                                        else
                                        {
                                            vl = vl + "   " + data;
                                        }
                                        if (DataFieldName != "")
                                        {
                                            TimeSpan tt;
                                            int s;
                                            if (DataFieldName == "Billing Date")
                                            {
                                                if (vl.Length == 19)
                                                {
                                                    Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                    Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                    Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                    Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                    Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                    Int32 sec = Convert.ToInt32(vl.Substring(17, 2).ToString());

                                                    tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                    s = (int)tt.TotalSeconds;
                                                    string sqll = "UPDATE  Billing_Profile_Export SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [History] = ('" + his + "')";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sqll, con);

                                                    cmd.ExecuteScalar();
                                                }
                                                else
                                                {
                                                    Int32 yr = Convert.ToInt32(vl.Substring(6, 4).ToString());
                                                    Int32 mn = Convert.ToInt32(vl.Substring(3, 2).ToString());
                                                    Int32 day = Convert.ToInt32(vl.Substring(0, 2).ToString());
                                                    Int32 hh = Convert.ToInt32(vl.Substring(11, 2).ToString());
                                                    Int32 min = Convert.ToInt32(vl.Substring(14, 2).ToString());
                                                    Int32 sec = 0;
                                                    tt = new DateTime(yr, mn, day, hh, min, sec) - new DateTime(2000, 1, 1, 0, 0, 0);
                                                    s = (int)tt.TotalSeconds;
                                                    string sqll = "UPDATE  Billing_Profile_Export SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [History] = ('" + his + "')";
                                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                                    cmd = new OleDbCommand(sqll, con);

                                                    cmd.ExecuteScalar();
                                                }
                                            }

                                            string sql = "UPDATE  Billing_Profile_Export SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [History] = ('" + his + "')";

                                            cmd = new OleDbCommand(sql, con);

                                            cmd.ExecuteScalar();

                                        }
                                        chh++;
                                        if (chh == hisss)
                                        {
                                            hislenn = hislenn - hisss;
                                            if ((hislenn) >= hisss)
                                            {

                                                ii++;
                                                string gg = "H" + ii.ToString();
                                                his = gg;
                                                BillIndex++;
                                                chh = 0;
                                                IndexValue = "INSERT INTO Billing_Profile_Export ([Index],[Temp_Index],[History]) VALUES(" + Indx + "," + BillIndex + ",'" + gg + "')";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                cmd.ExecuteScalar();



                                                ii = ii - 1;

                                            }
                                            else
                                            {
                                                chh = 0;
                                            }
                                        }

                                    }

                                }
                                catch (Exception o)
                                {
                                    vl = "NA";
                                    string sql = "UPDATE  Billing_Profile_Export SET [" + DataFieldName + "] =('" + vl + "') WHERE [Index]=(" + Indx + ") and [History] = ('" + his + "')";
                                    // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                    cmd = new OleDbCommand(sql, con);
                                    cmd.ExecuteScalar();
                                    chh++;

                                }
                                string sqlll = "UPDATE  GeneralTbl SET [ResetCount] =('" + ii + "') WHERE [Index]=(" + Indx + ")";

                                cmd = new OleDbCommand(sqlll, con);
                                cmd.ExecuteScalar();

                            }


                            billprofilesclr = new string[0];
                            billprofile = new string[0];
                            obsisarrayup = new string[0];
                            Buffer1 = new string[0];
                            Buffer7 = new string[0];
                            Buffer8 = new string[0];
                            obsisarray = new string[0];
                        }
                        Buffer1 = new string[0];
                        Buffer7 = new string[0];
                        Buffer8 = new string[0];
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
                            Int32 stat = Convert.ToInt32(obsisdata.Substring(obslen, 2), 16);
                            string nm = (Convert.ToChar(stat)).ToString();
                            dataAscii = dataAscii + nm;
                            obslen = obslen + 2;
                        }
                        //   rw++;
                        // col++;
                        //NwSheet.Cells[rw, col] = "Status";
                        //NwSheet.Cells[rw, col + 1] = dataAscii;
                    }
                    if (clid == "7")
                    {

                    }
                    //if (clid == "22")
                    //{
                    //    if (billdt != true)
                    //    {
                    //        Int32 lenn = 0;
                    //        //  for (int ll = 0; ll < oblnn; )
                    //        //  {
                    //        //  obsisdata = obsisdata.Remove(0, 4);
                    //        File.AppendAllText(TextfileName, "\r\n");
                    //        File.AppendAllText(TextfileName, "Bill date" + "\r\n");
                    //        obsisdata = obsisdata.Remove(0, 8);
                    //        //  File.AppendAllText(TextfileName, ",");
                    //        string fullbilldate = "";
                    //        if (obsisdata.Length > 0)
                    //        {
                    //            dtypeobsis = obsisdata.Substring(lenn, 2);
                    //            DataType(dtypeobsis);
                    //            dtatype(obsisdata, obsiscode);
                    //            //  Array.Resize(ref Buffer1, Buffer1.Length + 1);
                    //            // Buffer1[Buffer1.Length - 1] = FieldData;
                    //            string time = FieldData;
                    //            //ll = ll + 1;

                    //            obsisdata = obsisdata.Remove(0, 12);
                    //            dtypeobsis = obsisdata.Substring(0, 2);
                    //            DataType(dtypeobsis);
                    //            dtatype(obsisdata, obsiscode);
                    //            // Array.Resize(ref todarray, todarray.Length + 1);
                    //            // todarray[todarray.Length - 1] = FieldData;
                    //            string date1 = FieldData.Substring(8, 2);
                    //            string date = (Int32.Parse(date1, NumberStyles.HexNumber)).ToString();
                    //            if (date.Length == 1)
                    //            {
                    //                date = "0" + date;

                    //            }
                    //            string hourr = (Int32.Parse(time.Substring(2, 2), NumberStyles.HexNumber)).ToString();
                    //            if (hourr.Length == 1)
                    //            {
                    //                hourr = "0" + hourr;

                    //            }
                    //            string minn = (Int32.Parse(time.Substring(4, 2), NumberStyles.HexNumber)).ToString();
                    //            if (minn.Length == 1)
                    //            {
                    //                minn = "0" + minn;

                    //            }
                    //            //   ll = ll + 1;
                    //            //  obsisdata = obsisdata.Remove(lenn, obslen);
                    //            //   obsisdata = obsisdata.Remove(lenn, 20);
                    //            //  if (ll == oblnn)
                    //            //   {
                    //            //string IndexValue11 = "Select [Billing Type] from GeneralTbl WHERE [Index]=(" + Indx + ")";
                    //            //OleDbCommand cd1 = new OleDbCommand(IndexValue11, con);
                    //            //string min = (cd1.ExecuteScalar().ToString());
                    //            string min = "Every Month";
                    //            fullbilldate = date + " day of " + min + " at " + hourr + ":" + minn + " " + "hr";
                    //            string sql = "UPDATE  TransStatus SET [BILLDAY] =('" + date + "') WHERE [Index]=(" + Indx + ")";
                    //            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                    //            cmd = new OleDbCommand(sql, con);

                    //            cmd.ExecuteScalar();
                    //            sql = "UPDATE  GeneralTbl SET [New] =('" + fullbilldate + "') WHERE [Index]=(" + Indx + ")";
                    //            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                    //            cmd = new OleDbCommand(sql, con);

                    //            cmd.ExecuteScalar();
                    //            billdt = true;
                    //            if (obsisdata.Length > 0)
                    //            {

                    //            }
                    //            else
                    //            {

                    //            }

                    //            // }
                    //        }




                    //    }
                    //}
                    //if (clid == "20")
                    //{
                    //    //lastcheck//
                    //    string IndexValue = "Select Max(Temp_Index) from Active_Week";
                    //    // string IndexValue = "Select [Temp_Index] from Active_Week";
                    //    OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                    //    DataTable tempdtt1 = new DataTable();
                    //    tempdaa1.Fill(tempdtt1);
                    //    int BillIndex;
                    //    if (tempdtt1.Rows[0][0].ToString() != "")
                    //    {
                    //        int[] localIndexArray = new int[tempdtt1.Rows.Count];
                    //        for (int b = 0; b < tempdtt1.Rows.Count; b++)
                    //            localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                    //        BillIndex = 1;
                    //        if (localIndexArray.Length > 0)
                    //        {
                    //            Array.Sort(localIndexArray);
                    //            BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                    //        }
                    //    }
                    //    else
                    //    {
                    //        BillIndex = 1;
                    //    }
                    //    IndexValue = "INSERT INTO Active_Week ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                    //    cmd = new OleDbCommand(IndexValue, con);
                    //    cmd.ExecuteScalar();
                    //    // string query = "UPDATE Active_Week SET [week]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //    // cmd = new OleDbCommand(query, con);
                    //    int stweek = 0;
                    //    Int32 totweek = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                    //    obsisdata = obsisdata.Remove(0, 8);
                    //    //////
                    //    while (stweek < totweek)
                    //    {
                    //        int lennn = 0;
                    //        dtypeobsis = obsisdata.Substring(0, 2);
                    //        obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                    //        //    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                    //        lennn = obslen;
                    //        DataType(dtypeobsis);

                    //        dtatype(obsisdata, obsiscode);
                    //        obsisdata = obsisdata.Remove(0, 4);
                    //        if (clid == "20")
                    //        {
                    //            data = "Week";
                    //        }
                    //        // ConvertForAllData(data);
                    //        ConvertForAllDatatype(data);
                    //        data = "";
                    //        valueobsis = dataAscii;
                    //        dataAscii = dataAscii.Replace("\0", "");
                    //        string query = "UPDATE Active_Week SET [week]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //        cmd = new OleDbCommand(query, con);
                    //        cmd.ExecuteScalar();
                    //        dataAscii = "";
                    //        obsisdata = obsisdata.Remove(0, lennn * 2);
                    //        obsisdata = obsisdata.Remove(0, 2);
                    //        string mon, tues, wed, thru, fri, sat, sun;
                    //        if (obsisdata.Substring(0, 2) == "01")
                    //        {
                    //            mon = "1";
                    //            query = "UPDATE Active_Week SET [Monday]=('" + mon + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        else
                    //        {
                    //            mon = "0";
                    //            query = "UPDATE Active_Week SET [Monday]=('" + mon + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        if (obsisdata.Substring(0, 2) == "01")
                    //        {
                    //            tues = "1";
                    //            query = "UPDATE Active_Week SET [Tuesday]=('" + tues + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        else
                    //        {
                    //            tues = "0";
                    //            query = "UPDATE Active_Week SET [Tuesday]=('" + tues + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        if (obsisdata.Substring(0, 2) == "01")
                    //        {
                    //            wed = "1";
                    //            query = "UPDATE Active_Week SET [Wednesday]=('" + wed + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        else
                    //        {
                    //            wed = "0";
                    //            query = "UPDATE Active_Week SET [Wednesday]=('" + wed + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        if (obsisdata.Substring(0, 2) == "01")
                    //        {
                    //            thru = "1";
                    //            query = "UPDATE Active_Week SET [Thursday]=('" + thru + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        else
                    //        {
                    //            thru = "0";
                    //            query = "UPDATE Active_Week SET [Thursday]=('" + thru + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        if (obsisdata.Substring(0, 2) == "01")
                    //        {
                    //            fri = "1";
                    //            query = "UPDATE Active_Week SET [Friday]=('" + fri + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        else
                    //        {
                    //            fri = "0";
                    //            query = "UPDATE Active_Week SET [Friday]=('" + fri + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        if (obsisdata.Substring(0, 2) == "01")
                    //        {
                    //            sat = "1";
                    //            query = "UPDATE Active_Week SET [Saturday]=('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        else
                    //        {
                    //            sat = "0";
                    //            query = "UPDATE Active_Week SET [Saturday]=('" + sat + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            obsisdata = obsisdata.Remove(0, 4);
                    //        }
                    //        if (obsisdata.Substring(0, 2) == "01")
                    //        {
                    //            sun = "1";
                    //            query = "UPDATE Active_Week SET [Sunday]=('" + sun + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            if (obsisdata.Length > 4)
                    //            {
                    //                obsisdata = obsisdata.Remove(0, 6);
                    //            }
                    //            else
                    //            {
                    //                obsisdata = obsisdata.Remove(0, 2);
                    //            }
                    //        }
                    //        else
                    //        {
                    //            sun = "0";
                    //            query = "UPDATE Active_Week SET [Sunday]=('" + sun + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                    //            cmd = new OleDbCommand(query, con);
                    //            cmd.ExecuteScalar();
                    //            if (obsisdata.Length > 4)
                    //            {
                    //                obsisdata = obsisdata.Remove(0, 6);
                    //                BillIndex++;

                    //                IndexValue = "INSERT INTO Active_Week ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                    //                cmd = new OleDbCommand(IndexValue, con);
                    //                cmd.ExecuteScalar();
                    //            }
                    //            else
                    //            {
                    //                obsisdata = obsisdata.Remove(0, 2);
                    //            }
                    //        }
                    //        stweek++;
                    //    }



                    //}

                }
                if (atbyte == 5)
                {
                    //if (clid == "4")
                    //{
                    //    ObisCode(obb);
                    //    DataFieldName = data;
                    //    string dweek = "";
                    //    string ddhrsec = "";
                    //    string dtypeobsis = obsisdata.Substring(0, 2);
                    //    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                    //    if (dtpelen == 12)
                    //    {
                    //        //string 
                    //        string dyy = (Convert.ToInt32(obsisdata.Substring(4, 4), 16)).ToString();
                    //        if (dyy.Length == 1)
                    //        {
                    //            dyy = "0" + dyy;
                    //        }
                    //        if (dyy == "255")
                    //        {
                    //            dyy = "N/A";
                    //        }
                    //        string mn = (Convert.ToInt32(obsisdata.Substring(8, 2), 16)).ToString();
                    //        if (mn.Length == 1)
                    //        {
                    //            mn = "0" + mn;
                    //        }
                    //        string dmn = (Convert.ToInt32(obsisdata.Substring(10, 2), 16)).ToString();
                    //        if (dmn.Length == 1)
                    //        {
                    //            dmn = "0" + dmn;
                    //        }
                    //        if (dmn == "255")
                    //        {
                    //            dmn = "N/A";
                    //        }
                    //        if (obsisdata.Substring(12, 2) != "FF")
                    //        {
                    //            dweek = (Convert.ToInt32(obsisdata.Substring(12, 2), 16)).ToString();
                    //        }
                    //        else
                    //        {
                    //            dweek = "N/A";
                    //        }
                    //        string dhr = (Convert.ToInt32(obsisdata.Substring(14, 2), 16)).ToString();
                    //        if (dhr.Length == 1)
                    //        {
                    //            dhr = "0" + dhr;
                    //        }
                    //        if (dhr == "255")
                    //        {
                    //            dhr = "N/A";
                    //        }
                    //        string dmin = (Convert.ToInt32(obsisdata.Substring(16, 2), 16)).ToString();
                    //        if (dmin.Length == 1)
                    //        {
                    //            dmin = "0" + dmin;
                    //        }
                    //        if (dmin == "255")
                    //        {
                    //            dmin = "N/A";
                    //        }
                    //        string dsec = (Convert.ToInt32(obsisdata.Substring(18, 2), 16)).ToString();
                    //        if (dsec.Length == 1)
                    //        {
                    //            dsec = "0" + dsec;
                    //        }
                    //        if (dsec == "255")
                    //        {
                    //            dsec = "N/A";
                    //        }
                    //        if (obsisdata.Substring(20, 2) != "FF")
                    //        {
                    //            ddhrsec = (Convert.ToInt32(obsisdata.Substring(20, 2), 16)).ToString();

                    //        }
                    //        else
                    //        {
                    //            ddhrsec = "N/A";
                    //        }
                    //        Int32 highbyt = (Convert.ToInt32(obsisdata.Substring(22, 2), 16));
                    //        Int32 lowbyt = (Convert.ToInt32(obsisdata.Substring(24, 2), 16));
                    //        Int32 clsat = (Convert.ToInt32(obsisdata.Substring(26, 2), 16));

                    //        dataAscii = "(HH:MM:SS)" + dhr + ":" + dmin + ":" + dsec + ":" + "(Day,DD/MM/YY)" + dweek + "," + dyy + "/" + mn + "/" + dmn;
                    //    }

                    //}
                    //if (clid == "20")
                    //{


                    //    string IndexValue = "Select Max(Temp_Index) from Active_TODzones";
                    //    //  string IndexValue = "Select [Temp_Index] from Active_TODzones";
                    //    OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                    //    DataTable tempdtt1 = new DataTable();
                    //    tempdaa1.Fill(tempdtt1);
                    //    int BillIndex;
                    //    if (tempdtt1.Rows[0][0].ToString() != "")
                    //    {
                    //        int[] localIndexArray = new int[tempdtt1.Rows.Count];
                    //        for (int b = 0; b < tempdtt1.Rows.Count; b++)
                    //            localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                    //        BillIndex = 1;
                    //        if (localIndexArray.Length > 0)
                    //        {
                    //            Array.Sort(localIndexArray);
                    //            BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                    //        }
                    //    }
                    //    else
                    //    {
                    //        BillIndex = 1;
                    //    }
                    //    //IndexValue = "INSERT INTO Active_TODzones ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                    //    //cmd = new OleDbCommand(IndexValue, con);
                    //    //cmd.ExecuteScalar();
                    //    todarray = new string[0];
                    //    obslen = 4;
                    //    for (int h = 1; h <= 6; h++)
                    //    {
                    //        string vll = (obsisdata.Substring(obslen, 2));
                    //        if (vll == "00")
                    //        {
                    //            // vl = "0";
                    //        }
                    //        obb = obb + vll;
                    //        logicalnm = logicalnm + vll + ".";
                    //        obslen = obslen + 2;
                    //    }
                    //    col = 1;
                    //    //  rw++;
                    //    //  rw++;
                    //    int seson = 1;
                    //    ObisCode(obb);
                    //    obsiscodedatafilename = data;
                    //    //  NwSheet.Cells[rw, col] = obb + "(" + obsiscodedatafilename + ")";
                    //    obsisdata = obsisdata.Remove(0, 12);
                    //    obsisdata = obsisdata.Remove(0, 2);
                    //    Int32 nooftod = (Int32.Parse(obsisdata.Substring(0, 2), NumberStyles.HexNumber));
                    //    obsisdata = obsisdata.Remove(0, 2);
                    //    int bufflen = 0;
                    //    Int32 oblnn = nooftod;
                    //    Int32 lenn = 0;
                    //    string[] todsprcitarray = new string[0];
                    //    // File.AppendAllText(TextfileName, "\r\n");
                    //    //  File.AppendAllText(TextfileName, "Traiff" + "\r\n");

                    //    int bil = 0;
                    //    //  File.AppendAllText(TextfileName, "\r\n");
                    //    File.AppendAllText(TextfileName, "Tarrif" + "\r\n");
                    //    for (int ll = 0; ll < oblnn; )
                    //    {
                    //        obsisdata = obsisdata.Remove(0, 4);
                    //        if (obsisdata.Length > 0)
                    //        {
                    //            dtypeobsis = obsisdata.Substring(lenn, 2);
                    //            DataType(dtypeobsis);
                    //            dtatype(obsisdata, obsiscode);
                    //            if (obsisdata.Substring(32, 2) != "00")
                    //            {
                    //                Array.Resize(ref Buffer1, Buffer1.Length + 1);
                    //                Buffer1[Buffer1.Length - 1] = FieldData;
                    //            }
                    //            obsisdata = obsisdata.Remove(0, 12);
                    //            dtypeobsis = obsisdata.Substring(0, 2);
                    //            DataType(dtypeobsis);
                    //            dtatype(obsisdata, obsiscode);
                    //            if (obsisdata.Substring(20, 2) != "00")
                    //            {
                    //                Array.Resize(ref todarray, todarray.Length + 1);
                    //                todarray[todarray.Length - 1] = FieldData;
                    //            }

                    //            ll = ll + 1;
                    //            //  obsisdata = obsisdata.Remove(lenn, obslen);
                    //            Array.Resize(ref todsprcitarray, todsprcitarray.Length + 1);
                    //            todsprcitarray[todsprcitarray.Length - 1] = obsisdata.Substring(20, 2).ToString();
                    //            obsisdata = obsisdata.Remove(lenn, 22);
                    //            if (ll == oblnn)
                    //            {

                    //                string sql = "UPDATE  TODzones SET [Totalzones] =('" + nooftod + "') WHERE [Index]=(" + Indx + ")";
                    //                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                    //                cmd = new OleDbCommand(sql, con);

                    //                cmd.ExecuteScalar();
                    //                // sql = "UPDATE  Active_TODzones SET [Totalzones] =('" + nooftod + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";

                    //                //  cmd = new OleDbCommand(sql, con);

                    //                //  cmd.ExecuteScalar();

                    //                if (Buffer1.Length == todarray.Length)
                    //                {
                    //                    Int32 tt = 1;
                    //                    string[] todtimearray = new string[0];
                    //                    for (int i = 0; i < Buffer1.Length; i++)
                    //                    {
                    //                        string todhr = (Int32.Parse(Buffer1[i].Substring(2, 2), NumberStyles.HexNumber)).ToString();
                    //                        // Int32 hh = Int32.Parse(todhr, NumberStyles.HexNumber);

                    //                        if (todhr != "FF" && todhr.Length == 1)
                    //                        {
                    //                            todhr = "0" + todhr;
                    //                        }
                    //                        else if (todhr == "FF")
                    //                        {
                    //                            todhr = "00";
                    //                        }
                    //                        string todmin = (Int32.Parse(Buffer1[i].Substring(4, 2), NumberStyles.HexNumber)).ToString();
                    //                        // string todmin = Buffer1[i].Substring(2, 2);
                    //                        if (todmin != "FF" && todmin.Length == 1)
                    //                        {
                    //                            todmin = "0" + todmin;
                    //                        }
                    //                        else if (todhr == "FF")
                    //                        {
                    //                            todmin = "00";
                    //                        }
                    //                        string todsec = (Int32.Parse(Buffer1[i].Substring(6, 2), NumberStyles.HexNumber)).ToString();
                    //                        //    string todsec = Buffer1[i].Substring(4, 2);
                    //                        if (todsec != "FF" && todsec.Length == 1)
                    //                        {
                    //                            todsec = "0" + todsec;
                    //                        }
                    //                        else if (todhr == "FF")
                    //                        {
                    //                            todsec = "00";
                    //                        }
                    //                        // Array.Resize(ref todtimearray, todtimearray.Length + 1);
                    //                        //   todtimearray[todtimearray.Length - 1] = todhr + ":" + todmin + ":" + todsec;
                    //                        Array.Resize(ref todtimearray, todtimearray.Length + 1);
                    //                        todtimearray[todtimearray.Length - 1] = todhr + ":" + todmin;
                    //                        string tod = todhr + ":" + todmin;
                    //                        DataFieldName = "TOD" + tt + " " + "time";
                    //                        //   File.AppendAllText(TextfileName, (DataFieldName + "_" + tod));
                    //                        sql = "UPDATE  TODzones SET [" + DataFieldName + "] =('" + tod + "') WHERE [Index]=(" + Indx + ")";

                    //                        cmd = new OleDbCommand(sql, con);

                    //                        cmd.ExecuteScalar();



                    //                        tt++;
                    //                    }
                    //                    int tamptod = 0;
                    //                    //string dbQuery = "DELETE * FROM TODzones_Up";
                    //                    //cmd = new OleDbCommand(dbQuery, con);
                    //                    //cmd.ExecuteNonQuery();
                    //                    string IndexVal = "Select Max(Temp_Index) from TODzones_Up";
                    //                    //string IndexValue = "Select [Temp_Index] from Active_TODzones";
                    //                    OleDbDataAdapter tempd1 = new OleDbDataAdapter(IndexVal, con);
                    //                    DataTable tem1 = new DataTable();
                    //                    tempd1.Fill(tem1);

                    //                    if (tem1.Rows[0][0].ToString() != "")
                    //                    {
                    //                        int[] localIndexArray = new int[tem1.Rows.Count];
                    //                        for (int b = 0; b < tem1.Rows.Count; b++)
                    //                            localIndexArray[b] = Convert.ToInt32(tem1.Rows[b][0]);

                    //                        bil = 1;
                    //                        if (localIndexArray.Length > 0)
                    //                        {
                    //                            Array.Sort(localIndexArray);
                    //                            bil = localIndexArray[localIndexArray.Length - 1] + 1;
                    //                        }
                    //                    }
                    //                    else
                    //                    {
                    //                        bil = 1;
                    //                    }
                    //                    string season = "Season " + seson;
                    //                    // BillIndex++;
                    //                    IndexValue = "INSERT INTO Active_TODzones ([Tarrif],[Index],[Temp_Index]) VALUES('" + season + "'," + Indx + "," + BillIndex + ")";
                    //                    cmd = new OleDbCommand(IndexValue, con);
                    //                    cmd.ExecuteScalar();
                    //                    IndexValue = "INSERT INTO TODzones_Up ([Tarrif],[Index],[Temp_Index]) VALUES('" + season + "'," + Indx + "," + bil + ")";
                    //                    cmd = new OleDbCommand(IndexValue, con);
                    //                    cmd.ExecuteScalar();
                    //                    BillIndex++;
                    //                    bil++;
                    //                    seson++;

                    //                    while (tamptod < todtimearray.Length)
                    //                    {
                    //                        if (tamptod != 0)
                    //                        {
                    //                            File.AppendAllText(TextfileName, ",");
                    //                        }
                    //                        IndexValue = "INSERT INTO TODzones_Up ([Index],[Temp_Index]) VALUES(" + Indx + "," + bil + ")";
                    //                        cmd = new OleDbCommand(IndexValue, con);
                    //                        cmd.ExecuteScalar();
                    //                        IndexValue = "INSERT INTO Active_TODzones ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                    //                        cmd = new OleDbCommand(IndexValue, con);
                    //                        cmd.ExecuteScalar();
                    //                        string hh = "";
                    //                        if (todsprcitarray[tamptod].Length == 2)
                    //                        {
                    //                            hh = todsprcitarray[tamptod].Remove(0, 1);
                    //                        }
                    //                        hh = "T" + hh;
                    //                        sql = "UPDATE  TODzones_Up SET [Tarrif] =('" + hh + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + bil + ")";

                    //                        cmd = new OleDbCommand(sql, con);
                    //                        cmd.ExecuteScalar();
                    //                        sql = "UPDATE  Active_TODzones SET [Tarrif] =('" + hh + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";

                    //                        cmd = new OleDbCommand(sql, con);
                    //                        cmd.ExecuteScalar();
                    //                        File.AppendAllText(TextfileName, ("Tarrif" + "#" + hh));
                    //                        string time = "";
                    //                        if (tamptod == (todtimearray.Length - 1))
                    //                        {
                    //                            time = todtimearray[tamptod] + "  -  " + todtimearray[0];
                    //                        }
                    //                        else
                    //                        {
                    //                            time = todtimearray[tamptod] + "  -  " + todtimearray[tamptod + 1];
                    //                        }
                    //                        sql = "UPDATE  TODzones_Up SET [Timing] =('" + time + "')WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + bil + ")";

                    //                        cmd = new OleDbCommand(sql, con);
                    //                        cmd.ExecuteScalar();
                    //                        sql = "UPDATE  Active_TODzones SET [Timing] =('" + time + "')WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";

                    //                        cmd = new OleDbCommand(sql, con);
                    //                        cmd.ExecuteScalar();
                    //                        File.AppendAllText(TextfileName, ",");
                    //                        File.AppendAllText(TextfileName, ("Timing" + "#" + time));
                    //                        bil++;
                    //                        BillIndex++;
                    //                        tamptod++;
                    //                        File.AppendAllText(TextfileName, ",");
                    //                        File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));

                    //                    }
                    //                }
                    //                if (obsisdata.Length > 0)
                    //                {
                    //                    // 
                    //                    oblnn = (Int32.Parse(obsisdata.Substring(10, 2), NumberStyles.HexNumber));
                    //                    ll = 0;
                    //                    len = 0;
                    //                    obsisdata = obsisdata.Remove(0, 12);
                    //                    if (obsisdata.Length > 10)
                    //                    {

                    //                    }
                    //                    Buffer1 = new string[0];
                    //                    todarray = new string[0];
                    //                }
                    //                else
                    //                {
                    //                    Buffer1 = new string[0];
                    //                    todarray = new string[0];
                    //                }
                    //            }

                    //        }

                    //        //   lenn = ll;

                    //    }

                    //    File.AppendAllText(TextfileName, "\r\n");
                    //    File.AppendAllText(TextfileName, "Tarrif End" + "\r\n");
                    //    seson = 0;

                    //}


                }

                ///
                //if (atbyte == 6)
                //{
                //    if (clid == "20")
                //    {

                //        //lastcheck//
                //        //    obslen = 8;
                //        string IndexValue = "Select Max(Temp_Index) from passive_calender";
                //        // string IndexValue = "Select [Temp_Index] from passive_calender";
                //        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                //        DataTable tempdtt1 = new DataTable();
                //        tempdaa1.Fill(tempdtt1);
                //        int BillIndex;
                //        if (tempdtt1.Rows[0][0].ToString() != "")
                //        {
                //            int[] localIndexArray = new int[tempdtt1.Rows.Count];
                //            for (int b = 0; b < tempdtt1.Rows.Count; b++)
                //                localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                //            BillIndex = 1;
                //            if (localIndexArray.Length > 0)
                //            {
                //                Array.Sort(localIndexArray);
                //                BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                //            }
                //        }
                //        else
                //        {
                //            BillIndex = 1;
                //        }
                //        IndexValue = "INSERT INTO passive_calender ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                //        cmd = new OleDbCommand(IndexValue, con);
                //        cmd.ExecuteScalar();
                //        //  obsisdata = obsisdata.Remove(0, 2);
                //        //////
                //        int lennn = 0;
                //        dtypeobsis = obsisdata.Substring(0, 2);
                //        obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //        //    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //        lennn = obslen;
                //        DataType(dtypeobsis);

                //        dtatype(obsisdata, obsiscode);
                //        obsisdata = obsisdata.Remove(0, 4);
                //        if (clid == "20")
                //        {
                //            data = "Calender";
                //        }
                //        // ConvertForAllData(data);
                //        ConvertForAllDatatype(data);
                //        data = "";
                //        valueobsis = dataAscii;
                //        dataAscii = dataAscii.Replace("\0", "");
                //        if (clid == "20")
                //        {
                //            string rtcc = "";
                //            //  if (obsiscodedatafilename == "")
                //            //  {
                //            rtcc = dataAscii;

                //            //string query = "UPDATE GeneralTbl SET [" + obsiscodedatafilename + "]=('" + rtcc + "') WHERE [Index]=(" + Indx + ")";
                //            //cmd = new OleDbCommand(query, con);
                //            //cmd.ExecuteScalar();
                //            string query = "UPDATE passive_calender SET [Calender]=('" + rtcc + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //            cmd = new OleDbCommand(query, con);
                //            cmd.ExecuteScalar();
                //            //  }
                //        }
                //        dataAscii = "";
                //        obsisdata = obsisdata.Remove(0, lennn * 2);
                //    }

                //}
                //if (atbyte == 7)
                //{
                //    if (clid == "20")
                //    {
                //        string IndexValue = "Select Max(Temp_Index) from passive_Season";
                //        // string IndexValue = "Select [Temp_Index] from passive_Season";
                //        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                //        DataTable tempdtt1 = new DataTable();
                //        tempdaa1.Fill(tempdtt1);
                //        int BillIndex;
                //        if (tempdtt1.Rows[0][0].ToString() != "")
                //        {
                //            int[] localIndexArray = new int[tempdtt1.Rows.Count];
                //            for (int b = 0; b < tempdtt1.Rows.Count; b++)
                //                localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                //            BillIndex = 1;
                //            if (localIndexArray.Length > 0)
                //            {
                //                Array.Sort(localIndexArray);
                //                BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                //            }
                //        }
                //        else
                //        {
                //            BillIndex = 1;
                //        }
                //        IndexValue = "INSERT INTO passive_Season ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                //        cmd = new OleDbCommand(IndexValue, con);
                //        cmd.ExecuteScalar();
                //        Int32 stweek = 0;
                //        Int32 lsweek = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //        //lastcheck//
                //        obsisdata = obsisdata.Remove(0, 8);
                //        //////
                //        while (stweek < lsweek)
                //        {
                //            int lennn = 0;
                //            dtypeobsis = obsisdata.Substring(0, 2);
                //            obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            //    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            lennn = obslen;
                //            DataType(dtypeobsis);

                //            dtatype(obsisdata, obsiscode);
                //            obsisdata = obsisdata.Remove(0, 4);
                //            if (clid == "20")
                //            {
                //                data = "Calender";
                //            }
                //            //  ConvertForAllData(data);
                //            ConvertForAllDatatype(data);
                //            data = "";
                //            valueobsis = dataAscii;

                //            dataAscii = dataAscii.Replace("\0", "");
                //            string query = "UPDATE passive_Season SET [Calender]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //            cmd = new OleDbCommand(query, con);
                //            cmd.ExecuteScalar();
                //            dataAscii = "";
                //            obsisdata = obsisdata.Remove(0, lennn * 2);
                //            ///rtc//
                //            dtypeobsis = obsisdata.Substring(0, 2);
                //            obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            lennn = obslen;
                //            DataType(dtypeobsis);

                //            dtatype(obsisdata, obsiscode);
                //            obsisdata = obsisdata.Remove(0, 4);
                //            if (clid == "20")
                //            {
                //                data = "Real Time Clock (Date and Time)";
                //            }
                //            //  ConvertForAllData(data);
                //            ConvertForAllDatatype(data);
                //            data = "";
                //            valueobsis = dataAscii;
                //            dataAscii = dataAscii.Replace("\0", "");
                //            query = "UPDATE passive_Season SET [Active_time]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //            cmd = new OleDbCommand(query, con);
                //            cmd.ExecuteScalar();
                //            dataAscii = "";
                //            obsisdata = obsisdata.Remove(0, lennn * 2);
                //            ///week//
                //            dtypeobsis = obsisdata.Substring(0, 2);
                //            obslen = Convert.ToInt16(obsisdata.Substring(2, 2));
                //            lennn = obslen;
                //            DataType(dtypeobsis);

                //            dtatype(obsisdata, obsiscode);
                //            obsisdata = obsisdata.Remove(0, 4);
                //            if (clid == "20")
                //            {
                //                data = "Week";
                //            }
                //            // ConvertForAllData(data);
                //            ConvertForAllDatatype(data);
                //            data = "";
                //            valueobsis = dataAscii;
                //            dataAscii = dataAscii.Replace("\0", "");
                //            query = "UPDATE passive_Season SET [week]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //            cmd = new OleDbCommand(query, con);
                //            cmd.ExecuteScalar();
                //            dataAscii = "";
                //            obsisdata = obsisdata.Remove(0, lennn * 2);
                //            if (obsisdata.Length > 4)
                //            {
                //                obsisdata = obsisdata.Remove(0, 4);
                //                BillIndex++;
                //                IndexValue = "INSERT INTO passive_Season ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                //                cmd = new OleDbCommand(IndexValue, con);
                //                cmd.ExecuteScalar();

                //            }
                //            stweek++;
                //        }
                //    }
                //    if (clid == "7")
                //    {
                //        try
                //        {
                //            int lennn = 0;
                //            dtypeobsis = obsisdata.Substring(0, 2);
                //            obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            //    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            lennn = obslen;
                //            DataType(dtypeobsis);

                //            dtatype(obsisdata, obsiscode);
                //            obsisdata = obsisdata.Remove(0, 4);
                //            if (clid == "7")
                //            {
                //                data = "ENTRY";
                //            }
                //            // ConvertForAllData(data);
                //            ConvertForAllDatatype(data);
                //            data = "";
                //            valueobsis = dataAscii;

                //            Int32 entry = Int32.Parse(dataAscii);
                //            if (entry != 0)
                //            {
                //                again = true;
                //            }
                //            //if(obcheck=="Billing")
                //            //{
                //            //string sql = "UPDATE  GeneralTbl SET [PFY] =('" + entry + "') WHERE [Index]=(" + Indx + ")";
                //            //// sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                //            //cmd = new OleDbCommand(sql, con);

                //            //cmd.ExecuteScalar();
                //            //}
                //        }
                //        catch (Exception o)
                //        {
                //            again = false;
                //        }
                //    }

                //}
                //if (atbyte == 8)
                //{
                //    if (clid == "7")
                //    {
                //        try
                //        {
                //            int lennn = 0;
                //            dtypeobsis = obsisdata.Substring(0, 2);
                //            obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            //    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            lennn = obslen;
                //            DataType(dtypeobsis);

                //            dtatype(obsisdata, obsiscode);
                //            obsisdata = obsisdata.Remove(0, 4);
                //            if (clid == "7")
                //            {
                //                data = "ENTRY";
                //            }
                //            // ConvertForAllData(data);
                //            ConvertForAllDatatype(data);
                //            data = "";
                //            valueobsis = dataAscii;

                //            Int32 entry = Int32.Parse(dataAscii);
                //            if (entry != 0)
                //            {
                //                again = true;
                //            }
                //          //  if (obcheck == "Billing")
                //          //  {
                //           //     obcheck = "";
                //                string sql = "UPDATE  GeneralTbl SET [PFY] =('" + entry + "') WHERE [Index]=(" + Indx + ")";
                //                // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                //                cmd = new OleDbCommand(sql, con);

                //                cmd.ExecuteScalar();
                //           // }
                //        }
                //        catch (Exception o)
                //        {
                //            again = false;
                //        }
                //    }
                //    if (clid == "20")
                //    {
                //        string IndexValue = "Select Max(Temp_Index) from passive_Week";
                //        //  string IndexValue = "Select [Temp_Index] from passive_Week";
                //        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                //        DataTable tempdtt1 = new DataTable();
                //        tempdaa1.Fill(tempdtt1);
                //        int BillIndex;
                //        if (tempdtt1.Rows[0][0].ToString() != "")
                //        {
                //            int[] localIndexArray = new int[tempdtt1.Rows.Count];
                //            for (int b = 0; b < tempdtt1.Rows.Count; b++)
                //                localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                //            BillIndex = 1;
                //            if (localIndexArray.Length > 0)
                //            {
                //                Array.Sort(localIndexArray);
                //                BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                //            }
                //        }
                //        else
                //        {
                //            BillIndex = 1;
                //        }
                //        IndexValue = "INSERT INTO passive_Week ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                //        cmd = new OleDbCommand(IndexValue, con);
                //        cmd.ExecuteScalar();
                //        int stweek = 0;
                //        Int32 totweek = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //        obsisdata = obsisdata.Remove(0, 8);
                //        //////
                //        while (stweek < totweek)
                //        {
                //            int lennn = 0;
                //            dtypeobsis = obsisdata.Substring(0, 2);
                //            obslen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            //    Int32 dtpelen = (Int32.Parse(obsisdata.Substring(2, 2), NumberStyles.HexNumber));
                //            lennn = obslen;
                //            DataType(dtypeobsis);

                //            dtatype(obsisdata, obsiscode);
                //            obsisdata = obsisdata.Remove(0, 4);
                //            if (clid == "20")
                //            {
                //                data = "Week";
                //            }
                //            //   ConvertForAllData(data);
                //            ConvertForAllDatatype(data);
                //            data = "";
                //            valueobsis = dataAscii;
                //            dataAscii = dataAscii.Replace("\0", "");
                //            string query = "UPDATE passive_Week SET [week]=('" + dataAscii + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //            cmd = new OleDbCommand(query, con);
                //            cmd.ExecuteScalar();
                //            dataAscii = "";
                //            obsisdata = obsisdata.Remove(0, lennn * 2);
                //            obsisdata = obsisdata.Remove(0, 2);
                //            string mon, tues, wed, thru, fri, sat, sun;
                //            if (obsisdata.Substring(0, 2) == "01")
                //            {
                //                mon = "1";
                //                query = "UPDATE passive_Week SET [Monday]=('" + mon + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            else
                //            {
                //                mon = "0";
                //                query = "UPDATE passive_Week SET [Monday]=('" + mon + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            if (obsisdata.Substring(0, 2) == "01")
                //            {
                //                tues = "1";
                //                query = "UPDATE passive_Week SET [Tuesday]=('" + tues + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            else
                //            {
                //                tues = "0";
                //                query = "UPDATE passive_Week SET [Tuesday]=('" + tues + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            if (obsisdata.Substring(0, 2) == "01")
                //            {
                //                wed = "1";
                //                query = "UPDATE passive_Week SET [Wednesday]=('" + wed + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            else
                //            {
                //                wed = "0";
                //                query = "UPDATE passive_Week SET [Wednesday]=('" + wed + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            if (obsisdata.Substring(0, 2) == "01")
                //            {
                //                thru = "1";
                //                query = "UPDATE passive_Week SET [Thursday]=('" + thru + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            else
                //            {
                //                thru = "0";
                //                query = "UPDATE passive_Week SET [Thursday]=('" + thru + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            if (obsisdata.Substring(0, 2) == "01")
                //            {
                //                fri = "1";
                //                query = "UPDATE passive_Week SET [Friday]=('" + fri + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            else
                //            {
                //                fri = "0";
                //                query = "UPDATE passive_Week SET [Friday]=('" + fri + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            if (obsisdata.Substring(0, 2) == "01")
                //            {
                //                sat = "1";
                //                query = "UPDATE passive_Week SET [Saturday]=('" + sat + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            else
                //            {
                //                sat = "0";
                //                query = "UPDATE passive_Week SET [Saturday]=('" + sat + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                obsisdata = obsisdata.Remove(0, 4);
                //            }
                //            if (obsisdata.Substring(0, 2) == "01")
                //            {
                //                sun = "1";
                //                query = "UPDATE passive_Week SET [Sunday]=('" + sun + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                if (obsisdata.Length > 4)
                //                {
                //                    obsisdata = obsisdata.Remove(0, 6);
                //                    BillIndex++;
                //                    IndexValue = "INSERT INTO passive_Week ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                //                    cmd = new OleDbCommand(IndexValue, con);
                //                    cmd.ExecuteScalar();
                //                }
                //                else
                //                {
                //                    obsisdata = obsisdata.Remove(0, 2);
                //                }
                //            }
                //            else
                //            {
                //                sun = "0";
                //                query = "UPDATE passive_Week SET [Sunday]=('" + sun + "') WHERE [Index]=(" + Indx + ")  and [Temp_Index] = (" + BillIndex + ")";
                //                cmd = new OleDbCommand(query, con);
                //                cmd.ExecuteScalar();
                //                if (obsisdata.Length > 4)
                //                {
                //                    obsisdata = obsisdata.Remove(0, 6);
                //                    BillIndex++;
                //                    IndexValue = "INSERT INTO passive_Week ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                //                    cmd = new OleDbCommand(IndexValue, con);
                //                    cmd.ExecuteScalar();
                //                }
                //                else
                //                {
                //                    obsisdata = obsisdata.Remove(0, 2);
                //                }
                //            }
                //            stweek++;
                //        }
                //    }

                //}
                //if (atbyte == 9)
                //{
                //    if (clid == "20")
                //    {
                //        todarray = new string[0];
                //        obslen = 4;
                //        for (int h = 1; h <= 6; h++)
                //        {
                //            string vll = (obsisdata.Substring(obslen, 2));
                //            if (vll == "00")
                //            {
                //                // vl = "0";
                //            }
                //            obb = obb + vll;
                //            logicalnm = logicalnm + vll + ".";
                //            obslen = obslen + 2;
                //        }
                //        //  col = 1;
                //        //   rw++;
                //        //   rw++;
                //        string IndexValue = "Select Max(Temp_Index) from passive_TODzones";
                //        //  string IndexValue = "Select [Temp_Index] from passive_TODzones";
                //        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                //        DataTable tempdtt1 = new DataTable();
                //        tempdaa1.Fill(tempdtt1);
                //        int BillIndex;
                //        if (tempdtt1.Rows[0][0].ToString() != "")
                //        {
                //            int[] localIndexArray = new int[tempdtt1.Rows.Count];
                //            for (int b = 0; b < tempdtt1.Rows.Count; b++)
                //                localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                //            BillIndex = 1;
                //            if (localIndexArray.Length > 0)
                //            {
                //                Array.Sort(localIndexArray);
                //                BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                //            }
                //        }
                //        else
                //        {
                //            BillIndex = 1;
                //        }

                //        ObisCode(obb);
                //        obsiscodedatafilename = data;
                //        //  NwSheet.Cells[rw, col] = obb + "(" + obsiscodedatafilename + ")";
                //        obsisdata = obsisdata.Remove(0, 12);
                //        obsisdata = obsisdata.Remove(0, 2);
                //        Int32 nooftod = (Int32.Parse(obsisdata.Substring(0, 2), NumberStyles.HexNumber));
                //        obsisdata = obsisdata.Remove(0, 2);
                //        int bufflen = 0;
                //        Int32 oblnn = nooftod;
                //        Int32 lenn = 0;
                //        int seson = 1;
                //        string[] todsprcitarray = new string[0];
                //        for (int ll = 0; ll < oblnn; )
                //        {
                //            obsisdata = obsisdata.Remove(0, 4);
                //            if (obsisdata.Length > 0)
                //            {
                //                dtypeobsis = obsisdata.Substring(lenn, 2);
                //                DataType(dtypeobsis);
                //                dtatype(obsisdata, obsiscode);
                //                if (obsisdata.Substring(32, 2) != "00")
                //                {
                //                    Array.Resize(ref Buffer1, Buffer1.Length + 1);
                //                    Buffer1[Buffer1.Length - 1] = FieldData;
                //                }
                //                obsisdata = obsisdata.Remove(0, 12);
                //                dtypeobsis = obsisdata.Substring(0, 2);
                //                DataType(dtypeobsis);
                //                dtatype(obsisdata, obsiscode);
                //                if (obsisdata.Substring(20, 2) != "00")
                //                {
                //                    Array.Resize(ref todarray, todarray.Length + 1);
                //                    todarray[todarray.Length - 1] = FieldData;
                //                }

                //                ll = ll + 1;
                //                //  obsisdata = obsisdata.Remove(lenn, obslen);
                //                Array.Resize(ref todsprcitarray, todsprcitarray.Length + 1);
                //                todsprcitarray[todsprcitarray.Length - 1] = obsisdata.Substring(20, 2).ToString();
                //                obsisdata = obsisdata.Remove(lenn, 22);
                //                if (ll == oblnn)
                //                {




                //                    if (Buffer1.Length == todarray.Length)
                //                    {
                //                        Int32 tt = 1;
                //                        string[] todtimearray = new string[0];
                //                        for (int i = 0; i < Buffer1.Length; i++)
                //                        {
                //                            string todhr = (Int32.Parse(Buffer1[i].Substring(2, 2), NumberStyles.HexNumber)).ToString();
                //                            // Int32 hh = Int32.Parse(todhr, NumberStyles.HexNumber);

                //                            if (todhr != "FF" && todhr.Length == 1)
                //                            {
                //                                todhr = "0" + todhr;
                //                            }
                //                            else if (todhr == "FF")
                //                            {
                //                                todhr = "00";
                //                            }
                //                            string todmin = (Int32.Parse(Buffer1[i].Substring(4, 2), NumberStyles.HexNumber)).ToString();
                //                            // string todmin = Buffer1[i].Substring(2, 2);
                //                            if (todmin != "FF" && todmin.Length == 1)
                //                            {
                //                                todmin = "0" + todmin;
                //                            }
                //                            else if (todhr == "FF")
                //                            {
                //                                todmin = "00";
                //                            }
                //                            string todsec = (Int32.Parse(Buffer1[i].Substring(6, 2), NumberStyles.HexNumber)).ToString();
                //                            //    string todsec = Buffer1[i].Substring(4, 2);
                //                            if (todsec != "FF" && todsec.Length == 1)
                //                            {
                //                                todsec = "0" + todsec;
                //                            }
                //                            else if (todhr == "FF")
                //                            {
                //                                todsec = "00";
                //                            }
                //                            // Array.Resize(ref todtimearray, todtimearray.Length + 1);
                //                            //   todtimearray[todtimearray.Length - 1] = todhr + ":" + todmin + ":" + todsec;
                //                            Array.Resize(ref todtimearray, todtimearray.Length + 1);
                //                            todtimearray[todtimearray.Length - 1] = todhr + ":" + todmin;
                //                            string tod = todhr + ":" + todmin;
                //                            DataFieldName = "TOD" + tt + " " + "time";
                //                            //   File.AppendAllText(TextfileName, (DataFieldName + "_" + tod));



                //                            tt++;
                //                        }
                //                        int tamptod = 0;


                //                        string season = "Season " + seson;
                //                        // BillIndex++;
                //                        IndexValue = "INSERT INTO passive_TODzones ([Tarrif],[Index],[Temp_Index]) VALUES('" + season + "'," + Indx + "," + BillIndex + ")";
                //                        cmd = new OleDbCommand(IndexValue, con);
                //                        cmd.ExecuteScalar();

                //                        BillIndex++;

                //                        seson++;

                //                        while (tamptod < todtimearray.Length)
                //                        {
                //                            if (tamptod != 0)
                //                            {
                //                                File.AppendAllText(TextfileName, ",");
                //                            }

                //                            IndexValue = "INSERT INTO passive_TODzones ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                //                            cmd = new OleDbCommand(IndexValue, con);
                //                            cmd.ExecuteScalar();
                //                            string hh = "";
                //                            if (todsprcitarray[tamptod].Length == 2)
                //                            {
                //                                hh = todsprcitarray[tamptod].Remove(0, 1);
                //                            }
                //                            hh = "T" + hh;

                //                            string sql = "UPDATE  passive_TODzones SET [Tarrif] =('" + hh + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";

                //                            cmd = new OleDbCommand(sql, con);
                //                            cmd.ExecuteScalar();
                //                            File.AppendAllText(TextfileName, ("Tarrif" + "#" + hh));
                //                            string time = "";
                //                            if (tamptod == (todtimearray.Length - 1))
                //                            {
                //                                time = todtimearray[tamptod] + "  -  " + todtimearray[0];
                //                            }
                //                            else
                //                            {
                //                                time = todtimearray[tamptod] + "  -  " + todtimearray[tamptod + 1];
                //                            }

                //                            sql = "UPDATE  passive_TODzones SET [Timing] =('" + time + "')WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";

                //                            cmd = new OleDbCommand(sql, con);
                //                            cmd.ExecuteScalar();
                //                            File.AppendAllText(TextfileName, ",");
                //                            File.AppendAllText(TextfileName, ("Timing" + "#" + time));

                //                            BillIndex++;
                //                            tamptod++;
                //                            File.AppendAllText(TextfileName, ",");
                //                            File.AppendAllText(TextfileName, ("newentry" + "#" + "$"));

                //                        }
                //                    }
                //                    if (obsisdata.Length > 0)
                //                    {
                //                        // 
                //                        oblnn = (Int32.Parse(obsisdata.Substring(10, 2), NumberStyles.HexNumber));
                //                        ll = 0;
                //                        len = 0;
                //                        obsisdata = obsisdata.Remove(0, 12);
                //                        if (obsisdata.Length > 10)
                //                        {

                //                        }
                //                        Buffer1 = new string[0];
                //                        todarray = new string[0];
                //                    }
                //                    else
                //                    {
                //                        Buffer1 = new string[0];
                //                        todarray = new string[0];
                //                    }
                //                }
                //                // Buffer1 = new string[0];
                //                // todarray = new string[0];
                //            }

                //            //   lenn = ll;

                //        }


                //    }
                //}
                ///end///
            }
            catch (Exception o)
            {
                File.AppendAllText(Error_TextfileName, Convert.ToString(o) + "\r\n");
                Buffer1 = new string[0];
                Buffer7 = new string[0];
                Buffer8 = new string[0];
                obsisarray = new string[0];
            }

        }
        string[] todarray = new string[0];
        public string pointt(string hh, string vll)
        {
            if (vl != "")
            {
                // if ((vll != "00/00/00 00:00:00" && vll.Length < 16) && (!vll.Contains(":") && vll.Length == 5))
                if ((vll != "00/00/00 00:00:00" && vll.Length < 16))
                {
                    float ValueToUpdate1;
                    //   hh = "10^-1";
                    if (hh.Contains("10^0"))
                    {
                        if (!vll.Contains("/"))
                        {

                            if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                            {
                                float ByteValueInDec = Int32.Parse(vll);
                                ValueToUpdate1 = ByteValueInDec / 1000;
                                vll = ValueToUpdate1.ToString();
                            }
                            else if (hh.Contains("Volt") || hh.Contains("Ampere") || hh.Contains("hertz"))
                            {
                                //  float ByteValueInDec = (vll);
                                // ValueToUpdate1 = ByteValueInDec / 10;
                                vll = vll.ToString();
                            }
                            else
                            {

                            }

                        }
                    }
                    if (hh.Contains("10^-1"))
                    {

                        float ByteValueInDec = Int32.Parse(vll);
                        if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                        {
                            ValueToUpdate1 = ByteValueInDec / 10000;
                            vll = ValueToUpdate1.ToString();
                        }
                        else
                        {
                            ValueToUpdate1 = ByteValueInDec / 10;
                            vll = ValueToUpdate1.ToString();
                        }


                    }
                    if (hh.Contains("10^-2"))
                    {
                        //   vll = (Int32.Parse(vll) / 100).ToString();
                        float ByteValueInDec = Int32.Parse(vll);
                        if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                        {
                            ValueToUpdate1 = ByteValueInDec / 100000;
                            vll = ValueToUpdate1.ToString();
                        }
                        else
                        {
                            ValueToUpdate1 = ByteValueInDec / 100;
                            vll = ValueToUpdate1.ToString();
                        }
                        //   ValueToUpdate1 = ByteValueInDec / 100;

                    }
                    if (hh.Contains("10^-3"))
                    {
                        //   vll = (Int32.Parse(vll) / 1000).ToString();
                        float ByteValueInDec = Int32.Parse(vll);
                        if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                        {
                            ValueToUpdate1 = ByteValueInDec / 100000;
                            vll = ValueToUpdate1.ToString();
                        }
                        else
                        {
                            ValueToUpdate1 = ByteValueInDec / 1000;
                            vll = ValueToUpdate1.ToString();
                        }
                        // ValueToUpdate1 = ByteValueInDec / 1000;
                        // vll = ValueToUpdate1.ToString("0.000");
                    }
                    if (hh.Contains("10^-4"))
                    {
                        //   vll = (Int32.Parse(vll) / 1000).ToString();
                        float ByteValueInDec = Int32.Parse(vll);
                        if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                        {
                            ValueToUpdate1 = ByteValueInDec / 100000;
                            vll = ValueToUpdate1.ToString();
                        }
                        else
                        {
                            ValueToUpdate1 = ByteValueInDec / 10000;
                            vll = ValueToUpdate1.ToString();
                        }
                        // ValueToUpdate1 = ByteValueInDec / 1000;
                        // vll = ValueToUpdate1.ToString("0.000");
                    }
                    if (hh.Contains("10^-5"))
                    {
                        //   vll = (Int32.Parse(vll) / 1000).ToString();
                        float ByteValueInDec = Int32.Parse(vll);
                        if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                        {
                            ValueToUpdate1 = ByteValueInDec / 100000;
                            vll = ValueToUpdate1.ToString();
                        }
                        else
                        {
                            ValueToUpdate1 = ByteValueInDec / 100000;
                            vll = ValueToUpdate1.ToString();
                        }
                        // ValueToUpdate1 = ByteValueInDec / 1000;
                        // vll = ValueToUpdate1.ToString("0.000");
                    }
                    if (hh.Contains("10^1"))
                    {
                        //     vll = (Int32.Parse(vll)*10).ToString();
                        float ByteValueInDec = Int32.Parse(vll);
                        if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                        {
                            ValueToUpdate1 = ByteValueInDec / 100;
                            vll = ValueToUpdate1.ToString();
                        }
                        else
                        {
                            ValueToUpdate1 = ByteValueInDec * 10;
                            vll = ValueToUpdate1.ToString();
                        }
                        // float ValueToUpdate1 = ByteValueInDec * 10;
                        //  vll = ValueToUpdate1.ToString("0.000");
                    }
                    if (hh.Contains("10^2"))
                    {
                        //  vll = (Int32.Parse(vll)*100).ToString();
                        float ByteValueInDec = Int32.Parse(vll);
                        if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                        {
                            ValueToUpdate1 = ByteValueInDec / 10;
                            vll = ValueToUpdate1.ToString();
                        }
                        else
                        {
                            ValueToUpdate1 = ByteValueInDec * 100;
                            vll = ValueToUpdate1.ToString();
                        }
                        //   float ValueToUpdate1 = ByteValueInDec *100;
                        //    vll = ValueToUpdate1.ToString("0.000");
                    }
                    if (hh.Contains("10^3"))
                    {
                        // vll = (Int32.Parse(vll)*1000).ToString();
                        float ByteValueInDec = Int32.Parse(vll);
                        if (hh.Contains("Wh") || hh.Contains("VAh") || hh.Contains("varh") || hh.Contains("var") || hh.Contains("W") || hh.Contains("VA"))
                        {
                            ValueToUpdate1 = ByteValueInDec;
                            vll = ValueToUpdate1.ToString();
                        }
                        else
                        {
                            ValueToUpdate1 = ByteValueInDec * 1000;
                            vll = ValueToUpdate1.ToString();
                        }
                        //   float ValueToUpdate1 = ByteValueInDec * 1000;
                        // vll = ValueToUpdate1.ToString("0.000");
                    }
                }
            }
            return vll;
        }
        string FieldData;
        Int32 VarCountr;
        string data;
        string type1;
        public string dtatype(string obsdta, string codeobsis)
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
                if (data == "Signed Power Factor")
                {
                    string pay = FieldData.Substring(0, 1);
                    string SupportedParaInBin = Convert.ToString(Convert.ToInt16(pay, 16), 2);
                    if (SupportedParaInBin.Length < 4)
                    {
                        int zr = 4 - SupportedParaInBin.Length;
                        for (int r = 0; r < zr; r++)
                        {
                            SupportedParaInBin = "0" + SupportedParaInBin;
                        }
                    }
                    if (SupportedParaInBin.Substring(0, 1) == "1")
                    {
                        dataAscii = dataAscii.Replace('-', ' ');
                        dataAscii = "-" + dataAscii.ToString();
                    }
                    //Int32 ass = 255 - Int32.Parse(dataAscii);
                    //dataAscii = "-" + ass.ToString();
                }
                if ((data == "Real Time Clock (Date and Time)" || data == "Billing Date" || data == "PUSHRTC") && (chtype == "19" || chtype == "09"))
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
                            dataAscii = "00/00/0000" + " " + "00:00:00";
                            RTCtoUpdate = dataAscii;
                        }
                    }
                    else
                    {
                        dataAscii = "00/00/0000" + " " + "00:00:00";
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
                else if (data == "Real Time Clock (Date and Time)" || data == "Billing Date" || data == "kW time" || data.Contains("MD kW -Date & Time") || data.Contains("kW -Date & Time") || data.Contains("kVA  -Date & Time") || data.Contains("Maximum Demand - kW") || data.Contains("kVA time") || data.Contains("kVA") || data.Contains("MD kVA  -Date & Time") || data.Contains("Maximum Demand -  kVA") || data == "BILLING PERIOD COUNTER" || data == "Demand Period" || data == "Profile Period" || data == "PROFILE CAPTURE PERIOD" || data == "CT RATIO" || data == "PT RATIO" || data == "Total power on time" || data.Contains("kwh") || data.Contains("kvah") || data.Contains("kwh(Export)") || data.Contains("kvah(Export)") || data.Contains("kW") || data.Contains("kW time") || data.Contains("ENTRY"))
                {
                    //  if (data.Contains("kW time") && FieldData.Length != 8 || data.Contains("kVA") && FieldData.Length != 8 || data == "Real Time Clock (Date and Time)" || data == "kVA time" || data == "Total power on time" && FieldData.Length != 8)

                    if ((data.Contains("kW time") || data == "Billing Date" || data.Contains("MD kW -Date & Time") || data.Contains("kW -Date & Time") || data.Contains("kVA  -Date & Time") || data == "Real Time Clock (Date and Time)" || data == "kVA time" || data.Contains("kVA time") || data.Contains("MD kVA  -Date & Time") || data == "kW time") && (chtype == "19" || chtype == "09"))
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
                            // dataAscii = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + ":" + secbyt + weekdayshow;
                            dataAscii = datebyt + "/" + mnthbyt + "/" + yearbyt + " " + hour + ":" + minutebyt + weekdayshow;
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
                        //   rcvArray111 = new string[51] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };

                    }
                    else if (datadecomal == "5")
                    {
                        pv = "1-Ph,2-Wire,Static Watt-Hour Smart Meter";
                    }
                    else if (datadecomal == "6")
                    {
                        pv = "1-Ph,2-Wire,Static Watt-Hour Smart Meter";
                    }
                    else if (datadecomal == "7")
                    {
                        pv = "3P-4W Smart Meter";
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
                else if (data == "Signal")
                {

                    if (DataFieldName != "" && dataAscii != "")
                    {

                        FieldData = "";
                        DataFieldName = "";

                        conversion = "";
                        Array.Clear(DatainDec, 0, DatainDec.Length);
                        DatainDec = new string[0];
                        data = "";
                    }
                }
                else if (data == "Health Status")
                {

                    if (DataFieldName != "" && dataAscii != "")
                    {

                        FieldData = "";
                        DataFieldName = "";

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
            if (data == "Real Time Clock (Date and Time)" || data == "BILLING PERIOD" || data == "BILLING Date")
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

            else if (data == "Active power" || data == "APPARENT POWER(KVA)" || data == "REACTIVE POWER(Kvar)" || data == "CUMM ENERGY KVARH LEAD" || data == "CUMM ENERGY KVARH LAG" || data == "Avg CURRENT(Ir)" || data == "Avg CURRENT(Iy)" || data == "Avg CURRENT(Ib)" || data == "CURRENT(Ir)" || data == "CURRENT(Iy)" || data == "CURRENT(Ib)" || data == "Avg VOLTAGE(Vr)" || data == "Avg VOLTAGE(Vy)" || data == "Avg VOLTAGE(Vb)" || data == "VOLTAGE(Vr)" || data == "MinVolatge" || data == "VOLTAGE(Vy)" || data == "VOLTAGE(Vb)" || data == "SIGNED PF(B-PHASE)" || data == "SIGNED PF(R-PHASE)" || data == "SIGNED PF(Y-PHASE)" || data == "INSTANT 3-PHASE PF" || data == "Phase Current" || data == "Active ccurrent" || data == "Neutral Current" || data == "Frequency" || data == "Block Kwh" || data == "Block energy Kvarh-lag" || data == "Block energy Kvarh-lead" || data == "kWh" || data == "TZ1 kwh" || data == "TZ2 kwh" || data == "TZ3 kwh" || data == "TZ4 kwh" || data == "TZ5 kwh" || data == "TZ6 kwh" || data == "TZ7 kwh" || data == "TZ8 kwh" || data == "Block Kvah" || data == "kVAh" || data == "TZ1 kvah" || data == "TZ2 kvah" || data == "TZ3 kvah" || data == "TZ4 kvah" || data == "TZ5 kvah" || data == "TZ6 kvah" || data == "TZ7 kvah" || data == "TZ8 kvah" || data == "Power Factor" || data == "Apparent power" || data == "Voltage" || data == "Average Voltage" || data == "BP Average power factor" || data == "Tamper Count" || data == "Billing Count" || data == "Programing Count" || data == "CURRENT TAMP EVENT" || data == "POWER TAMPER EVENT" || data == "TRANSACTION TAMP EVENT" || data == "OTHER TAMPER EVENT" || data == "NONROLLOVER TAMP EVENT" || data == "VOLTAGE TAMP PROFILE" || data == "POH" || data == "POH(BPh)" || data == "POH(YPh)" || data == "POH(RPh)")
            {
                if (data == "Power Factor" || data == "Active power" || data == "Apparent power" || data == "APPARENT POWER(KVA)" || data == "REACTIVE POWER(Kvar)" || data == "SIGNED PF(B-PHASE)" || data == "SIGNED PF(R-PHASE)" || data == "SIGNED PF(Y-PHASE)" || data == "INSTANT 3-PHASE PF")
                {
                    if (data == "Power Factor" || data == "SIGNED PF(B-PHASE)" || data == "SIGNED PF(R-PHASE)" || data == "SIGNED PF(Y-PHASE)" || data == "INSTANT 3-PHASE PF")
                    {
                        //  if (FieldData.Length > 6)
                        if (FieldData.Length >= 4)
                        {
                            if (FieldData.Length > 6)
                            {
                                FieldData = FieldData.Substring(4, 4);
                            }
                            else
                            {
                                FieldData = FieldData.Substring(0, 4);
                            }
                            //  FieldData = FieldData.Substring(4, 4);
                            if (FieldData.Substring(0, 1) == "F")
                            {
                                if (FieldData != "FFFF")
                                {
                                    ushort intVal = Convert.ToUInt16(FieldData, 16);    // intVal = 65280
                                    ushort twosComp = (ushort)(~intVal + 1);
                                    dataAscii = twosComp.ToString();
                                    dataAscii = "-" + dataAscii + "Lead";
                                }
                                else
                                {
                                    dataAscii = "--";
                                }
                            }
                            else
                            {
                                conversion = FieldData;
                                if (FieldData != "FFFF")
                                {
                                    uint num1 = uint.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);
                                    dataAscii = (num1).ToString();
                                    if (dataAscii == "1000" || dataAscii == "1")
                                    {
                                        dataAscii = dataAscii + "Unity";
                                    }
                                    else
                                    {
                                        dataAscii = dataAscii + "Lag";
                                    }
                                }
                                else
                                {
                                    dataAscii = "--";
                                }
                                // string datadecomal = DatainDec[0];
                            }
                        }
                        else
                        {
                            conversion = FieldData;
                            if (FieldData != "FFFF")
                            {
                                uint num = uint.Parse(conversion, System.Globalization.NumberStyles.AllowHexSpecifier);

                                byte[] floatVals = BitConverter.GetBytes(num);
                                float f = BitConverter.ToSingle(floatVals, 0);
                                float g = BitConverter.ToSingle(floatVals, 0);
                                Array.Resize(ref DatainDec, DatainDec.Length + 1);
                                DatainDec[DatainDec.Length - 1] = (f).ToString();
                                dataAscii = (num).ToString();
                                string datadecomal = DatainDec[0];
                            }
                            else
                            {
                                dataAscii = "--";
                            }
                        }
                    }
                    else
                    {
                        string FieldData1 = FieldData.Substring(0, 4);
                        if (FieldData1 == "FFFF")
                        {
                            FieldData = FieldData.Substring(4, 4);
                            if (FieldData.Substring(0, 1) == "F")
                            {
                                ushort intVal = Convert.ToUInt16(FieldData, 16);    // intVal = 65280
                                ushort twosComp = (ushort)(~intVal + 1);
                                dataAscii = twosComp.ToString();
                                dataAscii = "-" + dataAscii;
                            }
                            else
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
                        }
                        else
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
                    }
                }
                else
                {
                    if (data == "POH(BPh)" || data == "POH(YPh)" || data == "POH(RPh)")
                    {
                        uint num = uint.Parse(FieldData, System.Globalization.NumberStyles.AllowHexSpecifier);

                        // byte[] floatVals = BitConverter.GetBytes(num);
                        // float f = BitConverter.ToSingle(floatVals, 0);
                        //  Array.Resize(ref DatainDec, DatainDec.Length + 1);
                        //  DatainDec[DatainDec.Length - 1] = (f).ToString();
                        string datpoh = num.ToString();
                        //  conversion = FieldData;
                        string rphpon = datpoh;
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
                }
            }
            else if (data == "CL DEVICE NAME" || data == "Calender" || data == "Week" || data == "MeterSerialNo" || data == "MeterDetail" || data == "DEVICE ID" ||
              data == "ACTIVITY CALENDER" || data == "Logical Device name" || data == "Meter Rating" || data == "Category" || data == "MeterVersion")
            {
                if (data == "MeterSerialNo" || data == "SERIAL NO" || data == "Calender" || data == "Week" || data == "MeterDetail" || data == "DEVICE ID" || data == "Logical Device name" || data == "Meter Rating" || data == "Category" || data == "MeterVersion")
                {
                    for (int m = 0; m < FieldData.Length; m = m + 2)
                    {
                        conversion = FieldData.Substring(m, 2);
                        if (conversion == "20" && data == "MeterSerialNo")
                        {
                            // Array.Resize(ref DatainDec, DatainDec.Length + 1);
                            //  DatainDec[DatainDec.Length - 1] = (Convert.ToChar(Convert.ToInt32(conversion, 16))).ToString();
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
            else if (data == "Real Time Clock (Date and Time)" || data == "kW time" || data.Contains("kVA time") || data.Contains("kVA") || data == "BILLING PERIOD COUNTER" || data == "Demand Period" || data == "Profile Period" || data == "PROFILE CAPTURE PERIOD" || data == "CT RATIO" || data == "PT RATIO" || data == "Total power on time" || data.Contains("kwh") || data.Contains("kvah") || data.Contains("kW") || data.Contains("kW time") || data.Contains("ENTRY"))
            {
                //  if (data.Contains("kW time") && FieldData.Length != 8 || data.Contains("kVA") && FieldData.Length != 8 || data == "Real Time Clock (Date and Time)" || data == "kVA time" || data == "Total power on time" && FieldData.Length != 8)

                if (data.Contains("kW time") || data == "Real Time Clock (Date and Time)" || data == "kVA time" || data.Contains("kVA time") || data == "kW time")
                {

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
            else if (data == "CP FAILURE DURATION" || data == "PROGRAMING COUNT" || data == "POWER FAILURES COUNT 3P" || data == "CUMULATIVE TAMP COUNT" || data == "BILLING PERIOD COUNTER" || data == "DEMAND INT PERIOD" || data == "PROFILE CAPTURE PERIOD" || data == "CT RATIO" || data == "PT RATIO" || data == "Monthly Tamper Count" || data == "POWER FAILURE DURATION")
            {
                if (data == "CT RATIO" || data == "PT RATIO")
                {
                    conversion = FieldData;
                    Array.Resize(ref DatainDec, DatainDec.Length + 1);
                    DatainDec[DatainDec.Length - 1] = (Convert.ToInt32(conversion, 16)).ToString();
                    string datadecomal = DatainDec[0];
                    dataAscii = datadecomal;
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
                    dataAscii = datadecomal;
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
                if (datadecomal == "4")
                {
                    pv = "3P-4W";
                }

                else if (datadecomal == "4")
                {
                    pv = "3P-3W";
                }
                else if (datadecomal == "5")
                {
                    pv = "1-Ph,2-Wire,Static Watt-Hour Smart Meter";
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

                dataAscii = ((Convert.ToInt32(FieldData, 16))).ToString();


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

                dataAscii = ((Convert.ToInt32(FieldData, 16))).ToString();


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

                dataAscii = ((Convert.ToInt32(FieldData, 16))).ToString();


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
            if (unitcode == "1D")
            { unitdata = "var"; }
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
        //public void ObisCode(string obiscode)
        //{
        //    data = "";
        //    if (obiscode == "00005E5B0BFF")
        //    { data = "Category"; }
        //    if (obiscode == "0100600500FF")
        //    { data = "selfDiagnostic"; }
        //    if (obiscode == "00005E5B0CFF")
        //    { data = "Meter Rating"; }
        //    if (obiscode == "0000000100FF")
        //    { data = "BILLING PERIOD COUNTER"; }
        //    if (obiscode == "0000000101FF")
        //    { data = "AVAILABLE BILLINGPERIOD"; }

        //    if (obiscode == "0000000102FF")
        //    { data = "BILLING PERIOD"; }
        //    if (obiscode == "0000010000FF")
        //    { data = "Real Time Clock (Date and Time)"; }

        //    //if (obiscode == "00000d0000ff")
        //    //{ data = "ACTIVITY CALENDER"; }

        //    if (obiscode == "00000F0000FF")
        //    { data = "END BILLING PERIOD"; }

        //    if (obiscode == "0000160000FF")
        //    { data = "IEC HDLC setup"; }

        //    if (obiscode == "0000280000FF")
        //    { data = "CURRENT ASSOCIATION"; }

        //    if (obiscode == "0000280002FF")
        //    { data = "ASSOCIATION LS"; }

        //    //if (obiscode == "00002a0000ff")
        //    //{ data = "CL DEVICE NAME"; }

        //    if (obiscode == "00005E5B00FF")
        //    { data = "CUMULATIVE TAMP COUNT"; }

        //    if (obiscode == "00005E5B08FF")
        //    { data = "CP FAILURE DURATION"; }

        //    if (obiscode == "00005E5B09FF")
        //    { data = "METER TYPE"; }
        //    if (obiscode == "00002A0000FF")
        // //   { data = "METER Make"; }
        //    { data = "Logical Device name"; }
        //    if (obiscode == "0000600100FF")
        //    { data = "MeterSerialNo"; }

        //    if (obiscode == "0000600101FF")
        //    { data = "MeterDetail"; }

        //    if (obiscode == "0000600104FF")
        //    { data = "MANUFACTURE YEAR"; }

        //    if (obiscode == "0000600200FF")
        //    { data = "PROGRAMING COUNT"; }
        //    if (obiscode == "0000600700FF")
        //    { data = "POWER FAILURES;IN 3P"; }
        //    if (obiscode == "0000600B00FF")
        //    { data = "VOLTAGE TAMP PROFILE"; }
        //    if (obiscode == "0000600B01FF")
        //    { data = "CURRENT TAMP EVENT"; }
        //    if (obiscode == "0000600B02FF")
        //    { data = "POWER TAMPER EVENT"; }
        //    if (obiscode == "0000600B03FF")
        //    { data = "TRANSACTION TAMP EVENT"; }
        //    if (obiscode == "0000600B04FF")
        //    { data = "OTHER TAMPER EVENT"; }
        //    if (obiscode == "0000600B05FF")
        //    { data = "NONROLLOVER TAMP EVENT"; }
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
        //    //if (obiscode == "0000600B01FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B00FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B02FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B03FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B04FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B05FF")
        //    //{ data = "Event_Code"; }
        //    if (obiscode == "0100000200FF")
        //    { data = "MeterVersion"; }
        //    if (obiscode == "0100000402FF")
        //    { data = "CT RATIO"; }
        //    if (obiscode == "0100000403FF")
        //    { data = "PT RATIO"; }
        //    if (obiscode == "0100000800FF")
        //    { data = "Demand Period"; }
        //    if (obiscode == "0100000804FF")
        //    { data = "Profile Period"; }
        //    if (obiscode == "0100010700FF")
        //    { data = "Active Power (kW)"; }
        //    if (obiscode == "0100010800FF")
        //    { data = "CUMMULATIVE KWH"; }
        //    if (obiscode == "0100030700FF")
        //    { data = "SUM LI REACTIVE POWER + (QI+QII); INST. VALUE"; }
        //    if (obiscode == "0100050800FF")
        //    { data = "CUMMULATIVE KVARH"; }
        //    if (obiscode == "0100080800FF")
        //    { data = "CUMM ENERGY KVARH LEAD"; }
        //    if (obiscode == "0100090700FF")
        //    { data = "APPARENT POWER(KVA)"; }
        //    if (obiscode == "0100090800FF")
        //    { data = "CUMM ENERGY KVARH LAG"; }
        //    if (obiscode == "01000D0700FF")
        //    { data = "INSTANT 3-PHASE PF"; }
        //    if (obiscode == "01000E0700FF")
        //    { data = "INSTANT FREQUENCY"; }
        //    if (obiscode == "01001F0700FF")
        //    { data = "CURRENT(Ir)"; }
        //    if (obiscode == "0100200700FF")
        //    { data = "VOLTAGE(Vr)"; }
        //    if (obiscode == "0100210700FF")
        //    { data = "SIGNED PF(R-PHASE)"; }
        //    if (obiscode == "0100330700FF")
        //    { data = "CURRENT(Iy)"; }
        //    if (obiscode == "0100340700FF")
        //    { data = "VOLTAGE(Vy)"; }
        //    if (obiscode == "0100350700FF")
        //    { data = "SIGNED PF(Y-PHASE)"; }
        //    if (obiscode == "0100470700FF")
        //    { data = "CURRENT(Ib)"; }
        //    if (obiscode == "0100480700FF")
        //    { data = "VOLTAGE(Vb) "; }
        //    if (obiscode == "0100490700FF")
        //    { data = "SIGNED PF(B-PHASE)"; }
        //    //if (obiscode == "0100490700FF")
        //    //{ data = "3-SIGNED PF(B-PHASE)"; }
        //    if (obiscode == "01005E5B00FF")
        //    { data = "Instantaneous profile"; }
        //    if (obiscode == "01005E5B03FF")
        //    { data = "Instantaneous scaler profile"; }
        //    if (obiscode == "01005E5B04FF")
        //    { data = "LOAD SURVEY SCALER"; }
        //    if (obiscode == "01005E5B05FF")
        //    { data = "Day load PROFILE SCALER"; }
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
        //    if (obiscode == "0000600102FF")
        //    { data = "DEVICE ID"; }
        //    if (obiscode == "0000290000FF")
        //    { data = "SAP ASSIGNMENT"; }
        //    if (obiscode == "0000010000FF")
        //    { data = "Real Time Clock (Date and Time)"; }
        //    if (obiscode == "01000C0700FF")
        //    { data = "Voltage"; }
        //    if (obiscode == "01000C1B00FF")
        //    { data = "Average Voltage"; }

        //    if (obiscode == "01000B0700FF")
        //    { data = "Phase Current"; }
        //    if (obiscode == "01005B0700FF")
        //    { data = "Neutral Current"; }
        //    if (obiscode == "01000D0700FF")
        //    { data = "Power Factor"; }
        //    if (obiscode == "01000E0700FF")
        //    { data = "Frequency"; }
        //    if (obiscode == "0100090700FF")
        //    { data = "Apparent power"; }
        //    if (obiscode == "0100010700FF")
        //    { data = "Active power"; }
        //    if (obiscode == "0100010800FF")
        //    { data = "kWh"; }
        //    if (obiscode == "0100010801FF")
        //    { data = "TZ1 kwh"; }
        //    if (obiscode == "0100010802FF")
        //    { data = "TZ2 kwh"; }
        //    if (obiscode == "0100010803FF")
        //    { data = "TZ3 kwh"; }
        //    if (obiscode == "0100010804FF")
        //    { data = "TZ4 kwh"; }
        //    if (obiscode == "0100010805FF")
        //    { data = "TZ5 kwh"; }
        //    if (obiscode == "0100010806FF")
        //    { data = "TZ6 kwh"; }
        //    if (obiscode == "0100010807FF")
        //    { data = "TZ7 kwh"; }
        //    if (obiscode == "0100010808FF")
        //    { data = "TZ8 kwh"; }
        //    if (obiscode == "0100090800FF")
        //    { data = "kVAh"; }
        //    if (obiscode == "0100090801FF")
        //    { data = "TZ1 kvah"; }
        //    if (obiscode == "0100090802FF")
        //    { data = "TZ2 kvah"; }
        //    if (obiscode == "0100090803FF")
        //    { data = "TZ3 kvah"; }
        //    if (obiscode == "0100090804FF")
        //    { data = "TZ4 kvah"; }
        //    if (obiscode == "0100090805FF")
        //    { data = "TZ5 kvah"; }
        //    if (obiscode == "0100090806FF")
        //    { data = "TZ6 kvah"; }
        //    if (obiscode == "0100090807FF")
        //    { data = "TZ7 kvah"; }
        //    if (obiscode == "0100090808FF")
        //    { data = "TZ8 kvah"; }
        //    if (obiscode == "0100010600FF" &&obsiatt=="02")
        //    { data = "kW"; }
        //    if (obiscode == "0100010600FF" && obsiatt == "05")
        //    { data = "kW time"; }
        //    if (obiscode == "0100010601FF" && obsiatt == "02")
        //    { data = "TZ1 kW"; }
        //    if (obiscode == "0100010601FF" && obsiatt == "05")
        //    { data = "TZ1 kW time"; }
        //    if (obiscode == "0100010602FF" && obsiatt == "02")
        //    { data = "TZ2 kW"; }
        //    if (obiscode == "0100010602FF" && obsiatt == "05")
        //    { data = "TZ2 kW time"; }
        //    if (obiscode == "0100010603FF" && obsiatt == "02")
        //    { data = "TZ3 kW"; }
        //    if (obiscode == "0100010603FF" && obsiatt == "05")
        //    { data = "TZ3 kW time"; }
        //    if (obiscode == "0100010604FF" && obsiatt == "02")
        //    { data = "TZ4 kW"; }
        //    if (obiscode == "0100010604FF" && obsiatt == "05")
        //    { data = "TZ4 kW time"; }
        //    if (obiscode == "0100010605FF" && obsiatt == "02")
        //    { data = "TZ5 kW"; }
        //    if (obiscode == "0100010605FF" && obsiatt == "05")
        //    { data = "TZ5 kW time"; }
        //    if (obiscode == "0100010606FF" && obsiatt == "02")
        //    { data = "TZ6 kW"; }
        //    if (obiscode == "0100010606FF" && obsiatt == "05")
        //    { data = "TZ6 kW time"; }
        //    if (obiscode == "0100010607FF" && obsiatt == "02")
        //    { data = "TZ7 kW"; }
        //    if (obiscode == "0100010607FF" && obsiatt == "05")
        //    { data = "TZ7 kW time"; }
        //    if (obiscode == "0100010608FF" && obsiatt == "02")
        //    { data = "TZ8 kW"; }
        //    if (obiscode == "0100010608FF" && obsiatt == "05")
        //    { data = "TZ8 kW time"; }
        //    if (obiscode == "0100090600FF")
        //    { data = "kVA"; }
        //    if (obiscode == "0100090600FF")
        //    {
        //        if (obsiatt == "02")
        //        {
        //            data = "kVA";
        //        }
        //        else if (obsiatt =="05")
        //        {
        //            data = "kVA time";
        //        }
        //    }
        //    if (obiscode == "0100090601FF" && obsiatt == "02")
        //    { data = "TZ1 kVA"; }
        //    if (obiscode == "0100090601FF" && obsiatt == "05")
        //    { data = "TZ1 kVA time"; }
        //    if (obiscode == "0100090602FF" && obsiatt == "02")
        //    { data = "TZ2 kVA"; }
        //    if (obiscode == "0100090602FF" && obsiatt == "05")
        //    { data = "TZ2 kVA time"; }
        //    if (obiscode == "0100090603FF" && obsiatt == "02")
        //    { data = "TZ3 kVA"; }
        //    if (obiscode == "0100090603FF" && obsiatt == "05")
        //    { data = "TZ3 kVA time"; }
        //    if (obiscode == "0100090604FF" && obsiatt == "02")
        //    { data = "TZ4 kVA"; }
        //    if (obiscode == "0100090604FF" && obsiatt == "05")
        //    { data = "TZ4 kVA time"; }
        //    if (obiscode == "0100090605FF" && obsiatt == "02")
        //    { data = "TZ5 kVA"; }
        //    if (obiscode == "0100090605FF" && obsiatt == "05")
        //    { data = "TZ5 kVA time"; }
        //    if (obiscode == "0100090606FF" && obsiatt == "02")
        //    { data = "TZ6 kVA"; }
        //    if (obiscode == "0100090606FF" && obsiatt == "05")
        //    { data = "TZ6 kVA time"; }
        //    if (obiscode == "0100090607FF" && obsiatt == "02")
        //    { data = "TZ7 kVA"; }
        //    if (obiscode == "0100090607FF" && obsiatt == "05")
        //    { data = "TZ7 kVA time"; }
        //    if (obiscode == "0100090608FF" && obsiatt == "02")
        //    { data = "TZ8 kVA"; }
        //    if (obiscode == "0100090608FF" && obsiatt == "05")
        //    { data = "TZ8 kVA time"; }

        //    if (obiscode == "00005E5B0EFF")
        //    { data = "POH"; }
        //    if (obiscode == "00005E5B00FF")
        //    { data = "Tamper Count"; }
        //    if (obiscode == "00005E5BFBFF")
        //    { data = "Monthly Tamper Count"; }
        //    if (obiscode == "0000000100FF")
        //    { data = "Billing Count"; }
        //    if (obiscode == "0000600200FF")
        //    { data = "Programing Count"; }
        //    if (obiscode == "0100011D00FF")
        //    { data = "Block Kwh"; }
        //    if (obiscode == "0100091D00FF")
        //    { data = "Block Kvah"; }
        //    if (obiscode == "01000D0000FF")
        //    { data = "BP Average power factor"; }
        //    if (obiscode == "01005E5B0EFF")
        //    { data = "Active ccurrent"; }
        //    if (obiscode == "00005E5B0DFF")
        //    { data = "Total power on time"; }
        //    if (obiscode == "00000F0000FF")
        //    { data = "Billday"; }
        //}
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
            fltData = fltData + unitdata;
        }
        //public void ObisCode(string obiscode)
        //{
        //    data = "";
        //    if (obiscode == "00005E5B0BFF")
        //    { data = "Category"; }
        //    if (obiscode == "0100600500FF")
        //    { data = "selfDiagnostic"; }
        //    if (obiscode == "0100600501FF")
        //    { data = "Phase Sequence"; }
        //    if (obiscode == "00005E5B0CFF")
        //    { data = "Meter Rating"; }
        //    if (obiscode == "0000000100FF")
        //    { data = "BILLING PERIOD COUNTER"; }
        //    if (obiscode == "0000000101FF")
        //    { data = "AVAILABLE BILLINGPERIOD"; }

        //    if (obiscode == "0000000102FF")
        //    { data = "BILLING PERIOD"; }
        //    if (obiscode == "0000010000FF")
        //    { data = "Real Time Clock (Date and Time)"; }

        //    //if (obiscode == "00000d0000ff")
        //    //{ data = "ACTIVITY CALENDER"; }

        //    if (obiscode == "00000F0000FF")
        //    { data = "END BILLING PERIOD"; }

        //    if (obiscode == "0000160000FF")
        //    { data = "IEC HDLC setup"; }

        //    if (obiscode == "0000280000FF")
        //    { data = "CURRENT ASSOCIATION"; }

        //    if (obiscode == "0000280002FF")
        //    { data = "ASSOCIATION LS"; }

        //    //if (obiscode == "00002a0000ff")
        //    //{ data = "CL DEVICE NAME"; }

        //    if (obiscode == "00005E5B00FF")
        //    { data = "CUMULATIVE TAMP COUNT"; }

        //    if (obiscode == "00005E5B08FF")
        //    { data = "POWER FAILURE DURATION"; }

        //    if (obiscode == "00005E5B09FF")
        //    { data = "METER TYPE"; }
        //    if (obiscode == "00002A0000FF")
        //    //   { data = "METER Make"; }
        //    { data = "Logical Device name"; }
        //    if (obiscode == "0000600100FF")
        //    { data = "MeterSerialNo"; }

        //    if (obiscode == "0000600101FF")
        //    { data = "MeterDetail"; }

        //    if (obiscode == "0000600104FF")
        //    { data = "MANUFACTURE YEAR"; }

        //    if (obiscode == "0000600200FF")
        //    { data = "PROGRAMING COUNT"; }
        //    if (obiscode == "0000600700FF")
        //    { data = "POWER FAILURES COUNT 3P"; }
        //    if (obiscode == "0000600B00FF")
        //    { data = "VOLTAGE TAMP PROFILE"; }
        //    if (obiscode == "0000600B01FF")
        //    { data = "CURRENT TAMP EVENT"; }
        //    if (obiscode == "0000600B02FF")
        //    { data = "POWER TAMPER EVENT"; }
        //    if (obiscode == "0000600B03FF")
        //    { data = "TRANSACTION TAMP EVENT"; }
        //    if (obiscode == "0000600B04FF")
        //    { data = "OTHER TAMPER EVENT"; }
        //    if (obiscode == "0000600B05FF")
        //    { data = "NONROLLOVER TAMP EVENT"; }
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
        //    //if (obiscode == "0000600B01FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B00FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B02FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B03FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B04FF")
        //    //{ data = "Event_Code"; }
        //    //if (obiscode == "0000600B05FF")
        //    //{ data = "Event_Code"; }
        //    if (obiscode == "0100000200FF")
        //    { data = "MeterVersion"; }
        //    if (obiscode == "0100000402FF")
        //    { data = "CT RATIO"; }
        //    if (obiscode == "0100000403FF")
        //    { data = "PT RATIO"; }
        //    if (obiscode == "0100000800FF")
        //    { data = "Demand Period"; }
        //    if (obiscode == "0100000804FF")
        //    { data = "Profile Period"; }
        //    if (obiscode == "0100010700FF")
        //    { data = "Active Power (kW)"; }
        //    //   if (obiscode == "0100010800FF")
        //    // { data = "CUMMULATIVE KWH"; }
        //    ///////pause/////
        //    //if (obiscode == "01001F1B00FF")
        //    //{ data = "Average CURRENT(Ir)"; }
        //    //if (obiscode == "0100331B00FF")
        //    //{ data = "AVERAGE CURRENT(Iy)"; }
        //    //if (obiscode == "0100471B00FF")
        //    //{ data = "AVERAGE CURRENT(Ib)"; }
        //    //if (obiscode == "0100201B00FF")
        //    //{ data = "Average Voltage-Vrn"; }
        //    //if (obiscode == "0100341B00FF")
        //    //{ data = "Average Voltage-Vyn"; }
        //    //if (obiscode == "0100481B00FF")
        //    //{ data = "Average Voltage-Vbn"; }
        //    ////////pausend
        //    if (obiscode == "0100051D00FF")
        //    { data = "Block energy Kvarh-lag"; }
        //    if (obiscode == "0100081D00FF")
        //    { data = "Block energy Kvarh-lead"; }



        //    if (obiscode == "0100030700FF")
        //    { data = "REACTIVE POWER(Kvar)"; }

        //    if (obiscode == "0100080800FF")
        //    { data = "CUMM ENERGY KVARH LEAD"; }
        //    if (obiscode == "0100090700FF")
        //    { data = "APPARENT POWER(KVA)"; }
        //    if (obiscode == "0100050800FF")
        //    { data = "CUMM ENERGY KVARH LAG"; }
        //    //if (obiscode == "01000D0700FF")
        //    //{ data = "INSTANT 3-PHASE PF"; }
        //    if (obiscode == "01000E0700FF")
        //    { data = "INSTANT FREQUENCY"; }
        //    if (obiscode == "01001F0700FF")
        //    { data = "CURRENT(Ir)"; }
        //    if (obiscode == "0100200700FF")
        //    { data = "VOLTAGE(Vr)"; }
        //    if (obiscode == "01001F1B00FF")
        //    { data = "Avg CURRENT(Ir)"; }
        //    if (obiscode == "0100201B00FF")
        //    { data = "Avg VOLTAGE(Vr)"; }
        //    if (obiscode == "0100210700FF")
        //    { data = "SIGNED PF(R-PHASE)"; }
        //    if (obiscode == "0100330700FF")
        //    { data = "CURRENT(Iy)"; }
        //    if (obiscode == "0100340700FF")
        //    { data = "VOLTAGE(Vy)"; }
        //    if (obiscode == "0100331B00FF")
        //    { data = "Avg CURRENT(Iy)"; }
        //    if (obiscode == "0100341B00FF")
        //    { data = "Avg VOLTAGE(Vy)"; }
        //    if (obiscode == "0100350700FF")
        //    { data = "SIGNED PF(Y-PHASE)"; }
        //    if (obiscode == "0100470700FF")
        //    { data = "CURRENT(Ib)"; }
        //    if (obiscode == "0100480700FF")
        //    { data = "VOLTAGE(Vb)"; }
        //    if (obiscode == "0100471B00FF")
        //    { data = "Avg CURRENT(Ib)"; }
        //    if (obiscode == "0100481B00FF")
        //    { data = "Avg VOLTAGE(Vb) "; }
        //    if (obiscode == "0100490700FF")
        //    { data = "SIGNED PF(B-PHASE)"; }

        //    if (obiscode == "01005E5B00FF")
        //    { data = "Instantaneous profile"; }
        //    if (obiscode == "01005E5B03FF")
        //    { data = "Instantaneous scaler profile"; }
        //    if (obiscode == "01005E5B04FF")
        //    { data = "LOAD SURVEY SCALER"; }
        //    if (obiscode == "01005E5B05FF")
        //    { data = "Day load PROFILE SCALER"; }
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
        //    if (obiscode == "0000600102FF")
        //    { data = "DEVICE ID"; }
        //    if (obiscode == "0000290000FF")
        //    { data = "SAP ASSIGNMENT"; }
        //    if (obiscode == "0000010000FF")
        //    { data = "Real Time Clock (Date and Time)"; }
        //    if (obiscode == "01000C0700FF")
        //    { data = "Voltage"; }
        //    if (obiscode == "01000C1B00FF")
        //    { data = "Average Voltage"; }
        //    //if (obiscode == "0100200700FF")
        //    //{ data = "Voltage(Vrn)"; }
        //    //if (obiscode == "0100340700FF")
        //    //{ data = "Voltage(Vyn)"; }
        //    //if (obiscode == "0100340700FF")
        //    //{ data = "Voltage(Vbn)"; }

        //    if (obiscode == "01000B0700FF")
        //    { data = "Phase Current"; }
        //    if (obiscode == "01005B0700FF")
        //    { data = "Neutral Current"; }
        //    if (obiscode == "01000D0700FF")
        //    { data = "Power Factor"; }
        //    if (obiscode == "01000E0700FF")
        //    { data = "Frequency"; }
        //    if (obiscode == "0100090700FF")
        //    { data = "Apparent power"; }
        //    if (obiscode == "0100010700FF")
        //    { data = "Active power"; }
        //    if (obiscode == "0100010800FF")
        //    { data = "kWh"; }
        //    if (obiscode == "0100010801FF")
        //    { data = "TZ1 kwh"; }
        //    if (obiscode == "0100010802FF")
        //    { data = "TZ2 kwh"; }
        //    if (obiscode == "0100010803FF")
        //    { data = "TZ3 kwh"; }
        //    if (obiscode == "0100010804FF")
        //    { data = "TZ4 kwh"; }
        //    if (obiscode == "0100010805FF")
        //    { data = "TZ5 kwh"; }
        //    if (obiscode == "0100010806FF")
        //    { data = "TZ6 kwh"; }
        //    if (obiscode == "0100010807FF")
        //    { data = "TZ7 kwh"; }
        //    if (obiscode == "0100010808FF")
        //    { data = "TZ8 kwh"; }
        //    if (obiscode == "0100090800FF")
        //    { data = "kVAh"; }
        //    if (obiscode == "0100090801FF")
        //    { data = "TZ1 kvah"; }
        //    if (obiscode == "0100090802FF")
        //    { data = "TZ2 kvah"; }
        //    if (obiscode == "0100090803FF")
        //    { data = "TZ3 kvah"; }
        //    if (obiscode == "0100090804FF")
        //    { data = "TZ4 kvah"; }
        //    if (obiscode == "0100090805FF")
        //    { data = "TZ5 kvah"; }
        //    if (obiscode == "0100090806FF")
        //    { data = "TZ6 kvah"; }
        //    if (obiscode == "0100090807FF")
        //    { data = "TZ7 kvah"; }
        //    if (obiscode == "0100090808FF")
        //    { data = "TZ8 kvah"; }
        //    if (obiscode == "0100010600FF" && obsiatt == "02")
        //    { data = "kW"; }
        //    if (obiscode == "0100010600FF" && obsiatt == "05")
        //    { data = "kW time"; }
        //    if (obiscode == "0100010601FF" && obsiatt == "02")
        //    { data = "TZ1 kW"; }
        //    if (obiscode == "0100010601FF" && obsiatt == "05")
        //    { data = "TZ1 kW time"; }
        //    if (obiscode == "0100010602FF" && obsiatt == "02")
        //    { data = "TZ2 kW"; }
        //    if (obiscode == "0100010602FF" && obsiatt == "05")
        //    { data = "TZ2 kW time"; }
        //    if (obiscode == "0100010603FF" && obsiatt == "02")
        //    { data = "TZ3 kW"; }
        //    if (obiscode == "0100010603FF" && obsiatt == "05")
        //    { data = "TZ3 kW time"; }
        //    if (obiscode == "0100010604FF" && obsiatt == "02")
        //    { data = "TZ4 kW"; }
        //    if (obiscode == "0100010604FF" && obsiatt == "05")
        //    { data = "TZ4 kW time"; }
        //    if (obiscode == "0100010605FF" && obsiatt == "02")
        //    { data = "TZ5 kW"; }
        //    if (obiscode == "0100010605FF" && obsiatt == "05")
        //    { data = "TZ5 kW time"; }
        //    if (obiscode == "0100010606FF" && obsiatt == "02")
        //    { data = "TZ6 kW"; }
        //    if (obiscode == "0100010606FF" && obsiatt == "05")
        //    { data = "TZ6 kW time"; }
        //    if (obiscode == "0100010607FF" && obsiatt == "02")
        //    { data = "TZ7 kW"; }
        //    if (obiscode == "0100010607FF" && obsiatt == "05")
        //    { data = "TZ7 kW time"; }
        //    if (obiscode == "0100010608FF" && obsiatt == "02")
        //    { data = "TZ8 kW"; }
        //    if (obiscode == "0100010608FF" && obsiatt == "05")
        //    { data = "TZ8 kW time"; }
        //    if (obiscode == "0100090600FF")
        //    { data = "kVA"; }
        //    if (obiscode == "0100090600FF")
        //    {
        //        if (obsiatt == "02")
        //        {
        //            data = "kVA";
        //        }
        //        else if (obsiatt == "05")
        //        {
        //            data = "kVA time";
        //        }
        //    }
        //    if (obiscode == "0100090601FF" && obsiatt == "02")
        //    { data = "TZ1 kVA"; }
        //    if (obiscode == "0100090601FF" && obsiatt == "05")
        //    { data = "TZ1 kVA time"; }
        //    if (obiscode == "0100090602FF" && obsiatt == "02")
        //    { data = "TZ2 kVA"; }
        //    if (obiscode == "0100090602FF" && obsiatt == "05")
        //    { data = "TZ2 kVA time"; }
        //    if (obiscode == "0100090603FF" && obsiatt == "02")
        //    { data = "TZ3 kVA"; }
        //    if (obiscode == "0100090603FF" && obsiatt == "05")
        //    { data = "TZ3 kVA time"; }
        //    if (obiscode == "0100090604FF" && obsiatt == "02")
        //    { data = "TZ4 kVA"; }
        //    if (obiscode == "0100090604FF" && obsiatt == "05")
        //    { data = "TZ4 kVA time"; }
        //    if (obiscode == "0100090605FF" && obsiatt == "02")
        //    { data = "TZ5 kVA"; }
        //    if (obiscode == "0100090605FF" && obsiatt == "05")
        //    { data = "TZ5 kVA time"; }
        //    if (obiscode == "0100090606FF" && obsiatt == "02")
        //    { data = "TZ6 kVA"; }
        //    if (obiscode == "0100090606FF" && obsiatt == "05")
        //    { data = "TZ6 kVA time"; }
        //    if (obiscode == "0100090607FF" && obsiatt == "02")
        //    { data = "TZ7 kVA"; }
        //    if (obiscode == "0100090607FF" && obsiatt == "05")
        //    { data = "TZ7 kVA time"; }
        //    if (obiscode == "0100090608FF" && obsiatt == "02")
        //    { data = "TZ8 kVA"; }
        //    if (obiscode == "0100090608FF" && obsiatt == "05")
        //    { data = "TZ8 kVA time"; }

        //    if (obiscode == "00005E5B0EFF")
        //    { data = "POH"; }
        //    if (obiscode == "00005E5B00FF")
        //    { data = "Tamper Count"; }
        //    if (obiscode == "00005E5BFBFF")
        //    { data = "Monthly Tamper Count"; }
        //    if (obiscode == "0000000100FF")
        //    { data = "Billing Count"; }
        //    if (obiscode == "0000600200FF")
        //    { data = "Programing Count"; }
        //    if (obiscode == "0100011D00FF")
        //    { data = "Block Kwh"; }
        //    if (obiscode == "0100091D00FF")
        //    { data = "Block Kvah"; }
        //    if (obiscode == "01000D0000FF")
        //    { data = "BP Average power factor"; }
        //    if (obiscode == "01005E5B0EFF")
        //    { data = "Active ccurrent"; }
        //    if (obiscode == "00005E5B0DFF")
        //    { data = "Total power on time"; }
        //    if (obiscode == "00000F0000FF")
        //    { data = "Billday"; }                                                       // 00.128.94.91.14        01.00.128.04.00
        //    //if (obiscode == "00005E5BFCFF" || obiscode == "0000600882FF" || obiscode == "00805E5B0EFF" || obiscode == "0100800400FF" || obiscode == "00005E5B0EFF")
        //    //{ data = "POH(RPh)"; }
        //    if (obiscode == "00005E5BFCFF" || obiscode == "0000600882FF" || obiscode == "00805E5B0EFF" || obiscode == "0100800400FF")
        //    { data = "POH(RPh)"; }
        //    if (obiscode == "00005E5BFDFF" || obiscode == "0000600883FF" || obiscode == "00805E5B0FFF" || obiscode == "0100800500FF" || obiscode == "00005E5B0FFF")
        //    { data = "POH(YPh)"; }
        //    if (obiscode == "00005E5BFEFF" || obiscode == "0000600884FF" || obiscode == "00805E5B10FF" || obiscode == "0100800600FF" || obiscode == "00005E5B10FF")
        //    { data = "POH(BPh)"; }
        // //   if (obiscode == "01000CFE00FF" || obiscode == "0100200300FF" || obiscode == "0100200780FF" || obiscode == "0100800709FF" || obiscode == "0100200700FF")
        //        if (obiscode == "01000CFE00FF" || obiscode == "0100200300FF" || obiscode == "0100200780FF" || obiscode == "0100800709FF")
        //    { data = "MinVolatge"; }                                                     //01.00.32.07.128            01.00.128.07.09  ///1.0.12.254.0.255
        //}
        public void ObisCodeunit(string obiscode)
        {
            data = "";
            if (obiscode == "Category")
            { data = "0.0.94.91.11.255"; }
            if (obiscode == "selfDiagnostic")
            { data = "1.0.96.5.0.255"; }
            if (obiscode == "Phase Sequence")
            { data = "1.0.96.5.1.255"; }
            if (obiscode == "Voltage Sequence")
            { data = "1.0.96.5.2.255"; }
            if (obiscode == "Meter Rating")
            { data = "0.0.94.91.12.255"; }
            if (obiscode == "BILLING PERIOD COUNTER")
            { data = "0.0.0.1.0.255"; }
            if (obiscode == "AVAILABLE BILLINGPERIOD")
            { data = "0.0.0.1.1.255"; }

            if (obiscode == "BILLING PERIOD")
            { data = "0.0.0.1.2.255"; }  ///
            if (obiscode == "BILLING Date")
            { data = "0.0.0.1.2.255"; }
            if (obiscode == "0000010000FF")
            { data = "Real Time Clock (Date and Time)"; }

            //if (obiscode == "00000d0000ff")
            //{ data = "ACTIVITY CALENDER"; }

            if (obiscode == "END BILLING PERIOD")
            { data = "0.0.15.0.0.255"; }

            if (obiscode == "IEC HDLC setup")
            { data = "0.0.22.0.0.255"; }

            if (obiscode == "CURRENT ASSOCIATION")
            { data = "0.0.40.0.0.255"; }

            if (obiscode == "ASSOCIATION LS")
            { data = "0.0.40.0.2.255"; }

            //if (obiscode == "00002a0000ff")
            //{ data = "CL DEVICE NAME"; }

            if (obiscode == "CUMULATIVE TAMP COUNT")
            { data = "0.0.94.91.0.255"; }

            if (obiscode == "POWER FAILURE DURATION")
            { data = "0.0.94.91.8.255"; }

            if (obiscode == "METER TYPE")
            { data = "0.0.94.91.9.255"; }
            if (obiscode == "Logical Device name")
            //   { data = "METER Make"; }
            { data = "0.0.42.0.0.255"; }
            if (obiscode == "MeterSerialNo")
            { data = "0.0.96.1.0.255"; }

            if (obiscode == "MeterDetail")
            { data = "0.0.96.1.1.255"; }

            if (obiscode == "MANUFACTURE YEAR")
            { data = "0.0.96.1.4.255"; }

            if (obiscode == "PROGRAMING COUNT")
            { data = "0.0.96.2.0.255"; }
            if (obiscode == "POWER FAILURES COUNT 3P")
            { data = "0.0.96.7.0.255"; }
            if (obiscode == "VOLTAGE TAMP PROFILE")
            { data = "0.0.96.11.0.255"; }
            if (obiscode == "CURRENT TAMP EVENT")
            { data = "0.0.96.11.1.255"; }
            if (obiscode == "POWER TAMPER EVENT")
            { data = "0.0.96.11.2.255"; }
            if (obiscode == "TRANSACTION TAMP EVENT")
            { data = "0.0.96.11.3.255"; }
            if (obiscode == "OTHER TAMPER EVENT")
            { data = "0.0.96.11.4.255"; }
            if (obiscode == "NONROLLOVER TAMP EVENT")
            { data = "0.0.96.11.5.255"; }
            if (obiscode == "0000636200FF")
            { data = "VOLTAGE TAMPER LOG"; }
            if (obiscode == "0000636201FF")
            { data = "CURRENT TAMPER LOG"; }
            if (obiscode == "0000636202FF")
            { data = "POWER TAMPER LOG"; }
            if (obiscode == "0000636203FF")
            { data = "TRANSACTION TAMPER LOG"; }
            if (obiscode == "0000636204FF")
            { data = "OTHER TAMPER LOG"; }
            if (obiscode == "0000636205FF")
            { data = "NONROLLOVER TAMPER LOG"; }

            if (obiscode == "MeterVersion")
            { data = "1.0.0.2.0.255"; }
            if (obiscode == "CT RATIO")
            { data = "1.0.0.4.2.255"; }
            if (obiscode == "PT RATIO")
            { data = "1.0.0.4.3.255"; }
            if (obiscode == "Demand Period")
            { data = "1.0.0.8.0.255"; }
            if (obiscode == "Profile Period")
            { data = "1.0.0.8.4.255"; }
            if (obiscode == "Active Power (kW)")
            { data = "1.0.1.7.0.255"; }

            if (obiscode == "Block energy Kvarh-lag")  ///
            { data = "1.0.5.29.0.255"; }
            if (obiscode == "Block energy Kvarh-lead")///
            { data = "1.0.8.29.0.255"; }

            if (obiscode == "Cumulative Energy kWh")//
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh")//
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "0100030700FF")
            { data = "REACTIVE POWER(Kvar)"; }

            if (obiscode == "CUMM ENERGY KVARH LEAD")//
            { data = "1.0.8.8.0.255"; }
            if (obiscode == "APPARENT POWER(KVA)")
            { data = "1.0.9.7.0.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG")//
            { data = "1.0.5.8.0.255"; }
            //if (obiscode == "01000D0700FF")
            //{ data = "INSTANT 3-PHASE PF"; }
            if (obiscode == "INSTANT FREQUENCY")
            { data = "1.0.14.7.0.255"; }
            if (obiscode == "CURRENT(Ir)")
            { data = "1.0.31.7.0.255"; }
            if (obiscode == "VOLTAGE(Vr)")
            { data = "1.0.32.7.0.255"; }
            if (obiscode == "Avg CURRENT(Ir)")
            { data = "1.0.31.27.0.255"; }
            if (obiscode == "Avg VOLTAGE(Vr)")
            { data = "1.0.32.27.0.255"; }
            if (obiscode == "SIGNED PF(R-PHASE)")
            { data = "1.0.33.7.0.255"; }
            if (obiscode == "CURRENT(Iy)")
            { data = "1.0.51.7.0.255"; }
            if (obiscode == "VOLTAGE(Vy)")
            { data = "1.0.52.7.0.255"; }
            if (obiscode == "Avg CURRENT(Iy)")
            { data = "1.0.51.27.0.255"; }
            if (obiscode == "Avg VOLTAGE(Vy)")
            { data = "1.0.52.27.00.255"; }
            if (obiscode == "SIGNED PF(Y-PHASE)")
            { data = "1.0.53.7.0.255"; }
            if (obiscode == "CURRENT(Ib)")
            { data = "1.0.71.7.0.255"; }
            if (obiscode == "VOLTAGE(Vb)")
            { data = "1.0.72.7.0.255"; }
            if (obiscode == "Avg CURRENT(Ib)")
            { data = "1.0.71.27.0.255"; }
            if (obiscode == "Avg VOLTAGE(Vb)")
            { data = "1.0.72.27.0.255"; }
            if (obiscode == "SIGNED PF(B-PHASE)")
            { data = "1.0.73.7.0.255"; }

            if (obiscode == "Instantaneous profile")
            { data = "1.0.94.91.0.255"; }
            if (obiscode == "Instantaneous scaler profile")
            { data = "1.0.94.91.3.255"; }
            if (obiscode == "LOAD SURVEY SCALER")
            { data = "1.0.94.91.4.255"; }
            if (obiscode == "Day load PROFILE SCALER")
            { data = "1.0.94.91.5.255"; }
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
            if (obiscode == "00000D0000FF")
            { data = "TOD Active"; }
            if (obiscode == "0000280001FF")
            { data = "ASSOCIATION"; }
            if (obiscode == "0000600102FF")
            { data = "DEVICE ID"; }
            if (obiscode == "0000290000FF")
            { data = "SAP ASSIGNMENT"; }
            if (obiscode == "Real Time Clock (Date and Time)")
            { data = "0.0.1.0.0.255"; }
            if (obiscode == "Voltage")
            { data = "1.0.12.7.0.255"; }
            if (obiscode == "Average Voltage")
            { data = "1.0.193.176.255"; }


            if (obiscode == "Phase Current")
            { data = "1.0.11.7.0.255"; }
            if (obiscode == "Neutral Current")
            { data = "1.0.91.0.0.255"; }
            if (obiscode == "Power Factor")
            { data = "1.0.13.7.0.255"; }
            if (obiscode == "Frequency")
            { data = "1.0.14.7.0.255"; }
            if (obiscode == "Apparent power")
            { data = "1.0.9.7.0.255"; }
            if (obiscode == "Active power")
            { data = "1.0.1.7.0.255"; }
            if (obiscode == "Cumulative Energy kWh")
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ1")
            { data = "1.0.1.8.1.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ2")
            { data = "1.0.1.8.2.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ3")
            { data = "1.0.1.8.3.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ4")
            { data = "1.0.1.8.4.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ5")
            { data = "1.0.1.8.5.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ6")
            { data = "1.0.1.8.6.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ7")
            { data = "1.0.1.8.7.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ8")
            { data = "1.0.1.8.8.255"; }
            if (obiscode == "Cumulative Energy kVAh")
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ1")
            { data = "1.0.9.8.1.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ2")
            { data = "1.0.9.8.2.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ3")
            { data = "1.0.9.8.3.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ4")
            { data = "1.0.9.8.4.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ5")
            { data = "1.0.9.8.5.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ6")
            { data = "1.0.9.8.6.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ7")
            { data = "1.0.9.8.7.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ8")
            { data = "1.0.9.8.8.255"; }
            if (obiscode == "Maximum Demand - kW")
            { data = "1.0.1.6.0.255"; }
            if (obiscode == "MD kW -Date & Time")
            { data = "1.0.1.6.0.255"; }
            if (obiscode == "Maximum Demand kW-TZ1")
            { data = "1.0.1.6.1.255"; }
            if (obiscode == "MD TZ1kW -Date & Time")
            { data = "1.0.1.6.1.255"; }
            if (obiscode == "Maximum Demand kW-TZ2")
            { data = "1.0.1.6.2.255"; }
            if (obiscode == "MD TZ2kW -Date & Time")
            { data = "1.0.1.6.2.255"; }
            if (obiscode == "Maximum Demand kW-TZ3")
            { data = "1.0.1.6.3.255"; }
            if (obiscode == "MD TZ3kW -Date & Time")
            { data = "1.0.1.6.3.255"; }
            if (obiscode == "Maximum Demand kW-TZ4")
            { data = "1.0.1.6.4.255"; }
            if (obiscode == "MD TZ4kW -Date & Time")
            { data = "1.0.1.6.4.255"; }
            if (obiscode == "Maximum Demand kW-TZ5")
            { data = "1.0.1.6.5.255"; }
            if (obiscode == "MD TZ5kW -Date & Time")
            { data = "1.0.1.6.5.255"; }
            if (obiscode == "Maximum Demand kW-TZ6")
            { data = "1.0.1.6.6.255"; }
            if (obiscode == "MD TZ6kW -Date & Time")
            { data = "1.0.1.6.6.255"; }
            if (obiscode == "Maximum Demand kW-TZ7")
            { data = "1.0.1.6.7.255"; }
            if (obiscode == "MD TZ7kW -Date & Time")
            { data = "1.0.1.6.7.255"; }
            if (obiscode == "Maximum Demand kW-TZ8")
            { data = "1.0.1.6.8.255"; }
            if (obiscode == "MD TZ8kW -Date & Time")
            { data = "1.0.1.6.8.255"; }
            if (obiscode == "Maximum Demand -  kVA")
            { data = "1.0.9.6.0.255"; }
            if (obiscode == "MD kVA  -Date & Time")
            { data = "1.0.9.6.0.255"; }

            if (obiscode == "Maximum Demand kVA-TZ1")
            { data = "1.0.9.6.1.255"; }
            if (obiscode == "MD TZ1kVA  -Date & Time")
            { data = "1.0.9.6.1.255"; }
            if (obiscode == "Maximum Demand kVA-TZ2")
            { data = "1.0.9.6.2.255"; }
            if (obiscode == "MD TZ2kVA  -Date & Time")
            { data = "1.0.9.6.2.255"; }
            if (obiscode == "Maximum Demand kVA-TZ3")
            { data = "1.0.9.6.3.255"; }
            if (obiscode == "MD TZ3kVA  -Date & Time")
            { data = "1.0.9.6.3.255"; }
            if (obiscode == "Maximum Demand kVA-TZ4")
            { data = "1.0.9.6.4.255"; }
            if (obiscode == "MD TZ4kVA  -Date & Time")
            { data = "1.0.9.6.4.255"; }
            if (obiscode == "Maximum Demand kVA-TZ5")
            { data = "1.0.9.6.5.255"; }
            if (obiscode == "MD TZ5kVA  -Date & Time")
            { data = "1.0.9.6.5.255"; }
            if (obiscode == "Maximum Demand kVA-TZ6")
            { data = "1.0.9.6.6.255"; }
            if (obiscode == "MD TZ6kVA  -Date & Time")
            { data = "1.0.9.6.6.255"; }
            if (obiscode == "Maximum Demand kVA-TZ7")
            { data = "1.0.9.6.7.255"; }
            if (obiscode == "MD TZ7kVA  -Date & Time")
            { data = "1.0.9.6.7.255"; }
            if (obiscode == "Maximum Demand kVA-TZ8")
            { data = "1.0.9.6.8.255"; }
            if (obiscode == "MD TZ8kVA  -Date & Time")
            { data = "1.0.9.6.8.255"; }

            if (obiscode == "00005E5B0EFF")
            { data = "POH"; }
            // if (obiscode == "Tamper Count")
            // { data = "0.0.254.251.0.255"; }//
            if (obiscode == "Tamper Count")
            { data = "0.0.94.91.0.255"; }//
            if (obiscode == "Monthly Tamper Count")
            { data = "0.0.94.91.251.255"; }
            if (obiscode == "Billing Count")
            { data = "0.0.0.1.0.255"; }
            if (obiscode == "Programing Count")
            { data = "0.0.96.2.0.255"; }
            if (obiscode == "Block Kwh")
            { data = "1.0.1.29.0.255"; }
            if (obiscode == "Block Kvah")
            { data = "1.0.9.29.0.255"; }
            if (obiscode == "BP Average power factor")//
            { data = "1.0.13.0.0.255"; }
            if (obiscode == "Active ccurrent")
            { data = "1.0.94.91.14.255"; }
            if (obiscode == "Total power on time")//
            { data = "0.0.94.91.13.255"; }
            if (obiscode == "Billday")
            { data = "0.0.15.0.0.255"; }
            if (obiscode == "POH(RPh)")//
            { data = "0.0.94.91.252.255"; }
            if (obiscode == "POH(YPh)")//
            { data = "0.0.94.91.253.255"; }
            if (obiscode == "POH(BPh)")//
            { data = "0.0.94.91.254.255"; }
            if (obiscode == "MinVolatge")//
            { data = "1.0.12.254.0.255"; }
            if (obiscode == "Cumulative Earth kWh")
            { data = "1.0.96.5.3.255"; }//0100600503FF
            if (obiscode == "Cumulative Reverse kWh")//
            { data = "1.0.96.5.4.255"; }
            if (obiscode == "Cumulative Neutral Loss kWh")//
            { data = "1.0.96.5.5.255"; }

        }
        public void ObisCode(string obiscode)
        {
            this.data = "";
            if (obiscode == "00005E5B0BFF")
            {
                this.data = "Category";
            }
            if (obiscode == "0100600515FF")
            {
                this.data = "Phase Reversal";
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
                this.data = "Billing Date";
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
                this.data = "Cumulative Power Failure Duration";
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
            if (obiscode == "0000600200FF")
            {
                this.data = "PROGRAMING COUNT";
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
            if (obiscode == "0000636206FF")
            {
                this.data = "EVENT TAMPER LOG";
            }
            if (obiscode == "0000600B06FF")
            {
                this.data = "EVENT TAMPER EVENT";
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
            if (obiscode == "0100051D00FF")
            {
                this.data = "BlockenergyKvarhlagI";
            }
            if (obiscode == "0100061D00FF")
            {
                this.data = "BlockenergyKvarhlagE";
            }
            if (obiscode == "0100081D00FF")
            {
                this.data = "BlockenergyKvarhleadI";
            }
            if (obiscode == "0100071D00FF")
            {
                this.data = "BlockenergyKvarhleadE";
            }
            if (obiscode == "0100030700FF")
            {
                this.data = "Signed Reactive Power-kVAr(+Lag,-Lead)";
            }
            if (obiscode == "0100050800FF")
            {
                this.data = "Cumulative Energy KVARH LAG(I)";
            }
            if (obiscode == "0100080800FF")
            {
                this.data = "Cumulative Energy KVARH LEAD(I)";
            }
            if (obiscode == "0100070800FF")
            {
                this.data = "Cumulative Energy KVARH LAG(E)";
            }
            if (obiscode == "0100060800FF")
            {
                this.data = "Cumulative Energy KVARH LEAD(E)";
            }
            if (obiscode == "0100080801FF")
            {
                this.data = "CUMM ENERGY KVARH LEAD-TZ1";
            }
            if (obiscode == "0100080802FF")
            {
                this.data = "CUMM ENERGY KVARH LEAD-TZ2";
            }
            if (obiscode == "0100080803FF")
            {
                this.data = "CUMM ENERGY KVARH LEAD-TZ3";
            }
            if (obiscode == "0100080804FF")
            {
                this.data = "CUMM ENERGY KVARH LEAD-TZ4";
            }
            if (obiscode == "0100080805FF")
            {
                this.data = "CUMM ENERGY KVARH LEAD-TZ5";
            }
            if (obiscode == "0100080806FF")
            {
                this.data = "CUMM ENERGY KVARH LEAD-TZ6";
            }
            if (obiscode == "0100080807FF")
            {
                this.data = "CUMM ENERGY KVARH LEAD-TZ7";
            }
            if (obiscode == "0100080808FF")
            {
                this.data = "CUMM ENERGY KVARH LEAD-TZ8";
            }
            if (obiscode == "0100090700FF")
            {
                this.data = "Apparent power (kVA)";
            }
            if (obiscode == "0100050801FF")
            {
                this.data = "CUMM ENERGY KVARH LAG-TZ1";
            }
            if (obiscode == "0100050802FF")
            {
                this.data = "CUMM ENERGY KVARH LAG-TZ2";
            }
            if (obiscode == "0100050803FF")
            {
                this.data = "CUMM ENERGY KVARH LAG-TZ3";
            }
            if (obiscode == "0100050804FF")
            {
                this.data = "CUMM ENERGY KVARH LAG-TZ4";
            }
            if (obiscode == "0100050805FF")
            {
                this.data = "CUMM ENERGY KVARH LAG-TZ5";
            }
            if (obiscode == "0100050806FF")
            {
                this.data = "CUMM ENERGY KVARH LAG-TZ6";
            }
            if (obiscode == "0100050807FF")
            {
                this.data = "CUMM ENERGY KVARH LAG-TZ7";
            }
            if (obiscode == "0100050808FF")
            {
                this.data = "CUMM ENERGY KVARH LAG-TZ8";
            }
            if (obiscode == "01000E0700FF")
            {
                this.data = "INSTANT FREQUENCY";
            }
            if (obiscode == "01001F0700FF")
            {
                this.data = "Current Ir";
            }
            if (obiscode == "0100200700FF")
            {
                this.data = "Voltage Vr";
            }
            if (obiscode == "01001F1B00FF")
            {
                this.data = "AvgCURRENTIr";
            }
            if (obiscode == "0100201B00FF")
            {
                this.data = "AvgVOLTAGEVr";
            }
            if (obiscode == "0100210700FF")
            {
                this.data = "System Power Factor(R-phase)";
            }
            if (obiscode == "0100330700FF")
            {
                this.data = "Current Iy";
            }
            if (obiscode == "0100340700FF")
            {
                this.data = "Voltage Vy";
            }
            if (obiscode == "0100211B00FF")
            {
                this.data = "AvgPowerFactorRphase";
            }
            if (obiscode == "0100351B00FF")
            {
                this.data = "AvgPowerFactorYphase";
            }
            if (obiscode == "0100491B00FF")
            {
                this.data = "AvgPowerFactorBphase";
            }
            if (obiscode == "0100331B00FF")
            {
                this.data = "AvgCURRENTIy";
            }
            if (obiscode == "0100341B00FF")
            {
                this.data = "AvgVOLTAGEVy";
            }
            if (obiscode == "0100350700FF")
            {
                this.data = "System Power Factor(Y-phase)";
            }
            if (obiscode == "0100470700FF")
            {
                this.data = "Current Ib";
            }
            if (obiscode == "0100480700FF")
            {
                this.data = "Voltage Vb";
            }
            if (obiscode == "0100471B00FF")
            {
                this.data = "AvgCURRENTIb";
            }
            if (obiscode == "0100481B00FF")
            {
                this.data = "AvgVOLTAGEVb";
            }
            if (obiscode == "0100490700FF")
            {
                this.data = "System Power Factor(B-phase)";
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
                this.data = "BILLING SCALER Import";
            }
            if (obiscode == "01005E5B80FF")
            {
                this.data = "BILLING SCALER Export";
            }
            if (obiscode == "01005E5B07FF")
            {
                this.data = "TAMPER SCALER";
            }
            if (obiscode == "0100620100FF")
            {
                this.data = "BILLING PROFILE Import";
            }
            if (obiscode == "0100620200FF")
            {
                this.data = "BILLING PROFILE Export";
            }
            if (obiscode == "010060321BFF")
            {
                this.data = "MD BILLING PROFILE";
            }
            if (obiscode == "010060321CFF")
            {
                this.data = "MD BILLING SCALER";
            }
            if (obiscode == "0100606300FF")
            {
                this.data = "HighResloution Energy profile";
            }
            if (obiscode == "0100606301FF")
            {
                this.data = "HighResloution Energy scaler profile";
            }
            if (obiscode == "010060630AFF")
            {
                this.data = "Tamper Duration PROFILE";
            }
            if (obiscode == "010060630BFF")
            {
                this.data = "Tamper Duration SCALER PROFILE";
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
            if (obiscode == "0000010000FF")
            {
                this.data = "Real Time Clock (Date and Time)";
            }
            if (obiscode == "01000C0700FF")
            {
                this.data = "Voltage";
            }
            if (obiscode == "01000C1B00FF")
            {
                this.data = "Average Voltage";
            }
            if (obiscode == "01000B1B00FF")
            {
                this.data = "Average Current";
            }
            if (obiscode == "01000B0700FF")
            {
                this.data = "Phase Current";
            }
            if (obiscode == "01005B0700FF")
            {
                this.data = "Neutral Current";
            }
            if (obiscode == "01000D0700FF")
            {
                this.data = "Signed Power Factor";
            }
            if (obiscode == "01000E0700FF")
            {
                this.data = "Frequency";
            }
            if (obiscode == "0100090700FF")
            {
                this.data = "Apparent power (kVA)";
            }
            if (obiscode == "0100010700FF")
            {
                this.data = "Active Power (kW)";
            }
            if (obiscode == "0100010800FF")
            {
                this.data = "Cumulative Energy kWh(I)";
            }
            if (obiscode == "0100020800FF")
            {
                this.data = "Cumulative Energy kWh(E)";
            }
            if (obiscode == "0100010801FF")
            {
                this.data = "Cumulative Energy kWh-TZ1(I)";
            }
            if (obiscode == "0100020801FF")
            {
                this.data = "Cumulative Energy kWh-TZ1(E)";
            }
            if (obiscode == "0100010802FF")
            {
                this.data = "Cumulative Energy kWh-TZ2(I)";
            }
            if (obiscode == "0100020802FF")
            {
                this.data = "Cumulative Energy kWh-TZ2(E)";
            }
            if (obiscode == "0100010803FF")
            {
                this.data = "Cumulative Energy kWh-TZ3(I)";
            }
            if (obiscode == "0100020803FF")
            {
                this.data = "Cumulative Energy kWh-TZ3(E)";
            }
            if (obiscode == "0100010804FF")
            {
                this.data = "Cumulative Energy kWh-TZ4(I)";
            }
            if (obiscode == "0100020804FF")
            {
                this.data = "Cumulative Energy kWh-TZ4(E)";
            }
            if (obiscode == "0100010805FF")
            {
                this.data = "Cumulative Energy kWh-TZ5(I)";
            }
            if (obiscode == "0100020805FF")
            {
                this.data = "Cumulative Energy kWh-TZ5(E)";
            }
            if (obiscode == "0100010806FF")
            {
                this.data = "Cumulative Energy kWh-TZ6(I)";
            }
            if (obiscode == "0100020806FF")
            {
                this.data = "Cumulative Energy kWh-TZ6(E)";
            }
            if (obiscode == "0100010807FF")
            {
                this.data = "Cumulative Energy kWh-TZ7(I)";
            }
            if (obiscode == "0100020807FF")
            {
                this.data = "Cumulative Energy kWh-TZ7(E)";
            }
            if (obiscode == "0100010808FF")
            {
                this.data = "Cumulative Energy kWh-TZ8(I)";
            }
            if (obiscode == "0100020808FF")
            {
                this.data = "Cumulative Energy kWh-TZ8(E)";
            }
            if (obiscode == "0100090800FF")
            {
                this.data = "Cumulative Energy kVAh(I)";
            }
            if (obiscode == "01000A0800FF")
            {
                this.data = "Cumulative Energy kVAh(E)";
            }
            if (obiscode == "0100090801FF")
            {
                this.data = "Cumulative Energy kVAh-TZ1(I)";
            }
            if (obiscode == "01000A0801FF")
            {
                this.data = "Cumulative Energy kVAh-TZ1(E)";
            }
            if (obiscode == "0100090802FF")
            {
                this.data = "Cumulative Energy kVAh-TZ2(I)";
            }
            if (obiscode == "01000A0802FF")
            {
                this.data = "Cumulative Energy kVAh-TZ2(E)";
            }
            if (obiscode == "0100090803FF")
            {
                this.data = "Cumulative Energy kVAh-TZ3(I)";
            }
            if (obiscode == "01000A0803FF")
            {
                this.data = "Cumulative Energy kVAh-TZ3(E)";
            }
            if (obiscode == "0100090804FF")
            {
                this.data = "Cumulative Energy kVAh-TZ4(I)";
            }
            if (obiscode == "01000A0804FF")
            {
                this.data = "Cumulative Energy kVAh-TZ4(E)";
            }
            if (obiscode == "0100090805FF")
            {
                this.data = "Cumulative Energy kVAh-TZ5(I)";
            }
            if (obiscode == "01000A0805FF")
            {
                this.data = "Cumulative Energy kVAh-TZ5(E)";
            }
            if (obiscode == "0100090806FF")
            {
                this.data = "Cumulative Energy kVAh-TZ6(I)";
            }
            if (obiscode == "01000A0806FF")
            {
                this.data = "Cumulative Energy kVAh-TZ6(E)";
            }
            if (obiscode == "0100090807FF")
            {
                this.data = "Cumulative Energy kVAh-TZ7(I)";
            }
            if (obiscode == "01000A0807FF")
            {
                this.data = "Cumulative Energy kVAh-TZ7(E)";
            }
            if (obiscode == "0100090808FF")
            {
                this.data = "Cumulative Energy kVAh-TZ8(I)";
            }
            if (obiscode == "01000A0808FF")
            {
                this.data = "Cumulative Energy kVAh-TZ8(E)";
            }
            if ((obiscode == "0100010600FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand - kW(I)";
            }
            if ((obiscode == "0100020600FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand - kW(E)";
            }
            if ((obiscode == "0100010600FF") && (this.obsiatt == "05"))
            {
                this.data = "MD kW -Date & Time(I)";
            }
            if ((obiscode == "0100020600FF") && (this.obsiatt == "05"))
            {
                this.data = "MD kW -Date & Time(E)";
            }
            if ((obiscode == "0100010601FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ1(I)";
            }
            if ((obiscode == "0100020601FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ1(E)";
            }
            if ((obiscode == "0100010601FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ1kW -Date & Time(I)";
            }
            if ((obiscode == "0100020601FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ1kW -Date & Time(E)";
            }
            if ((obiscode == "0100010602FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ2(I)";
            }
            if ((obiscode == "0100020602FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ2(E)";
            }
            if ((obiscode == "0100010602FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ2kW -Date & Time(I)";
            }
            if ((obiscode == "0100020602FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ2kW -Date & Time(E)";
            }
            if ((obiscode == "0100010603FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ3(I)";
            }
            if ((obiscode == "0100020603FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ3(E)";
            }
            if ((obiscode == "0100010603FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ3kW -Date & Time(I)";
            }
            if ((obiscode == "0100020603FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ3kW -Date & Time(E)";
            }
            if ((obiscode == "0100010604FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ4(I)";
            }
            if ((obiscode == "0100020604FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ4(E)";
            }
            if ((obiscode == "0100010604FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ4kW -Date & Time(I)";
            }
            if ((obiscode == "0100020604FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ4kW -Date & Time(E)";
            }
            if ((obiscode == "0100010605FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ5(I)";
            }
            if ((obiscode == "0100020605FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ5(E)";
            }
            if ((obiscode == "0100010605FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ5kW -Date & Time(I)";
            }
            if ((obiscode == "0100020605FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ5kW -Date & Time(E)";
            }
            if ((obiscode == "0100010606FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ6(I)";
            }
            if ((obiscode == "0100020606FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ6(E)";
            }
            if ((obiscode == "0100010606FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ6kW -Date & Time(I)";
            }
            if ((obiscode == "0100020606FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ6kW -Date & Time(E)";
            }
            if ((obiscode == "0100010607FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ7(I)";
            }
            if ((obiscode == "0100020607FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ7(E)";
            }
            if ((obiscode == "0100010607FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ7kW -Date & Time(I)";
            }
            if ((obiscode == "0100020607FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ7kW -Date & Time(E)";
            }
            if ((obiscode == "0100010608FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ8(I)";
            }
            if ((obiscode == "0100020608FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kW-TZ8(E)";
            }
            if ((obiscode == "0100010608FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ8kW -Date & Time(I)";
            }
            if ((obiscode == "0100020608FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ8kW -Date & Time(E)";
            }
            if (obiscode == "0100090600FF")
            {
                this.data = "Maximum Demand -  kVA";
            }
            if (obiscode == "0100090600FF")
            {
                if (this.obsiatt == "02")
                {
                    this.data = "Maximum Demand -  kVA(I)";
                }
                else if (this.obsiatt == "05")
                {
                    this.data = "MD kVA  -Date & Time(I)";
                }
            }
            if (obiscode == "01000A0600FF")
            {
                if (this.obsiatt == "02")
                {
                    this.data = "Maximum Demand -  kVA(E)";
                }
                else if (this.obsiatt == "05")
                {
                    this.data = "MD kVA  -Date & Time(E)";
                }
            }
            if ((obiscode == "0100090601FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ1(I)";
            }
            if ((obiscode == "01000A0601FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ1(E)";
            }
            if ((obiscode == "0100090601FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ1kVA  -Date & Time(I)";
            }
            if ((obiscode == "01000A0601FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ1kVA  -Date & Time(E)";
            }
            if ((obiscode == "0100090602FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ2(I)";
            }
            if ((obiscode == "01000A0602FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ2(E)";
            }
            if ((obiscode == "0100090602FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ2kVA  -Date & Time(I)";
            }
            if ((obiscode == "01000A0602FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ2kVA  -Date & Time(E)";
            }
            if ((obiscode == "0100090603FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ3(I)";
            }
            if ((obiscode == "01000A0603FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ3(E)";
            }
            if ((obiscode == "0100090603FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ3kVA  -Date & Time(I)";
            }
            if ((obiscode == "01000A0603FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ3kVA  -Date & Time(E)";
            }
            if ((obiscode == "0100090604FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ4(I)";
            }
            if ((obiscode == "01000A0604FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ4(E)";
            }
            if ((obiscode == "0100090604FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ4kVA  -Date & Time(I)";
            }
            if ((obiscode == "01000A0604FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ4kVA  -Date & Time(E)";
            }
            if ((obiscode == "0100090605FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ5(I)";
            }
            if ((obiscode == "01000A0605FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ5(E)";
            }
            if ((obiscode == "0100090605FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ5kVA  -Date & Time(I)";
            }
            if ((obiscode == "01000A0605FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ5kVA  -Date & Time(E)";
            }
            if ((obiscode == "0100090606FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ6(I)";
            }
            if ((obiscode == "01000A0606FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ6(E)";
            }
            if ((obiscode == "0100090606FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ6kVA  -Date & Time(I)";
            }
            if ((obiscode == "01000A0606FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ6kVA  -Date & Time(E)";
            }
            if ((obiscode == "0100090607FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ7(I)";
            }
            if ((obiscode == "01000A0607FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ7(E)";
            }
            if ((obiscode == "0100090607FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ7kVA  -Date & Time(I)";
            }
            if ((obiscode == "01000A0607FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ7kVA  -Date & Time(E)";
            }
            if ((obiscode == "0100090608FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ8(I)";
            }
            if ((obiscode == "01000A0608FF") && (this.obsiatt == "02"))
            {
                this.data = "Maximum Demand kVA-TZ8(E)";
            }
            if ((obiscode == "0100090608FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ8kVA  -Date & Time(I)";
            }
            if ((obiscode == "01000A0608FF") && (this.obsiatt == "05"))
            {
                this.data = "MD TZ8kVA  -Date & Time(E)";
            }
            if (obiscode == "00005E5B0EFF")
            {
                this.data = "Cumulative Power ON Duration";
                // this.data = "Cumulative Power Failure Duration";
            }
            if (obiscode == "00005E5B00FF")
            {
                this.data = "Cumulative Tamper Count";
            }
            if (obiscode == "00005E5BFBFF")
            {
                this.data = "Monthly Tamper Count";
            }
            if (obiscode == "0000000100FF")
            {
                this.data = "Cumulative Billing Count";
            }
            if (obiscode == "0000600200FF")
            {
                this.data = "Cumulative Programming Count";
            }
            if (obiscode == "0100011D00FF")
            {
                this.data = "BlockKwhI";
            }
            if (obiscode == "0100021D00FF")
            {
                this.data = "BlockKwhE";
            }
            if (obiscode == "0100091D00FF")
            {
                this.data = "BlockKvahI";
            }
            if (obiscode == "01000A1D00FF")
            {
                this.data = "BlockKvahE";
            }
            if (obiscode == "01000D0000FF")
            {
                this.data = "Average Power Factor for Billing Period";
            }
            if (obiscode == "01000D0080FF")
            {
                this.data = "Average PF for Billing Period Export";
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
                this.data = "MinVoltage";
            }
            if (obiscode == "01001D0700FF")
            {
                this.data = "R-Ph Apparent Power";
            }
            if (obiscode == "0100310700FF")
            {
                this.data = "Y-Ph Apparent Power";
            }
            if (obiscode == "0100450700FF")
            {
                this.data = "B-Ph Apparent Power";
            }
            if (obiscode == "0100150700FF")
            {
                this.data = "R-Ph Active Power";
            }
            if (obiscode == "0100290700FF")
            {
                this.data = "Y-Ph Active Power";
            }
            if (obiscode == "01003D0700FF")
            {
                this.data = "B-Ph Active Power";
            }
            if (obiscode == "0100170700FF")
            {
                this.data = "R-Ph Reactive Power";
            }
            if (obiscode == "01002B0700FF")
            {
                this.data = "Y-Ph Reactive Power";
            }
            if (obiscode == "01003F0700FF")
            {
                this.data = "B-Ph Reactive Power";
            }
            if (obiscode == "0100030700FF")
            {
                this.data = "Signed Reactive Power-kVAr(+Lag,-Lead)";
            }
            if ((obiscode == "0100010400FF") && (this.obsiatt == "02"))
            {
                this.data = "Rising Demand - kW(I)";
            }
            if ((obiscode == "0100020400FF") && (this.obsiatt == "02"))
            {
                this.data = "Rising Demand - kW(E)";
            }
            if ((obiscode == "01000008FAFF") && (this.obsiatt == "02"))
            {
                this.data = "Rising Demand kW Time(I)";
            }
            if ((obiscode == "01000008FAFF") && (this.obsiatt == "02"))
            {
                this.data = "Rising Demand kW Time(E)";
            }
            if ((obiscode == "0100090400FF") && (this.obsiatt == "02"))
            {
                this.data = "Rising Demand - kva(I)";
            }
            if ((obiscode == "01000A0400FF") && (this.obsiatt == "02"))
            {
                this.data = "Rising Demand - kva(E)";
            }
            if ((obiscode == "01000008FAFF") && (this.obsiatt == "02"))
            {
                this.data = "Rising Demand kva Time(I)";
            }
            if ((obiscode == "01000008FAFF") && (this.obsiatt == "02"))
            {
                this.data = "Rising Demand kva Time(E)";
            }
            if (obiscode == "0100280600FF")
            {
                this.data = "Cumulative Kw MD(I)";
            }
            if (obiscode == "0100290600FF")
            {
                this.data = "Cumulative Kw MD(E)";
            }
            if (obiscode == "0100320600FF")
            {
                this.data = "Cumulative Kva MD(I)";
            }
            if (obiscode == "0100330600FF")
            {
                this.data = "Cumulative Kva MD(E)";
            }
            ///net
            if (obiscode == "0100100800FF")
            {
                this.data = "Cumulative Net Energy kWh(E)";
            }
            if (obiscode == "0100100801FF")
            {
                this.data = "Cumulative Net Energy kWh-TZ1(E)";
            }
            if (obiscode == "0100100802FF")
            {
                this.data = "Cumulative Net Energy kWh-TZ2(E)";
            }
            if (obiscode == "0100100803FF")
            {
                this.data = "Cumulative Net Energy kWh-TZ3(E)";
            }
            if (obiscode == "0100100804FF")
            {
                this.data = "Cumulative Net Energy kWh-TZ4(E)";
            }
            if (obiscode == "0100100805FF")
            {
                this.data = "Cumulative Net Energy kWh-TZ5(E)";
            }
            if (obiscode == "0100100806FF")
            {
                this.data = "Cumulative Net Energy kWh-TZ6(E)";
            }
            if (obiscode == "0100100807FF")
            {
                this.data = "Cumulative Net Energy kWh-TZ7(E)";
            }
            if (obiscode == "0100100808FF")
            {
                this.data = "Cumulative Net Energy kWh-TZ8(E)";
            }
            if (obiscode == "0100800800FF")
            {
                this.data = "Cumulative Net Energy kVAh(E)";
            }
            if (obiscode == "0100800801FF")
            {
                this.data = "Cumulative Net Energy kVAh-TZ1(E)";
            }
            if (obiscode == "0100800802FF")
            {
                this.data = "Cumulative Net Energy kVAh-TZ2(E)";
            }
            if (obiscode == "0100800803FF")
            {
                this.data = "Cumulative Net Energy kVAh-TZ3(E)";
            }
            if (obiscode == "0100800804FF")
            {
                this.data = "Cumulative Net Energy kVAh-TZ4(E)";
            }
            if (obiscode == "0100800805FF")
            {
                this.data = "Cumulative Net Energy kVAh-TZ5(E)";
            }
            if (obiscode == "0100800806FF")
            {
                this.data = "Cumulative Net Energy kVAh-TZ6(E)";
            }
            if (obiscode == "0100800807FF")
            {
                this.data = "Cumulative Net Energy kVAh-TZ7(E)";
            }
            if (obiscode == "0100800808FF")
            {
                this.data = "Cumulative Net Energy kVAh-TZ8(E)";
            }
            if (obiscode == "00005E6013FF")
            {
                this.data = "Metering Mode";
            }
            if (obiscode == "0100603282FF")
            {
                this.data = "Programmable MD";
            }
            if (obiscode == "0080AB8080FF")
            {
                this.data = "Billing Type";
            }
            if (obiscode == "000060030AFF")
            {
                this.data = "Load Limit Function Status";
            }
            if (obiscode == "0000110000FF")
            {
                this.data = "Load Limit Value (kW)";
            }
            if (obiscode == "00005E5B1BFF")
            {
                this.data = "Tamper status";
            }
            if (obiscode == "0000603209FF")
            {
                this.data = "Reset Mode";
            }
            if (obiscode == "01000908FAFF")
            {
                this.data = "Energy Type";
            }
            if (obiscode == "00005E5B82FF")
            {
                this.data = "No Supply";
            }
            if (obiscode == "00005E5B81FF")
            {
                this.data = "No Load";
            }
            if (obiscode == "0000600780FF")
            {
                this.data = "Reset Billing Period";
            }
            if (obiscode == "0100000303FF")
            {
                this.data = "kwhMeterConstant";
            }
            if (obiscode == "0100000304FF")
            {
                this.data = "kvarhMeterConstant";
            }
            if (obiscode == "0100000305FF")
            {
                this.data = "kvahMeterConstant";
            }
            if (obiscode == "0100000200FF")
            {
                this.data = "MeterVersion";
            }
            if (obiscode == "00005E5B80FF")
            {
                this.data = "Cumulative No Load Period";
            }
            if (obiscode == "00005E5B0FFF")
            {
                this.data = "Billing Power OFF Duration";
            }
            if (obiscode == "00005E5B07FF")
            {
                this.data = "Billing Power of Duration(E)";
            }
            if (obiscode == "00005E5B0DFF")
            {
                this.data = "Billing Power On Duration";
            }
            if (obiscode == "0100010880FF")
            {
                this.data = "kWh High Resloution(I)";
            }
            if (obiscode == "0100090880FF")
            {
                this.data = "kVAh High Resloution(I)";
            }
            if (obiscode == "0100050880FF")
            {
                this.data = "kVarh lag High Resloution(I)";
            }
            if (obiscode == "0100060880FF")
            {
                this.data = "kVarh lead High Resloution(I)";
            }
            if (obiscode == "0100020880FF")
            {
                this.data = "kWh High Resloution(E)";
            }
            if (obiscode == "01000A0880FF")
            {
                this.data = "kVAh High Resloution(E)";
            }
            if (obiscode == "0100070880FF")
            {
                this.data = "kVarh lag High Resloution(E)";
            }
            if (obiscode == "0100080880FF")
            {
                this.data = "kVarh lead High Resloution(E)";
            }
            if ((obiscode == "0100010200FF") && (this.obsiatt == "02"))
            {
                this.data = "Cumulative Active Maximum Demand(I)";
            }
            if ((obiscode == "0100090200FF") && (this.obsiatt == "02"))
            {
                this.data = "Cumulative Apparent Maximum Demand(I)";
            }
            if ((obiscode == "0100020200FF") && (this.obsiatt == "02"))
            {
                this.data = "Cumulative Active Maximum Demand(E)";
            }
            if ((obiscode == "01000A0200FF") && (this.obsiatt == "02"))
            {
                this.data = "Cumulative Apparent Maximum Demand(E)";
            }
            if (obiscode == "0100603380FF")
            {
                this.data = "R-Phase-VT Link Missing Count";
            }
            if (obiscode == "0100603381FF")
            {
                this.data = "Y-Phase-VT Link Missing Count";
            }
            if (obiscode == "0100603382FF")
            {
                this.data = "B-Phase-VT Link Missing Count";
            }
            if (obiscode == "0100603383FF")
            {
                this.data = "Over Voltage Count";
            }
            if (obiscode == "0100603384FF")
            {
                this.data = "Low Voltage Count";
            }
            if (obiscode == "0100603385FF")
            {
                this.data = "Voltage Unbalance Count";
            }
            if (obiscode == "0100603386FF")
            {
                this.data = "Phase-R CT Reverse Count";
            }
            if (obiscode == "0100603387FF")
            {
                this.data = "Phase-Y CT Reverse Count";
            }
            if (obiscode == "0100603388FF")
            {
                this.data = "Phase-B CT Reverse Count";
            }
            if (obiscode == "0100603389FF")
            {
                this.data = "Phase-R CT Open Count";
            }
            if (obiscode == "010060338AFF")
            {
                this.data = "Phase-Y CT Open Count";
            }
            if (obiscode == "010060338BFF")
            {
                this.data = "Phase-B CT Open Count";
            }
            if (obiscode == "010060338CFF")
            {
                this.data = "Current Unbalance Count";
            }
            if (obiscode == "010060338DFF")
            {
                this.data = "CT Bypass Count";
            }
            //if (obiscode == "010060338EFF")
            //{
            //    this.data = "Over Current Count";
            //}
            if (obiscode == "0100603392FF")
            {
                this.data = "Phase-R Over Current Count";
            }
            if (obiscode == "0100603393FF")
            {
                this.data = "Phase-Y Over Current Count";
            }
            if (obiscode == "0100603394FF")
            {
                this.data = "Phase-B Over Current Count";
            }
            if (obiscode == "010060338FFF")
            {
                this.data = "Magnet Count";
            }
            if (obiscode == "0100603390FF")
            {
                this.data = "Neutral Disturbance Count";
            }
            if (obiscode == "0100603391FF")
            {
                this.data = "Very Low PF Count";
            }
            if (obiscode == "0100603480FF")
            {
                this.data = "R-Phase-VT Link Missing Duration";
            }
            if (obiscode == "0100603481FF")
            {
                this.data = "Y-Phase-VT Link Missing Duration";
            }
            if (obiscode == "0100603482FF")
            {
                this.data = "B-Phase-VT Link Missing Duration";
            }
            if (obiscode == "0100603483FF")
            {
                this.data = "Over Voltage Duration";
            }
            if (obiscode == "0100603484FF")
            {
                this.data = "Low Voltage Duration";
            }
            if (obiscode == "0100603485FF")
            {
                this.data = "Voltage Unbalance Duration";
            }
            if (obiscode == "0100603486FF")
            {
                this.data = "Phase-R CT Reverse Duration";
            }
            if (obiscode == "0100603487FF")
            {
                this.data = "Phase-Y CT Reverse Duration";
            }
            if (obiscode == "0100603488FF")
            {
                this.data = "Phase-B CT Reverse Duration";
            }
            if (obiscode == "0100603489FF")
            {
                this.data = "Phase-R CT Open Duration";
            }
            if (obiscode == "010060348AFF")
            {
                this.data = "Phase-Y CT Open Duration";
            }
            if (obiscode == "010060348BFF")
            {
                this.data = "Phase-B CT Open Duration";
            }
            if (obiscode == "010060348CFF")
            {
                this.data = "Current Unbalance Duration";
            }
            if (obiscode == "010060348DFF")
            {
                this.data = "CT Bypass Duration";
            }
            //if (obiscode == "010060348EFF")
            //{
            //    this.data = "Over Current Duration";
            //}
            if (obiscode == "0100603492FF")
            {
                this.data = "Phase-R Over Current Duration";
            }
            if (obiscode == "0100603493FF")
            {
                this.data = "Phase-Y Over Current Duration";
            }
            if (obiscode == "0100603494FF")
            {
                this.data = "Phase-B Over Current Duration";
            }
            if (obiscode == "010060348FFF")
            {
                this.data = "Magnet Duration";
            }
            if (obiscode == "0100603490FF")
            {
                this.data = "Neutral Disturbance Duration";
            }
            if (obiscode == "0100603491FF")
            {
                this.data = "Very Low PF Duration";
            }
            if (obiscode == "0000600A01FF")
            {
                this.data = "Health Status";
            }
            if (obiscode == "0001600C05FF")
            {
                this.data = "Signal";
            }
            if (obiscode == "0000600F00FF")
            {
                this.data = "Event Sequence";
            }
            if (obiscode == "0000600F01FF")
            {
                this.data = "Event Sequence";
            }
            if (obiscode == "0000600F02FF")
            {
                this.data = "Event Sequence";
            }
            if (obiscode == "0000600F03FF")
            {
                this.data = "Event Sequence";
            }
            if (obiscode == "0000600F04FF")
            {
                this.data = "Event Sequence";
            }
            if (obiscode == "0000600F05FF")
            {
                this.data = "Event Sequence";
            }
            if (obiscode == "0000600F06FF")
            {
                this.data = "Event Sequence";
            }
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
        string[] ExtractedData = new string[0];
        private void button8_Click(object sender, EventArgs e)
        {
            Application.Exit();

        }

        private void dataGridView1_CellContentClick(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {

        }
    }
}

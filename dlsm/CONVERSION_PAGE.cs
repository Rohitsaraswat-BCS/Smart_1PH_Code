using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Configuration;
using System.IO;
using System.Collections;
using System.Windows.Forms;
using System.Globalization;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using System.Runtime.InteropServices;

namespace dlsm
{
    public partial class CONVERSION_PAGE : Form
    {
        public CONVERSION_PAGE()
        {
            InitializeComponent();
        }
        // string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        string[] mtrarray = new string[0];
        string[] rtcarray = new string[0];
        string[] consarray = new string[0];
        string[] zone1kwharray = new string[0];
        string[] zone2kwharray = new string[0];
        string[] zone3kwharray = new string[0];
        string[] currentactive = new string[0];
        string[] billzone1kwharray = new string[0];
        string[] billzone2kwharray = new string[0];
        string[] billzone3kwharray = new string[0];
        string[] currentbillactive = new string[0];
        string[] zone1mdarray = new string[0];
        string[] zone2mdarray = new string[0];
        string[] zone3mdarray = new string[0];
        string[] currentmdactive = new string[0];
        string[] billzone1mdarray = new string[0];
        string[] billtamparray = new string[0];
        //
        string MRIRTC1, MRIRTC, MeterSerialNumber1, select_table, KWMD, UpdateKWMD, Average_PF, UpdateMeterResetDate, MD_RESET_COUNT, UpdateMeterRDG_DT, UpdatePcDownloadingDate, UpdateKVAH;
        string MTR_LOC_CD, CONS_NO;
        int Index = 1, Index1;
        string[] AsciiByteArray = new string[178];
        int length;

        string seperater = "*";
        byte checksum = 0;
        string name = DateTime.Now.ToString("dd-MM-yyyy");

        string metersrno;
        string ipaddress;
        bool IsDateTimeFormat, isNum;
        float num, flkwmd;
        string MTR_NO, MRI_DT, CURR_RDG, MD_KW, AVG_PF, MF, MD_RESET_DT, RDG_DT, KVAH, MTR_TYP, DOWN_TIME, MasterAscii, metersrnostr, MFDate;
        /// <summary>
        /// 
        /// </summary>
        /// <param name="sender"></param>
        /// <param name="e"></param>
        private void button1_Click(object sender, EventArgs e)
        {
            progressBar1.Visible = true;
            OleDbConnection c = new OleDbConnection(ConnectionString);
            // string sql = string.Empty;
            if (c.State == ConnectionState.Closed)
                c.Open();
            //    OleDbConnection c = new OleDbConnection(ConfigurationManager.AppSettings["ConnectionString"]);
            Excel.Application appExl;
            Excel.Workbook workbook;
            Excel.Worksheet NwSheet;
            Excel.Range ShtRange;
            appExl = new Excel.Application();
            string datetimestamp = string.Format("{0:yyyy-MM-dd}", DateTime.Now);
            datetimestamp = datetimestamp.Substring(8, 2) + datetimestamp.Substring(5, 2) + datetimestamp.Substring(2, 2);

            if (progressBar1.Value >= 90)
                progressBar1.Value = 10;
            progressBar1.Value = progressBar1.Value + 10;
            string excelpath = @"C:\MRD\EXCEL\" + datetimestamp + ".xls";
            int row1 = 2;
            appExl = new Excel.Application();
            workbook = appExl.Workbooks.Add(Missing.Value);
            workbook = appExl.Workbooks.Add();
            NwSheet = (Excel.Worksheet)workbook.ActiveSheet;
            NwSheet.Cells[1, 1] = "Meter Serial No.";
            NwSheet.Cells[1, 2] = "ConsumerNo";
            NwSheet.Cells[1, 3] = "Meter Date";
            NwSheet.Cells[1, 4] = "Current TOD 1 Active Energy";
            NwSheet.Cells[1, 5] = "Current TOD 2 Active Energy";
            NwSheet.Cells[1, 6] = "Current TOD 3 Active Energy";
            NwSheet.Cells[1, 7] = "Current Active Energy";
            NwSheet.Cells[1, 8] = "Current TOD 1 MD KVA";
            NwSheet.Cells[1, 9] = "Current TOD 2 MD KVA";
            NwSheet.Cells[1, 10] = "Current TOD 3 MD KVA";
            NwSheet.Cells[1, 11] = "Current MD KVA";
            NwSheet.Cells[1, 12] = "Bill 1 TOD 1 Active Energy";
            NwSheet.Cells[1, 13] = "Bill 1 TOD 2 Active Energy";
            NwSheet.Cells[1, 14] = "Bill 1 TOD 3 Active Energy";
            NwSheet.Cells[1, 15] = "Bill 1 Active Energy";
            NwSheet.Cells[1, 16] = "Current TOD 1 MD KW";
            NwSheet.Cells[1, 17] = "Current TOD 2 MD KW";
            NwSheet.Cells[1, 18] = "Current TOD 3 MD KW";
            NwSheet.Cells[1, 19] = "Current MD KW";
            NwSheet.Cells[1, 20] = "Meter Type";
            NwSheet.Cells[1, 21] = "Current TOD 1 Apparent Energy";
            NwSheet.Cells[1, 22] = "Current TOD 2 Apparent Energy";
            NwSheet.Cells[1, 23] = "Current TOD 3 Apparent Energy";
            NwSheet.Cells[1, 24] = "Current Apparent Energy";
            NwSheet.Cells[1, 25] = "Bill 1 TOD 1 Apparent Energy";
            NwSheet.Cells[1, 26] = "Bill 1 TOD 2 Apparent Energy";
            NwSheet.Cells[1, 27] = "Bill 1 TOD 3 Apparent Energy";
            NwSheet.Cells[1, 28] = "Bill 1 Apparent Energy";
            NwSheet.Cells[1, 29] = "Current Reactive Lag Energy";
            NwSheet.Cells[1, 30] = "Current Reactive Lead Energy";
            NwSheet.Cells[1, 31] = "Bill 1 Reactive Lag Energy";
            NwSheet.Cells[1, 32] = "Bill 1 Reactive Lead Energy";
            NwSheet.Cells[1, 33] = "Bill 1 MD kVA";
            NwSheet.Cells[1, 34] = "Bill 1 MD kW";
            NwSheet.Cells[1, 35] = "BILL 1 Tamper Count";
            NwSheet.Cells[1, 36] = "Clem Name";
            NwSheet.Cells[1, 37] = "Reset Count";
            NwSheet.Cells[1, 38] = "Security";
            NwSheet.Cells[1, 39] = "Meter_Make";

            //((Excel.Range)NwSheet.Cells[1, 1]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 1]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 1]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 2]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 2]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 2]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 3]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 3]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 3]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 4]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 4]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 4]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 5]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 5]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 5]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 6]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 6]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 6]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 7]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 7]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 7]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 8]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 8]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 8]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 9]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 9]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 9]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 10]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 10]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 10]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 11]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 11]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 11]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 12]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 12]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 12]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 13]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 13]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 13]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 14]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 14]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 14]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 15]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 15]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 15]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 16]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 16]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 16]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 17]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 17]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 17]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 18]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 18]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 18]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 19]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 19]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 19]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 20]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 20]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 20]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 21]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 21]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 21]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 22]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 22]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 22]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 23]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 23]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 23]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 24]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 24]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 24]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 25]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 25]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 25]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 26]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 26]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 26]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 27]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 27]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 27]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 28]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 28]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 28]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 29]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 29]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 29]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 30]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 30]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 30]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 31]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 31]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 31]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 32]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 32]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 32]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 33]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 33]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 33]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 34]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 34]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 34]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 34]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 34]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 34]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 35]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 35]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 35]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 36]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 36]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 36]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 37]).EntireRow.Font.Bold = true;
            ////((Excel.Range)NwSheet.Cells[1, 37]).EntireRow.Font.Color = Color.Pink;
            ////((Excel.Range)NwSheet.Cells[1, 37]).Interior.Color = Color.Green;
            //((Excel.Range)NwSheet.Cells[1, 38]).EntireRow.Font.Bold = true;
            //((Excel.Range)NwSheet.Cells[1, 38]).EntireRow.Font.Color = Color.Pink;
            //((Excel.Range)NwSheet.Cells[1, 38]).Interior.Color = Color.Green;
            mtrarray = new string[0];
            rtcarray = new string[0];
            consarray = new string[0];
            zone1kwharray = new string[0];
            zone2kwharray = new string[0];
            zone3kwharray = new string[0];
            currentactive = new string[0];
            billzone1kwharray = new string[0];
            billzone2kwharray = new string[0];
            billzone3kwharray = new string[0];
            currentbillactive = new string[0];
            zone1mdarray = new string[0];
            zone2mdarray = new string[0];
            zone3mdarray = new string[0];
            currentmdactive = new string[0];
            billzone1mdarray = new string[0];
            billtamparray = new string[0];
            string InstanseCounter = "Select COUNT(*) FROM GeneralTbl";
            // c.Open();
            OleDbCommand cmd = new OleDbCommand(InstanseCounter, c);
            Index1 = (Int32)cmd.ExecuteScalar();
            c.Close();
            int i = 1;
            int r = 2;
            if (Index1 > 0 && Index1 != null)
            {

                //  while (i < Index1 + 1)
                // {
                for (int t = 0; t < dataGridView6.Rows.Count; t++)
                {
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + dataGridView6.Rows[t].Cells[1].Value.ToString() + "' AND [MeterSerialNo] = '" + dataGridView6.Rows[t].Cells[0].Value.ToString() + "'";
                    c.Open();
                    cmd = new OleDbCommand(query, c);
                    Index1 = Convert.ToInt32((cmd.ExecuteScalar().ToString()));
                    c.Close();
                    Index1 = i;
                    if (progressBar1.Value >= 90)
                        progressBar1.Value = 10;
                    progressBar1.Value = progressBar1.Value + 10;
                    try
                    {
                        metersrno = "SELECT MeterSerialNo FROM GeneralTbl where Index LIKE'" + i + "'";
                        c.Open();
                        cmd = new OleDbCommand(metersrno, c);
                        MeterSerialNumber1 = (String)cmd.ExecuteScalar();
                    }

                    catch (Exception)
                    {
                        if (MeterSerialNumber1 == null)
                        {
                            // MeterSerialNumber1 = "000000";
                        }
                    }
                    if (MeterSerialNumber1 != null)
                    {
                        Array.Resize(ref mtrarray, mtrarray.Length + 1);
                        mtrarray[mtrarray.Length - 1] = MeterSerialNumber1;
                        c.Close();
                        //select_table = "SELECT ConsumerID FROM UploadTxtfile where MeterserialNo LIKE'" + MeterSerialNumber1 + "'";
                        //c.Open();
                        //cmd = new OleDbCommand(select_table, c);
                        //string con = (String)cmd.ExecuteScalar();
                        //c.Close();
                        string con = " ";
                        if (con == " ")
                        {
                            con = "000000";
                        }
                        if (con == null)
                        {
                            con = "000000";
                        }
                        int LengthOFconByte = con.Length;
                        if (LengthOFconByte <= 10)
                        {
                            //    if (LengthOFCoverOpenByte < 6)
                            //  {
                            int NoOfZeros = 10 - LengthOFconByte;
                            //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                            for (int i1 = 1; i1 <= NoOfZeros; i1++)
                            {
                                con = con + " ";
                            }

                        }
                        Array.Resize(ref consarray, consarray.Length + 1);
                        consarray[consarray.Length - 1] = con;
                        select_table = "SELECT RTC FROM GeneralTbl where Index LIKE'" + i + "'";
                        c.Open();
                        //cmd = new OleDbCommand(select_table, c);
                        string ReadingDate = "";
                        //
                        //c.Open();
                        DataSet ds2 = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da2 = new OleDbDataAdapter(select_table, c);
                        da2.Fill(ds2, "Billing13");
                        cmd = new OleDbCommand(select_table, c);
                        c.Close();
                        string rtcstr1 = "";
                        if (ds2.Tables["Billing13"].Rows.Count >= 1)
                        {
                            //  KWHstr1 = (String)cmd.ExecuteScalar();
                            rtcstr1 = ds2.Tables["Billing13"].Rows[0][0].ToString();
                            if (rtcstr1 == "")
                            {
                                rtcstr1 = "N/A";
                            }
                        }
                        else
                        {
                            rtcstr1 = "N/A";
                        }
                        ReadingDate = rtcstr1;
                        //string dd = ReadingDate.Substring(0, 2);
                        //if (dd.Length == 1)
                        //{
                        //    dd = "0" + dd;
                        //}
                        //string mm = ReadingDate.Substring(3, 2);
                        //if (mm.Length == 1)
                        //{
                        //    mm = "0" + mm;
                        //}
                        //ReadingDate = dd + mm + "20" + ReadingDate.Substring(6, 2);
                        Array.Resize(ref rtcarray, rtcarray.Length + 1);
                        rtcarray[rtcarray.Length - 1] = ReadingDate;
                        select_table = "SELECT [Cumulative Energy kWh-TZ1] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'Present'";
                        c.Open();
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        DataSet ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string KWHstr1 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //  KWHstr1 = (String)cmd.ExecuteScalar();
                            KWHstr1 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (KWHstr1 == "")
                            {
                                KWHstr1 = "N/A";
                            }
                        }
                        else
                        {
                            KWHstr1 = "N/A";
                        }
                        // cmd = new OleDbCommand(select_table, c);
                        // string KWHstr1 = (String)cmd.ExecuteScalar();
                        Array.Resize(ref zone1kwharray, zone1kwharray.Length + 1);
                        zone1kwharray[zone1kwharray.Length - 1] = KWHstr1;
                        select_table = "SELECT [Cumulative Energy kWh-TZ2] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'Present'";
                        // c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string KWHstr2 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // KWHstr2 = (String)cmd.ExecuteScalar();
                            KWHstr2 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (KWHstr2 == "")
                            {
                                KWHstr2 = "N/A";
                            }
                        }
                        else
                        {
                            KWHstr2 = "N/A";
                        }
                        //  cmd = new OleDbCommand(select_table, c);
                        //   string KWHstr2 = (String)cmd.ExecuteScalar();
                        Array.Resize(ref zone2kwharray, zone2kwharray.Length + 1);
                        zone2kwharray[zone2kwharray.Length - 1] = KWHstr2;
                        select_table = "SELECT [Cumulative Energy kWh-TZ3] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'Present'";
                        //  c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string KWHstr3 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // KWHstr3 = (String)cmd.ExecuteScalar();
                            KWHstr3 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (KWHstr3 == "")
                            {
                                KWHstr3 = "N/A";
                            }
                        }
                        else
                        {
                            KWHstr3 = "N/A";
                        }
                        //  cmd = new OleDbCommand(select_table, c);
                        // string KWHstr3 = (String)cmd.ExecuteScalar();
                        Array.Resize(ref zone3kwharray, zone3kwharray.Length + 1);
                        zone3kwharray[zone3kwharray.Length - 1] = KWHstr3;
                        select_table = "SELECT [Cumulative Energy kWh] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'Present'";
                        //  c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string curentaciveenerygy = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // curentaciveenerygy = (String)cmd.ExecuteScalar();
                            curentaciveenerygy = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (curentaciveenerygy == "")
                            {
                                curentaciveenerygy = "N/A";
                            }
                        }
                        else
                        {
                            curentaciveenerygy = "N/A";
                        }
                        //  cmd = new OleDbCommand(select_table, c);
                        //  string curentaciveenerygy = (String)cmd.ExecuteScalar();
                        //  string curentaciveenerygy = "0";
                        string curtod1kva = "0";
                        string curtod2kva = "0";
                        string curtod3kva = "0";
                        string currkva = "0";
                        select_table = "SELECT [Cumulative Energy kWh-TZ1] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'H1'";
                        //  c.Open();
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string billKWHstr1 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //  billKWHstr1 = (String)cmd.ExecuteScalar();
                            billKWHstr1 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (billKWHstr1 == "")
                            {
                                billKWHstr1 = "N/A";
                            }
                        }
                        else
                        {
                            billKWHstr1 = "N/A";
                        }
                        //   cmd = new OleDbCommand(select_table, c);
                        //   string billKWHstr1 = (String)cmd.ExecuteScalar();
                        Array.Resize(ref billzone1kwharray, billzone1kwharray.Length + 1);
                        billzone1kwharray[billzone1kwharray.Length - 1] = billKWHstr1;
                        select_table = "SELECT [Cumulative Energy kWh-TZ2] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'H1'";
                        // c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string billKWHstr2 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // billKWHstr2 = (String)cmd.ExecuteScalar();
                            billKWHstr2 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (billKWHstr2 == "")
                            {
                                billKWHstr2 = "N/A";
                            }
                        }
                        else
                        {
                            billKWHstr2 = "N/A";
                        }
                        // cmd = new OleDbCommand(select_table, c);
                        //  string billKWHstr2 = (String)cmd.ExecuteScalar();
                        Array.Resize(ref billzone2kwharray, billzone2kwharray.Length + 1);
                        billzone2kwharray[billzone2kwharray.Length - 1] = billKWHstr2;
                        select_table = "SELECT [Cumulative Energy kWh-TZ3] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'H1'";
                        //   c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string billKWHstr3 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // billKWHstr3 = (String)cmd.ExecuteScalar();
                            billKWHstr3 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (billKWHstr3 == "")
                            {
                                billKWHstr3 = "N/A";
                            }
                        }
                        else
                        {
                            billKWHstr3 = "N/A";
                        }
                        //   cmd = new OleDbCommand(select_table, c);
                        //   string billKWHstr3 = (String)cmd.ExecuteScalar();
                        Array.Resize(ref billzone3kwharray, billzone3kwharray.Length + 1);
                        billzone3kwharray[billzone3kwharray.Length - 1] = billKWHstr3;
                        select_table = "SELECT [Cumulative Energy kWh] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'H1'";
                        //  c.Open();
                        ds = new DataSet();
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string currentbillKWHstr = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            currentbillKWHstr = (String)cmd.ExecuteScalar();
                            currentbillKWHstr = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (currentbillKWHstr == "")
                            {
                                currentbillKWHstr = "N/A";
                            }
                        }
                        else
                        {
                            currentbillKWHstr = "N/A";
                        }
                        // cmd = new OleDbCommand(select_table, c);
                        // string currentbillKWHstr = (String)cmd.ExecuteScalar();
                        //string currentbillKWHstr = "0.00";
                        select_table = "SELECT [Maximum Demand kW-TZ1] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'Present'";
                        //   c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string MDstr1 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            MDstr1 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (MDstr1 == "")
                            {
                                MDstr1 = "N/A";
                            }
                            //  MDstr1 = (String)cmd.ExecuteScalar();
                        }
                        else
                        {
                            MDstr1 = "N/A";
                        }
                        //  cmd = new OleDbCommand(select_table, c);
                        //  string MDstr1 = (String)cmd.ExecuteScalar();
                        //  MDstr1 = MDstr1.Remove(MDstr1.Length - 16);
                        Array.Resize(ref zone1mdarray, zone1mdarray.Length + 1);
                        zone1mdarray[zone1mdarray.Length - 1] = MDstr1;
                        select_table = "SELECT [Maximum Demand kW-TZ2] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'Present'";
                        //   c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        cmd = new OleDbCommand(select_table, c);
                        string MDstr2 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //  MDstr2 = (String)cmd.ExecuteScalar();
                            MDstr2 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (MDstr2 == "")
                            {
                                MDstr2 = "N/A";
                            }
                        }
                        else
                        {
                            MDstr2 = "N/A";
                        }
                        //  cmd = new OleDbCommand(select_table, c);
                        //  string MDstr2 = (String)cmd.ExecuteScalar();
                        // MDstr2 = MDstr2.Remove(MDstr2.Length - 16);
                        Array.Resize(ref zone2mdarray, zone2mdarray.Length + 1);
                        zone2mdarray[zone2mdarray.Length - 1] = MDstr2;
                        select_table = "SELECT [Maximum Demand kW-TZ3] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'Present'";
                        //   c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        //  cmd = new OleDbCommand(select_table, c);
                        string MDstr3 = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //   MDstr3 = (String)cmd.ExecuteScalar();
                            MDstr3 = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (MDstr3 == "")
                            {
                                MDstr3 = "N/A";
                            }
                        }
                        else
                        {
                            MDstr3 = "N/A";
                        }
                        //  cmd = new OleDbCommand(select_table, c);
                        //  string MDstr3 = (String)cmd.ExecuteScalar();
                        //  MDstr3 = MDstr3.Remove(MDstr3.Length - 16);
                        Array.Resize(ref zone3mdarray, zone3mdarray.Length + 1);
                        zone3mdarray[zone3mdarray.Length - 1] = MDstr3;
                        select_table = "SELECT [Maximum Demand - kW] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'Present'";
                        //   c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        //  cmd = new OleDbCommand(select_table, c);
                        string curentaciveMD = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //  curentaciveMD = (String)cmd.ExecuteScalar();
                            curentaciveMD = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (curentaciveMD == "")
                            {
                                curentaciveMD = "N/A";
                            }
                        }
                        else
                        {
                            curentaciveMD = "N/A";
                        }
                        // cmd = new OleDbCommand(select_table, c);
                        //  string curentaciveMD = (String)cmd.ExecuteScalar();
                        //  curentaciveMD = curentaciveMD.Remove(curentaciveMD.Length - 16);
                        // string curentaciveMD = "0.00";
                        select_table = "SELECT [METER TYPE] FROM GeneralTbl where Index LIKE'" + i + "'";
                        //   c.Open();
                        //   cmd = new OleDbCommand(select_table, c);
                        // string makee = "";
                        ds = new DataSet();
                        // c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        //  cmd = new OleDbCommand(select_table, c);
                        string metertypr = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //   billtampcnt = (String)cmd.ExecuteScalar();
                            metertypr = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (metertypr == "")
                            {
                                metertypr = "N/A";
                            }
                        }
                        else
                        {
                            metertypr = "N/A";
                        }
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        // string metertypr = "1P-2W";
                        string tod1appenterygy = "0";
                        string tod2appenterygy = "0";
                        string tod3appenterygy = "0";
                        string currentappenterygy = "0";
                        string billtod1appenterygy = "0";
                        string billtod2appenterygy = "0";
                        string billtod3appenterygy = "0";
                        string billcurrentappenterygy = "0";
                        string currentreactivelead = "0";
                        string currentreactivelag = "0";
                        string billcurrentreactivelead = "0";
                        string billcurrentreactivelag = "0";
                        string bill1kvamd = "0";
                        select_table = "SELECT [Maximum Demand kW-TZ1] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'H1'";
                        //   c.Open();
                        ds = new DataSet();
                        //  c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        //  cmd = new OleDbCommand(select_table, c);
                        string bill1kwmd = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //  bill1kwmd = (String)cmd.ExecuteScalar();
                            bill1kwmd = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (bill1kwmd == "")
                            {
                                bill1kwmd = "N/A";
                            }
                        }
                        else
                        {
                            bill1kwmd = "N/A";
                        }
                        //  cmd = new OleDbCommand(select_table, c);
                        // string bill1kwmd = (String)cmd.ExecuteScalar();
                        // bill1kwmd = bill1kwmd.Remove(bill1kwmd.Length - 16);
                        Array.Resize(ref billzone1mdarray, billzone1mdarray.Length + 1);
                        billzone1mdarray[billzone1mdarray.Length - 1] = bill1kwmd;
                        select_table = "SELECT [Monthly Tamper Count] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                        select_table = select_table + " and [History] = 'H1'";
                        ds = new DataSet();
                        // c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        //  cmd = new OleDbCommand(select_table, c);
                        string billtampcnt = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //   billtampcnt = (String)cmd.ExecuteScalar();
                            billtampcnt = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (billtampcnt == "")
                            {
                                billtampcnt = "N/A";
                            }
                        }
                        else
                        {
                            billtampcnt = "N/A";
                        }
                        Array.Resize(ref billtamparray, billtamparray.Length + 1);
                        billtamparray[billtamparray.Length - 1] = billtampcnt;
                        string clemname = "0";
                        string resstcnt = "0";
                        string security = "SEC-PASSED";
                        select_table = "SELECT MeterDetail FROM GeneralTbl where Index LIKE'" + i + "'";
                        //   c.Open();
                        //   cmd = new OleDbCommand(select_table, c);
                        // string makee = "";
                        ds = new DataSet();
                        // c.Open();
                        //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(select_table, c);
                        da.Fill(ds, "Billing1");
                        //  cmd = new OleDbCommand(select_table, c);
                        string makee = "";
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //   billtampcnt = (String)cmd.ExecuteScalar();
                            makee = ds.Tables["Billing1"].Rows[0][0].ToString();
                            if (makee == "")
                            {
                                makee = "N/A";
                            }
                        }
                        else
                        {
                            makee = "N/A";
                        }
                        c.Close();
                        c.Close();
                        NwSheet.Cells[r, 1] = MeterSerialNumber1;
                        NwSheet.Cells[r, 2] = con;
                        NwSheet.Cells[r, 3] = ReadingDate;
                        NwSheet.Cells[r, 4] = KWHstr1;
                        NwSheet.Cells[r, 5] = KWHstr2;
                        NwSheet.Cells[r, 6] = KWHstr3;
                        NwSheet.Cells[r, 7] = curentaciveenerygy;
                        NwSheet.Cells[r, 8] = curtod1kva;
                        NwSheet.Cells[r, 9] = curtod2kva;
                        NwSheet.Cells[r, 10] = curtod3kva;
                        NwSheet.Cells[r, 11] = currkva;
                        NwSheet.Cells[r, 12] = billKWHstr1;
                        NwSheet.Cells[r, 13] = billKWHstr2;
                        NwSheet.Cells[r, 14] = billKWHstr3;
                        NwSheet.Cells[r, 15] = currentbillKWHstr;
                        NwSheet.Cells[r, 16] = MDstr1;
                        NwSheet.Cells[r, 17] = MDstr2;
                        NwSheet.Cells[r, 18] = MDstr3;
                        NwSheet.Cells[r, 19] = curentaciveMD;
                        NwSheet.Cells[r, 20] = metertypr;
                        NwSheet.Cells[r, 21] = tod1appenterygy;
                        NwSheet.Cells[r, 22] = tod2appenterygy;
                        NwSheet.Cells[r, 23] = tod3appenterygy;
                        NwSheet.Cells[r, 24] = currentappenterygy;
                        //NwSheet.Cells[r, 25] = zone1mdarray[r];
                        //NwSheet.Cells[r, 26] = zone2mdarray[r];
                        //NwSheet.Cells[r, 27] = zone3mdarray[r];
                        //NwSheet.Cells[r, 28] = curentaciveMD;
                        //NwSheet.Cells[r, 29] = currentappenterygy;
                        NwSheet.Cells[r, 25] = billtod1appenterygy;
                        NwSheet.Cells[r, 26] = billtod2appenterygy;
                        NwSheet.Cells[r, 27] = billtod3appenterygy;
                        NwSheet.Cells[r, 28] = billcurrentappenterygy;
                        NwSheet.Cells[r, 29] = currentreactivelead;
                        NwSheet.Cells[r, 30] = currentreactivelag;
                        NwSheet.Cells[r, 31] = billcurrentreactivelead;
                        NwSheet.Cells[r, 32] = billcurrentreactivelag;
                        NwSheet.Cells[r, 33] = bill1kvamd;
                        NwSheet.Cells[r, 34] = bill1kwmd;
                        NwSheet.Cells[r, 35] = billtampcnt;
                        NwSheet.Cells[r, 36] = clemname;
                        NwSheet.Cells[r, 37] = resstcnt;
                        NwSheet.Cells[r, 38] = security;
                        NwSheet.Cells[r, 39] = makee;
                        i++;
                        r++;
                    }
                }

                //for (int r = 0; r <= mtrarray.Length; r++)
                //{
                //    NwSheet.Cells[r+1, 1] = mtrarray[r];
                //    NwSheet.Cells[r + 1, 2] = consarray[r];
                //    NwSheet.Cells[r + 1, 3] = rtcarray[r];
                //    NwSheet.Cells[r + 1, 4] = zone1kwharray[r];
                //    NwSheet.Cells[r + 1, 5] = zone2kwharray[r];
                //    NwSheet.Cells[r + 1, 6] = zone3kwharray[r];
                //    NwSheet.Cells[r + 1, 7] = curentaciveenerygy;
                //    NwSheet.Cells[r + 1, 8] = curtod1kva;
                //    NwSheet.Cells[r + 1, 9] = curtod1kva;
                //    NwSheet.Cells[r + 1, 10] = curtod1kva;
                //    NwSheet.Cells[r + 1, 11] = curkva;
                //    NwSheet.Cells[r + 1, 12] = billzone1kwharray[r];
                //    NwSheet.Cells[r + 1, 13] = billzone1kwharray[r];
                //    NwSheet.Cells[r + 1, 14] = billzone1kwharray[r];
                //    NwSheet.Cells[r + 1, 15] = currentbillKWHstr;
                //    NwSheet.Cells[r + 1, 16] = zone1mdarray[r];
                //    NwSheet.Cells[r + 1, 17] = zone2mdarray[r];
                //    NwSheet.Cells[r + 1, 18] = zone3mdarray[r];
                //    NwSheet.Cells[r + 1, 19] = curentaciveMD;
                //    NwSheet.Cells[r + 1, 20] = metertypr;
                //    NwSheet.Cells[r + 1, 21] = tod1appenterygy[r];
                //    NwSheet.Cells[r + 1, 22] = mtrarray[r];
                //    NwSheet.Cells[r + 1, 23] = consarray[r];
                //    NwSheet.Cells[r + 1, 24] = mtrarray[r];
                //    NwSheet.Cells[r + 1, 25] = consarray[r];
                //    NwSheet.Cells[r + 1, 26] = mtrarray[r];
                //    NwSheet.Cells[r + 1, 27] = consarray[r];
                //    NwSheet.Cells[r + 1, 28] = mtrarray[r];
                //    NwSheet.Cells[r + 1, 29] = consarray[r];
                //    NwSheet.Cells[r + 1, 30] = mtrarray[r];
                //    NwSheet.Cells[r + 1, 31] = consarray[r];
                //    NwSheet.Cells[r + 1, 32] = mtrarray[r];
                //    NwSheet.Cells[r + 1, 33] = consarray[r];
                //    NwSheet.Cells[r + 1, 34] = mtrarray[r];

                //}
                // if (progressBar1.Value >= 90)
                progressBar1.Value = 100;
                //  progressBar1.Value = progressBar1.Value + 10;
                MessageBox.Show(" Excel File Created Sucessfully.....");
                if (!System.IO.Directory.Exists("C:\\MRD\\EXCEL"))
                {

                    System.IO.Directory.CreateDirectory("C:\\MRD\\EXCEL");
                }
                workbook.SaveAs(excelpath, ConflictResolution: Excel.XlSaveConflictResolution.xlLocalSessionChanges);
                workbook = appExl.Workbooks.Open(excelpath, Missing.Value, Missing.Value,
                   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value);
                appExl.Visible = true;
                appExl.UserControl = true;
            }
            else
            {
                MessageBox.Show(" No Record Present!!!!!!..");
            }
        }
        public void allmeter()
        {
            string name1 = name.Substring(0, 2) + name.Substring(3, 2) + name.Substring(8, 2);

            OleDbConnection c = new OleDbConnection(ConnectionString);

            if (c.State == ConnectionState.Closed)
                c.Open();

            string InstanseCounter = "Select COUNT(*) FROM GeneralTbl";

            OleDbCommand cmd = new OleDbCommand(InstanseCounter, c);
            Index1 = (Int32)cmd.ExecuteScalar();
            c.Close();
            //  OracleConnection conn = new OracleConnection();
            //   conn.ConnectionString =
            //               "Data Source=SIDHI ;" +
            //               "User id=Genus;" +
            //"Password=suneg_jadon;";
            //conn.Open();
            int i = 1;
            // while (i < Index1 + 1)
            for (int t = 0; t < dataGridView6.Rows.Count; t++)
            {
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + dataGridView6.Rows[t].Cells[1].Value.ToString() + "' AND [MeterSerialNo] = '" + dataGridView6.Rows[t].Cells[0].Value.ToString() + "'";
                c.Open();
                cmd = new OleDbCommand(query, c);
                Index1 = Convert.ToInt32((cmd.ExecuteScalar().ToString()));
                c.Close();
                i = Index1;
                try
                {
                    metersrno = "SELECT MeterSerialNo FROM GeneralTbl where Index LIKE'" + i + "'";
                    c.Open();
                    cmd = new OleDbCommand(metersrno, c);
                    MeterSerialNumber1 = (String)cmd.ExecuteScalar();
                }
                catch (Exception)
                {
                    if (MeterSerialNumber1 == null)
                    {
                        // MeterSerialNumber1 = "000000";
                    }
                }
                string[] arry = new string[13] { "Present", "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12" };
                ///sorting for time//
                DataSet ds = new DataSet();
                string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + i + " order by  [Timesec] DESC";
                OleDbDataAdapter da = new OleDbDataAdapter(sql1, c);
                da.Fill(ds, "Billing12");
                int Cnum;
                string dbQuery1 = "DELETE * FROM Billing_Profile";
                cmd = new OleDbCommand(dbQuery1, c);
                cmd.ExecuteNonQuery();
                string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile";
                //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, c);
                DataTable tempdtt11 = new DataTable();
                tempdaa11.Fill(tempdtt11);
                int BillIndex1;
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


                //for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                for (int Rnum = ds.Tables["Billing12"].Rows.Count - 1; Rnum >= 0; Rnum--)
                {
                    string IndexValue = "INSERT INTO Billing_Profile ([Temp_Index],[Index],[History]) VALUES(" + BillIndex1 + "," + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ",'" + arry[Rnum].ToString() + "')";
                    cmd = new OleDbCommand(IndexValue, c);
                    cmd.ExecuteScalar();
                    // DataRow dr = dt.NewRow();
                    for (Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                    {
                        string namee = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                        if (namee != "History" && name != "Timesec")
                        {
                            IndexValue = "UPDATE  Billing_Profile SET [" + namee + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";
                            cmd = new OleDbCommand(IndexValue, c);
                            cmd.ExecuteScalar();

                        }
                    }

                    BillIndex1++;
                }
                c.Close();
                if (MeterSerialNumber1 != null)
                {
                    //  select_table = "SELECT Location FROM UploadTxtfile where MeterserialNo LIKE'" + MeterSerialNumber1 + "'";
                    c.Open();
                    // cmd = new OleDbCommand(select_table, c);
                    // string mtloc = (String)cmd.ExecuteScalar();
                    string mtloc = " ";
                    c.Close();
                    if (mtloc == " ")
                    {
                        mtloc = "000000";

                    }
                    int LengthOFmtlocByte = mtloc.Length;
                    if (LengthOFmtlocByte <= 10)
                    {
                        //    if (LengthOFCoverOpenByte < 6)
                        //  {
                        int NoOfZeros = 10 - LengthOFmtlocByte;
                        //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                        for (int i1 = 1; i1 <= NoOfZeros; i1++)
                        {
                            mtloc = mtloc + " ";
                        }

                    }

                    MasterAscii = MasterAscii + mtloc + seperater;
                    length = MasterAscii.Length;
                    /********************conid*********************/
                    // select_table = "SELECT ConsumerID FROM UploadTxtfile where MeterserialNo LIKE'" + MeterSerialNumber1 + "'";
                    c.Open();
                    // cmd = new OleDbCommand(select_table, c);
                    // string con = (String)cmd.ExecuteScalar();
                    string con = " ";
                    c.Close();
                    if (con == " ")
                    {
                        con = "000000";
                    }
                    int LengthOFconByte = con.Length;
                    if (LengthOFconByte <= 10)
                    {
                        //    if (LengthOFCoverOpenByte < 6)
                        //  {
                        int NoOfZeros = 10 - LengthOFconByte;
                        //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                        for (int i1 = 1; i1 <= NoOfZeros; i1++)
                        {
                            con = con + " ";
                        }

                    }

                    MasterAscii = MasterAscii + con + seperater;
                    length = MasterAscii.Length;
                    /***************MTR_NO***************************/
                    try
                    {
                        select_table = "SELECT MeterSerialNo FROM GeneralTbl where Index LIKE'" + i + "'";
                        c.Open();
                        cmd = new OleDbCommand(select_table, c);
                        MeterSerialNumber1 = (String)cmd.ExecuteScalar();
                    }
                    catch (Exception)
                    {
                        if (MeterSerialNumber1 == null)
                        {
                            MeterSerialNumber1 = "000000";
                        }
                    }
                    c.Close();
                    int LengthOFmtsrByte = MeterSerialNumber1.Length;
                    if (LengthOFmtsrByte <= 10)
                    {
                        //    if (LengthOFCoverOpenByte < 6)
                        //  {
                        int NoOfZeros = 10 - LengthOFmtsrByte;
                        //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                        for (int i1 = 1; i1 <= NoOfZeros; i1++)
                        {
                            MeterSerialNumber1 = MeterSerialNumber1 + " ";
                        }

                    }

                    MasterAscii = MasterAscii + MeterSerialNumber1 + seperater;
                    length = MasterAscii.Length;

                    /***************MRI_DT********************************/
                    try
                    {
                        select_table = "SELECT RTC FROM GeneralTbl where Index LIKE'" + i + "'";
                        c.Open();
                        cmd = new OleDbCommand(select_table, c);
                        MRIRTC1 = (String)cmd.ExecuteScalar();
                    }
                    catch (Exception)
                    {
                        // if (MRIRTC1 == null)
                        // {
                        MRIRTC1 = "--/--/---- --:--";
                        // }
                    }
                    c.Close();
                    MRIRTC1 = MRIRTC1.Substring(0, 16);
                    MasterAscii = MasterAscii + MRIRTC1 + seperater;
                    length = MasterAscii.Length;

                    /***************CURR_RDG  ***************************/
                    /***************CURR_RDG  **************5*************/

                    select_table = "SELECT [Cumulative Energy kWh] FROM Billing_Profile where Index LIKE'" + i + "'";
                    select_table = select_table + " and [History] = 'Present'";
                    c.Open();
                    // cmd = new OleDbCommand(select_table, c);
                    // string KWHstr = (String)cmd.ExecuteScalar();
                    ds = new DataSet();
                    //  c.Open();
                    //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(select_table, c);
                    da.Fill(ds, "Billing1");
                    cmd = new OleDbCommand(select_table, c);
                    string KWHstr = "";
                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {
                        //  KWHstr1 = (String)cmd.ExecuteScalar();
                        KWHstr = ds.Tables["Billing1"].Rows[0][0].ToString();
                        if (KWHstr == "")
                        {
                            KWHstr = "0";
                        }
                    }
                    else
                    {
                        KWHstr = "0";
                    }
                    c.Close();
                    KWHstr = KWHstr.Replace("kWh", "");
                    isNum = float.TryParse(KWHstr, out  num);
                    if (isNum)
                    {
                        float KWH = float.Parse(KWHstr);
                        CURR_RDG = (KWH * 100).ToString("0000000000");
                    }
                    else { CURR_RDG = "0000000000"; }
                    MasterAscii = MasterAscii + CURR_RDG + "k" + seperater;
                    length = MasterAscii.Length;
                    /***************MD_KW******************6*********/

                    select_table = "SELECT [Maximum Demand - kW] FROM Billing_Profile where Index LIKE'" + i + "'";
                    select_table = select_table + " and [History] = 'Present'";
                    c.Open();
                    //  cmd = new OleDbCommand(select_table, c);
                    // string KWMD = (String)cmd.ExecuteScalar();
                    ds = new DataSet();
                    //  c.Open();
                    //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(select_table, c);
                    da.Fill(ds, "Billing1");
                    cmd = new OleDbCommand(select_table, c);
                    string KWMD = "";
                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {
                        //  KWHstr1 = (String)cmd.ExecuteScalar();
                        KWMD = ds.Tables["Billing1"].Rows[0][0].ToString();
                        if (KWMD == "")
                        {
                            KWMD = "0";
                        }
                    }
                    else
                    {
                        KWMD = "0";
                    }
                    c.Close();
                    if (KWMD == null)
                    { KWMD = "0000"; }
                    if (KWMD.Length < 4)
                    {
                        KWMD = KWMD.PadLeft(4);
                    }
                    string kwmd1 = KWMD.Substring(0, 4);
                    isNum = float.TryParse(kwmd1, out  num);
                    if (isNum)
                    {
                        flkwmd = (float.Parse(kwmd1)) * 100;
                    }
                    else
                    {
                        flkwmd = 0;
                    }
                    MD_KW = flkwmd.ToString("0000000000");
                    MasterAscii = MasterAscii + MD_KW + "k" + seperater;
                    length = MasterAscii.Length;
                    /***************AVG_PF ********************7*******/

                    select_table = "SELECT [BP Average power factor] FROM Billing_Profile where Index LIKE'" + i + "'";
                    select_table = select_table + " and [History] = 'Present'";
                    c.Open();
                    //  cmd = new OleDbCommand(select_table, c);
                    // string Average_PF1 = (String)cmd.ExecuteScalar();
                    ds = new DataSet();
                    //  c.Open();
                    //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(select_table, c);
                    da.Fill(ds, "Billing1");
                    cmd = new OleDbCommand(select_table, c);
                    string Average_PF1 = "";
                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {
                        //  KWHstr1 = (String)cmd.ExecuteScalar();
                        Average_PF1 = ds.Tables["Billing1"].Rows[0][0].ToString();
                        if (Average_PF1 == "")
                        {
                            Average_PF1 = "0";
                        }
                    }
                    else
                    {
                        Average_PF1 = "0";
                    }
                    c.Close();
                    isNum = float.TryParse(Average_PF1, out  num);
                    if (isNum)
                    {
                        float flAverage_PF = (float.Parse(Average_PF1)) * 1000;
                        AVG_PF = flAverage_PF.ToString("00000");
                    }
                    else
                    { AVG_PF = "00000"; }
                    MasterAscii = MasterAscii + AVG_PF + seperater;
                    length = MasterAscii.Length;
                    /***************MF  ****Multiplying factor*******8****************/
                    MF = "0000000100";
                    MasterAscii = MasterAscii + MF + seperater;
                    length = MasterAscii.Length;
                    string mdva = "";
                    try
                    {
                        //  select_table = "SELECT [Billing Date]  FROM Billing_Profile where Index LIKE'" + i + "'";
                        //  c.Open();
                        //  cmd = new OleDbCommand(select_table, c);
                        // mdva = (String)cmd.ExecuteScalar();
                    }
                    catch (Exception)
                    {
                        // if (mdva == null||mdva=="")
                        //{
                        mdva = "00/00/0000 00:00";
                        //  }
                    }
                    c.Close();
                    mdva = "00/00/0000 00:00";
                    mdva = mdva.Substring(0, 16);
                    UpdateMeterResetDate = mdva;
                    MasterAscii = MasterAscii + UpdateMeterResetDate + seperater;
                    //int hv = UpdateMeterResetDate.Length;
                    length = MasterAscii.Length;
                    /***************MD_RESET_COUNT ***************************/
                    string mdcnt = "";
                    try
                    {
                        select_table = "SELECT [Cumulative Billing Count] FROM Instantaneousprofile where Index LIKE'" + i + "'";
                        c.Open();
                        cmd = new OleDbCommand(select_table, c);
                        mdcnt = (String)cmd.ExecuteScalar();
                    }
                    catch (Exception)
                    {
                        // if (mdcnt == null||mdcnt=="")
                        //  {
                        mdcnt = "0000000000";
                        //  }
                    }
                    c.Close();
                    int LengthOFmtsrBytemd = mdcnt.Length;
                    if (LengthOFmtsrBytemd <= 10)
                    {
                        //    if (LengthOFCoverOpenByte < 6)
                        //  {
                        int NoOfZeros = 10 - LengthOFmtsrBytemd;
                        //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                        for (int i1 = 1; i1 <= NoOfZeros; i1++)
                        {
                            mdcnt = mdcnt + " ";
                        }

                    }
                    MD_RESET_COUNT = mdcnt;
                    MasterAscii = MasterAscii + MD_RESET_COUNT + seperater;
                    length = MasterAscii.Length;
                    /***************RDG_DT	 ***************************/
                    select_table = "SELECT RTC FROM GeneralTbl where Index LIKE'" + i + "'";
                    string ReadingDate;
                    c.Open();
                    try
                    {
                        cmd = new OleDbCommand(select_table, c);
                        ReadingDate = (String)cmd.ExecuteScalar();
                    }
                    catch (Exception)
                    {
                        ReadingDate = "--/--/---- --:--";
                    }
                    c.Close();

                    ReadingDate = ReadingDate.Substring(0, 16);
                    // ReadingDate = ReadingDate.Substring(0, 2) + "/" + ReadingDate.Substring(3, 2) + "/" + "20" + ReadingDate.Substring(6, 2) + " " + ReadingDate.Substring(9, 5);
                    int vf = ReadingDate.Length;
                    MasterAscii = MasterAscii + ReadingDate + seperater;
                    length = MasterAscii.Length;
                    /***************KVAH ***************************/

                    UpdateKVAH = "0000000000";
                    MasterAscii = MasterAscii + UpdateKVAH + "k" + seperater;
                    length = MasterAscii.Length;
                    /***************MTR_TYpe ***************************/

                    string MTR_TYpe = "";
                    try
                    {
                        select_table = "SELECT METER TYPE FROM GeneralTbl where Index LIKE'" + i + "'";
                        c.Open();
                        cmd = new OleDbCommand(select_table, c);
                        MTR_TYpe = (String)cmd.ExecuteScalar();
                    }
                    catch (Exception)
                    {
                        // if (mdcnt == null||mdcnt=="")
                        //  {
                        MTR_TYpe = "";
                        //  }
                    }
                    c.Close();
                    MTR_TYpe = MTR_TYpe + "~";
                    MasterAscii = MasterAscii + MTR_TYpe + "\r\n" + ";";
                    length = MasterAscii.Length;
                    /***************DOWN_TIME	***************************/
                    string PcDownloadingDate = "";
                    string select_table1 = "SELECT DUMPTIME FROM CMRIID where Index LIKE'" + i + "'";
                    c.Open();
                    try
                    {
                        cmd = new OleDbCommand(select_table1, c);
                        PcDownloadingDate = (String)cmd.ExecuteScalar();
                    }
                    catch (Exception)
                    {
                        if (PcDownloadingDate == null || PcDownloadingDate == "DIRECT-METER" || PcDownloadingDate == "")
                        {
                            PcDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm");
                        }
                        PcDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm");
                    }
                    c.Close();
                    if (PcDownloadingDate == null || PcDownloadingDate == "DIRECT-METER" || PcDownloadingDate == "")
                    {
                        PcDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm");
                    }
                    UpdatePcDownloadingDate = PcDownloadingDate.Substring(0, 16);
                    UpdatePcDownloadingDate = UpdatePcDownloadingDate.Replace("/", "-");
                    //   UpdatePcDownloadingDate = UpdatePcDownloadingDate.Substring(0, 2) + "-" + UpdatePcDownloadingDate.Substring(3, 2) + "-" + "20" + UpdatePcDownloadingDate.Substring(6, 2) + " " + UpdatePcDownloadingDate.Substring(9, 5);
                    MasterAscii = MasterAscii + UpdatePcDownloadingDate + " ";
                    length = MasterAscii.Length;


                    /*******************Check CRC******************************/
                    Encoding ascii = Encoding.ASCII;

                    Byte[] encodedBytes = ascii.GetBytes(MasterAscii);
                    for (int j = 0; j < encodedBytes.Length - 1; j++)
                    {

                        checksum = Crc8(checksum, encodedBytes[j]);
                    }
                    string checksum1 = checksum.ToString("0000");
                    int cc = MasterAscii.Length;
                    MasterAscii = MasterAscii + checksum1;
                    int bb = encodedBytes.Length;
                    cc = MasterAscii.Length;
                    /*************************************************/
                }
                if (!System.IO.Directory.Exists("C:\\MRD\\ASCII"))
                {

                    System.IO.Directory.CreateDirectory("C:\\MRD\\ASCII");
                }
                File.AppendAllText(@"c:/MRD/ASCII/" + name1 + ".AE1", MasterAscii + "\r\n");
                checksum = 0;
                MasterAscii = "";
                length = 0;
                i++;
            }
            MessageBox.Show(" ASCII FILE CREATED SUCESSFULLY.........");
        }
        public void selectedmeter()
        {
            if ((checkBox4.Checked == true && textBox2.Text != "") || (checkBox5.Checked == true))
            {
                string name1 = name.Substring(0, 2) + name.Substring(3, 2) + name.Substring(8, 2);
                // OleDbConnection c = new OleDbConnection(ConfigurationManager.AppSettings["ConnectionString"]);
                OleDbConnection c = new OleDbConnection(ConnectionString);
                // string sql = string.Empty;
                if (c.State == ConnectionState.Closed)
                    c.Open();
                DataTable dt = new DataTable();
                if (checkBox4.Checked == true)
                {
                    string slecmeter = textBox2.Text;
                    string query1 = "Select [Index] from GeneralTbl where [MeterSerialNo] = '" + slecmeter + "'";

                    OleDbDataAdapter day = new OleDbDataAdapter(query1, c);
                    day.Fill(dt);
                }
                else if (checkBox5.Checked == true)
                {
                    string da = dateTimePicker1.Value.Day.ToString();
                    if (da.Length == 1)
                    {
                        da = "0" + da;
                    }
                    string mn = dateTimePicker1.Value.Month.ToString();
                    if (mn.Length == 1)
                    {
                        mn = "0" + mn;
                    }
                    string yr = dateTimePicker1.Value.Year.ToString();
                    string slecmeter = da + "/" + mn + "/" + yr;
                    string query1 = "Select [Index] from GeneralTbl where [Date] = '" + slecmeter + "'";

                    OleDbDataAdapter day = new OleDbDataAdapter(query1, c);
                    day.Fill(dt);
                }
                string InstanseCounter = "Select COUNT(*) FROM GeneralTbl";
                //  c.Open();
                OleDbCommand cmd = new OleDbCommand(InstanseCounter, c);
                Index1 = (Int32)cmd.ExecuteScalar();
                c.Close();
                //  OracleConnection conn = new OracleConnection();
                //   conn.ConnectionString =
                //               "Data Source=SIDHI ;" +
                //               "User id=Genus;" +
                //"Password=suneg_jadon;";
                //conn.Open();
                int i = 1;
                // while (i < Index1 + 1)
                if (dt.Rows.Count >= 1)
                {
                    for (int i2 = 0; i2 < dt.Rows.Count; i2++)
                    {
                        i = Convert.ToInt32(dt.Rows[i2][0].ToString());
                        try
                        {
                            metersrno = "SELECT MeterSerialNo FROM GeneralTbl where Index LIKE'" + i + "'";
                            c.Open();
                            cmd = new OleDbCommand(metersrno, c);
                            MeterSerialNumber1 = (String)cmd.ExecuteScalar();
                        }
                        catch (Exception)
                        {
                            if (MeterSerialNumber1 == null)
                            {
                                // MeterSerialNumber1 = "000000";
                            }
                        }
                        c.Close();

                        if (MeterSerialNumber1 != null)
                        {
                            //  select_table = "SELECT Location FROM UploadTxtfile where MeterserialNo LIKE'" + MeterSerialNumber1 + "'";
                            c.Open();
                            // cmd = new OleDbCommand(select_table, c);
                            // string mtloc = (String)cmd.ExecuteScalar();
                            string mtloc = " ";
                            c.Close();
                            if (mtloc == " ")
                            {
                                mtloc = "000000";

                            }
                            int LengthOFmtlocByte = mtloc.Length;
                            if (LengthOFmtlocByte <= 10)
                            {
                                //    if (LengthOFCoverOpenByte < 6)
                                //  {
                                int NoOfZeros = 10 - LengthOFmtlocByte;
                                //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                                for (int i1 = 1; i1 <= NoOfZeros; i1++)
                                {
                                    mtloc = mtloc + " ";
                                }

                            }

                            MasterAscii = MasterAscii + mtloc + seperater;
                            length = MasterAscii.Length;
                            /********************conid*********************/
                            // select_table = "SELECT ConsumerID FROM UploadTxtfile where MeterserialNo LIKE'" + MeterSerialNumber1 + "'";
                            c.Open();
                            // cmd = new OleDbCommand(select_table, c);
                            // string con = (String)cmd.ExecuteScalar();
                            string con = " ";
                            c.Close();
                            if (con == " ")
                            {
                                con = "000000";
                            }
                            int LengthOFconByte = con.Length;
                            if (LengthOFconByte <= 10)
                            {
                                //    if (LengthOFCoverOpenByte < 6)
                                //  {
                                int NoOfZeros = 10 - LengthOFconByte;
                                //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                                for (int i1 = 1; i1 <= NoOfZeros; i1++)
                                {
                                    con = con + " ";
                                }

                            }

                            MasterAscii = MasterAscii + con + seperater;
                            length = MasterAscii.Length;
                            /***************MTR_NO***************************/
                            try
                            {
                                select_table = "SELECT MeterSerialNo FROM GeneralTbl where Index LIKE'" + i + "'";
                                c.Open();
                                cmd = new OleDbCommand(select_table, c);
                                MeterSerialNumber1 = (String)cmd.ExecuteScalar();
                            }
                            catch (Exception)
                            {
                                if (MeterSerialNumber1 == null)
                                {
                                    MeterSerialNumber1 = "000000";
                                }
                            }
                            c.Close();
                            int LengthOFmtsrByte = MeterSerialNumber1.Length;
                            if (LengthOFmtsrByte <= 10)
                            {
                                //    if (LengthOFCoverOpenByte < 6)
                                //  {
                                int NoOfZeros = 10 - LengthOFmtsrByte;
                                //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                                for (int i1 = 1; i1 <= NoOfZeros; i1++)
                                {
                                    MeterSerialNumber1 = MeterSerialNumber1 + " ";
                                }

                            }

                            MasterAscii = MasterAscii + MeterSerialNumber1 + seperater;
                            length = MasterAscii.Length;

                            /***************MRI_DT********************************/
                            try
                            {
                                select_table = "SELECT RTC FROM GeneralTbl where Index LIKE'" + i + "'";
                                c.Open();
                                cmd = new OleDbCommand(select_table, c);
                                MRIRTC1 = (String)cmd.ExecuteScalar();
                            }
                            catch (Exception)
                            {


                                // if (MRIRTC1 == null)
                                // {
                                MRIRTC1 = "--/--/---- --:--";
                                // }
                            }
                            c.Close();
                            MRIRTC1 = MRIRTC1.Substring(0, 16);
                            MasterAscii = MasterAscii + MRIRTC1 + seperater;
                            length = MasterAscii.Length;

                            /***************CURR_RDG  ***************************/
                            /***************CURR_RDG  **************5*************/

                            select_table = "SELECT [Cumulative Energy kWh] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                            select_table = select_table + " and [History] = 'Present'";
                            c.Open();
                            // cmd = new OleDbCommand(select_table, c);
                            // string KWHstr = (String)cmd.ExecuteScalar();
                            DataSet ds = new DataSet();
                            //  c.Open();
                            //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                            OleDbDataAdapter da = new OleDbDataAdapter(select_table, c);
                            da.Fill(ds, "Billing1");
                            cmd = new OleDbCommand(select_table, c);
                            string KWHstr = "";
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                //  KWHstr1 = (String)cmd.ExecuteScalar();
                                KWHstr = ds.Tables["Billing1"].Rows[0][0].ToString();
                                if (KWHstr == "")
                                {
                                    KWHstr = "0";
                                }
                            }
                            else
                            {
                                KWHstr = "0";
                            }
                            c.Close();
                            isNum = float.TryParse(KWHstr, out  num);
                            if (isNum)
                            {
                                float KWH = float.Parse(KWHstr);
                                CURR_RDG = (KWH * 100).ToString("0000000000");
                            }
                            else { CURR_RDG = "0000000000"; }
                            MasterAscii = MasterAscii + CURR_RDG + "k" + seperater;
                            length = MasterAscii.Length;
                            /***************MD_KW******************6*********/

                            select_table = "SELECT [Maximum Demand - kW] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                            select_table = select_table + " and [History] = 'Present'";
                            c.Open();
                            //  cmd = new OleDbCommand(select_table, c);
                            // string KWMD = (String)cmd.ExecuteScalar();
                            ds = new DataSet();
                            //  c.Open();
                            //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(select_table, c);
                            da.Fill(ds, "Billing1");
                            cmd = new OleDbCommand(select_table, c);
                            string KWMD = "";
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                //  KWHstr1 = (String)cmd.ExecuteScalar();
                                KWMD = ds.Tables["Billing1"].Rows[0][0].ToString();
                                if (KWMD == "")
                                {
                                    KWMD = "0";
                                }
                            }
                            else
                            {
                                KWMD = "0";
                            }
                            c.Close();
                            if (KWMD == null)
                            { KWMD = "0000"; }
                            if (KWMD.Length < 4)
                            {
                                KWMD = KWMD.PadLeft(4);
                            }
                            string kwmd1 = KWMD.Substring(0, 4);
                            isNum = float.TryParse(kwmd1, out  num);
                            if (isNum)
                            {
                                flkwmd = (float.Parse(kwmd1)) * 100;
                            }
                            else
                            {
                                flkwmd = 0;
                            }
                            MD_KW = flkwmd.ToString("0000000000");
                            MasterAscii = MasterAscii + MD_KW + "k" + seperater;
                            length = MasterAscii.Length;
                            /***************AVG_PF ********************7*******/

                            select_table = "SELECT [BP Average power factor] FROM Billing_Profile_up where Index LIKE'" + i + "'";
                            select_table = select_table + " and [History] = 'Present'";
                            c.Open();
                            //  cmd = new OleDbCommand(select_table, c);
                            // string Average_PF1 = (String)cmd.ExecuteScalar();
                            ds = new DataSet();
                            //  c.Open();
                            //   select_table = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(select_table, c);
                            da.Fill(ds, "Billing1");
                            cmd = new OleDbCommand(select_table, c);
                            string Average_PF1 = "";
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                //  KWHstr1 = (String)cmd.ExecuteScalar();
                                Average_PF1 = ds.Tables["Billing1"].Rows[0][0].ToString();
                                if (Average_PF1 == "")
                                {
                                    Average_PF1 = "0";
                                }
                            }
                            else
                            {
                                Average_PF1 = "0";
                            }
                            c.Close();
                            isNum = float.TryParse(Average_PF1, out  num);
                            if (isNum)
                            {
                                float flAverage_PF = (float.Parse(Average_PF1)) * 1000;
                                AVG_PF = flAverage_PF.ToString("00000");
                            }
                            else
                            { AVG_PF = "00000"; }
                            MasterAscii = MasterAscii + AVG_PF + seperater;
                            length = MasterAscii.Length;
                            /***************MF  ****Multiplying factor*******8****************/
                            MF = "0000000100";
                            MasterAscii = MasterAscii + MF + seperater;
                            length = MasterAscii.Length;
                            string mdva = "";
                            try
                            {
                                select_table = "SELECT BILLING Date FROM Billing_Profile_up where Index LIKE'" + i + "'";
                                c.Open();
                                cmd = new OleDbCommand(select_table, c);
                                mdva = (String)cmd.ExecuteScalar();
                            }
                            catch (Exception)
                            {
                                // if (mdva == null||mdva=="")
                                //{
                                mdva = "00/00/0000 00:00";
                                //  }
                            }
                            c.Close();

                            mdva = mdva.Substring(0, 16);
                            UpdateMeterResetDate = mdva;
                            MasterAscii = MasterAscii + UpdateMeterResetDate + seperater;
                            //int hv = UpdateMeterResetDate.Length;
                            length = MasterAscii.Length;
                            /***************MD_RESET_COUNT ***************************/
                            string mdcnt = "";
                            try
                            {
                                select_table = "SELECT Billing Count FROM Instantaneousprofile where Index LIKE'" + i + "'";
                                c.Open();
                                cmd = new OleDbCommand(select_table, c);
                                mdcnt = (String)cmd.ExecuteScalar();
                            }
                            catch (Exception)
                            {
                                // if (mdcnt == null||mdcnt=="")
                                //  {
                                mdcnt = "0000000000";
                                //  }
                            }
                            c.Close();
                            int LengthOFmtsrBytemd = mdcnt.Length;
                            if (LengthOFmtsrBytemd <= 10)
                            {
                                //    if (LengthOFCoverOpenByte < 6)
                                //  {
                                int NoOfZeros = 10 - LengthOFmtsrBytemd;
                                //    int NoOfZeros = 6 - LengthOFCoverOpenByte;
                                for (int i1 = 1; i1 <= NoOfZeros; i1++)
                                {
                                    mdcnt = mdcnt + " ";
                                }

                            }
                            MD_RESET_COUNT = mdcnt;
                            MasterAscii = MasterAscii + MD_RESET_COUNT + seperater;
                            length = MasterAscii.Length;
                            /***************RDG_DT	 ***************************/
                            select_table = "SELECT RTC FROM GeneralTbl where Index LIKE'" + i + "'";
                            string ReadingDate;
                            c.Open();
                            try
                            {
                                cmd = new OleDbCommand(select_table, c);
                                ReadingDate = (String)cmd.ExecuteScalar();
                            }
                            catch (Exception)
                            {
                                ReadingDate = "--/--/---- --:--";
                            }
                            c.Close();

                            ReadingDate = ReadingDate.Substring(0, 16);
                            // ReadingDate = ReadingDate.Substring(0, 2) + "/" + ReadingDate.Substring(3, 2) + "/" + "20" + ReadingDate.Substring(6, 2) + " " + ReadingDate.Substring(9, 5);
                            int vf = ReadingDate.Length;
                            MasterAscii = MasterAscii + ReadingDate + seperater;
                            length = MasterAscii.Length;
                            /***************KVAH ***************************/

                            UpdateKVAH = "0000000000";
                            MasterAscii = MasterAscii + UpdateKVAH + "k" + seperater;
                            length = MasterAscii.Length;
                            /***************MTR_TYpe ***************************/
                            string MTR_TYpe = "";
                            try
                            {
                                select_table = "SELECT METER TYPE FROM GeneralTbl where Index LIKE'" + i + "'";
                                c.Open();
                                cmd = new OleDbCommand(select_table, c);
                                mdcnt = (String)cmd.ExecuteScalar();
                            }
                            catch (Exception)
                            {
                                // if (mdcnt == null||mdcnt=="")
                                //  {
                                MTR_TYpe = "";
                                //  }
                            }
                            c.Close();
                            MTR_TYpe = MTR_TYpe + "~";
                            MasterAscii = MasterAscii + MTR_TYpe + "\r\n" + ";";
                            length = MasterAscii.Length;
                            /***************DOWN_TIME	***************************/
                            string PcDownloadingDate = "";
                            string select_table1 = "SELECT DUMPTIME FROM CMRIID where Index LIKE'" + i + "'";
                            c.Open();
                            try
                            {
                                cmd = new OleDbCommand(select_table1, c);
                                PcDownloadingDate = (String)cmd.ExecuteScalar();
                            }
                            catch (Exception)
                            {
                                if (PcDownloadingDate == null || PcDownloadingDate == "DIRECT-METER" || PcDownloadingDate == "")
                                {
                                    PcDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm");
                                }
                                PcDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm");
                            }
                            c.Close();
                            if (PcDownloadingDate == null || PcDownloadingDate == "DIRECT-METER" || PcDownloadingDate == "")
                            {
                                PcDownloadingDate = DateTime.Now.ToString("dd/MM/yyyy HH:mm");
                            }
                            UpdatePcDownloadingDate = PcDownloadingDate.Substring(0, 16);
                            UpdatePcDownloadingDate = UpdatePcDownloadingDate.Replace("/", "-");
                            //   UpdatePcDownloadingDate = UpdatePcDownloadingDate.Substring(0, 2) + "-" + UpdatePcDownloadingDate.Substring(3, 2) + "-" + "20" + UpdatePcDownloadingDate.Substring(6, 2) + " " + UpdatePcDownloadingDate.Substring(9, 5);
                            MasterAscii = MasterAscii + UpdatePcDownloadingDate + " ";
                            length = MasterAscii.Length;


                            /*******************Check CRC******************************/
                            Encoding ascii = Encoding.ASCII;

                            Byte[] encodedBytes = ascii.GetBytes(MasterAscii);
                            for (int j = 0; j < encodedBytes.Length - 1; j++)
                            {

                                checksum = Crc8(checksum, encodedBytes[j]);
                            }
                            string checksum1 = checksum.ToString("0000");
                            int cc = MasterAscii.Length;
                            MasterAscii = MasterAscii + checksum1;
                            int bb = encodedBytes.Length;
                            cc = MasterAscii.Length;
                            /*************************************************/
                        }
                        if (!System.IO.Directory.Exists("C:\\MRD\\ASCII"))
                        {

                            System.IO.Directory.CreateDirectory("C:\\MRD\\ASCII");
                        }
                        File.AppendAllText(@"c:/MRD/ASCII/" + name1 + ".AE1", MasterAscii + "\r\n");
                        checksum = 0;
                        MasterAscii = "";
                        length = 0;
                        i++;
                    }
                    MessageBox.Show(" ASCII FILE CREATED SUCESSFULLY.........");
                }
                else
                {
                    MessageBox.Show("No Record Present!!!!!!");
                }
            }
        }
        private void button2_Click(object sender, EventArgs e)
        {

            //if(comboBox3.SelectedIndex==0)
            //{
            allmeter();
            //  }
            //  else if (comboBox3.SelectedIndex == 1 || comboBox3.SelectedIndex == 2)
            //  {
            //      selectedmeter();
            // }
        }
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

        private void CONVERSION_PAGE_Load(object sender, EventArgs e)
        {

        }

        private void groupBox3_Enter(object sender, EventArgs e)
        {

        }
        OleDbDataReader dr;
        DataTable rangetable = new DataTable();
        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            for (int test1 = 0; test1 < dataGridView2.RowCount; test1++)
            {
                dataGridView2.Rows.RemoveAt(test1);
                test1--;
            }
            foreach (DataGridViewRow dr in dataGridView1.Rows)
            {
                dr.Cells[0].Value = false;
                datagrid_value = false;
            }
            OleDbConnection c = new OleDbConnection(ConnectionString);
            c.Open();
            string[] masterarr = new string[0];
            string dbQuery = "DELETE * FROM TOD2";
            OleDbCommand cmd = new OleDbCommand(dbQuery, c);
            cmd.ExecuteNonQuery();
            c.Close();
            if (comboBox1.SelectedItem.ToString() == "INST")
            {
                rangetable = new DataTable();
                c.Open();
                int indd = 1;
                int BillIndex = 0;


                string[] INSTARRAY = new string[] { "Meter RTC", "Voltage", "Phase Current", "Neutral Current", "Power Factor", "Frequency", "Active power", "Apparent power", "kWh", "kVAh", "kW", "kW time", "kVA", "kVA time", "POH", "Tamper Count", "Billing Count", "Programing Count", "POWER FAILURE DURATION", "SIGNED PF(B-PHASE)", "SIGNED PF(Y-PHASE)", "SIGNED PF(R-PHASE)", "VOLTAGE(Vb)", "VOLTAGE(Vr)", "VOLTAGE(Vy)", "CURRENT(Ib)", "CURRENT(Ir)", "CURRENT(Iy)", "APPARENT POWER(KVA)", "CUMM ENERGY KVARH LEAD", "REACTIVE POWER(Kvar)" };
                for (int j = 0; j < INSTARRAY.Length; j++)
                {
                    string IndexValue = "INSERT INTO TOD2 ([Index],[Temp_ind]) VALUES(" + indd + "," + BillIndex + ")";
                    cmd = new OleDbCommand(IndexValue, c);
                    cmd.ExecuteScalar();

                    string query = "UPDATE TOD2 SET [History]=('" + INSTARRAY[j] + "') WHERE [Index]=(" + indd + ")and [Temp_ind] = (" + BillIndex + ")";
                    cmd = new OleDbCommand(query, c);
                    cmd.ExecuteScalar();
                    BillIndex++;


                }
                OleDbDataAdapter da = new OleDbDataAdapter("select [History] from TOD2 where Index = " + indd + "", c);
                da.Fill(rangetable);
                dataGridView1.DataSource = rangetable;
                c.Close();
            }
            else if (comboBox1.SelectedItem.ToString() == "BILL")
            {
                rangetable = new DataTable();
                c.Open();
                int indd = 1;
                int BillIndex = 0;


                string[] INSTARRAY = new string[] { "BILLING PERIOD", "Total power on time", "CUMM ENERGY KVARH LAG", "CUMM ENERGY KVARH LEAD", "BP Average power factor", "kWh", "kW", "kW time", "kVA", "kVA time", "kW", "kW time", "kVA", "kVA time", "POH", "Tamper Count", "Monthly Tamper Count" };
                for (int j = 0; j < INSTARRAY.Length; j++)
                {
                    string IndexValue = "INSERT INTO TOD2 ([Index],[Temp_ind]) VALUES(" + indd + "," + BillIndex + ")";
                    cmd = new OleDbCommand(IndexValue, c);
                    cmd.ExecuteScalar();

                    string query = "UPDATE TOD2 SET [History]=('" + INSTARRAY[j] + "') WHERE [Index]=(" + indd + ")and [Temp_ind] = (" + BillIndex + ")";
                    cmd = new OleDbCommand(query, c);
                    cmd.ExecuteScalar();
                    BillIndex++;


                }
                OleDbDataAdapter da = new OleDbDataAdapter("select [History] from TOD2 where Index = " + indd + "", c);
                da.Fill(rangetable);
                dataGridView1.DataSource = rangetable;
                c.Close();
            }
        }
        DataGridViewCheckBoxCell ch1 = new DataGridViewCheckBoxCell();
        DataTable dt1 = new DataTable();
        bool enter = true;
        private void dataGridView1_CellContentClick(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {

            OleDbConnection c = new OleDbConnection(ConnectionString);

            c.Open();
            string[] masterarr = new string[0];
            //string dbQuery = "DELETE * FROM TOD2";
            //OleDbCommand cmd = new OleDbCommand(dbQuery, c);
            //cmd.ExecuteNonQuery();
            //   c.Close();

            ch1 = (DataGridViewCheckBoxCell)dataGridView1.Rows[dataGridView1.CurrentRow.Index].Cells[0];
            if (ch1.Value == null)
                ch1.Value = false;
            switch (ch1.Value.ToString())
            {
                case "True":
                    ch1.Value = false;

                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView1.Rows[e.RowIndex].Cells["Select"].Value);
                    }
                    // ind = e.RowIndex;
                    string unselect = dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString();
                    dataGridView2.SelectionMode = DataGridViewSelectionMode.FullRowSelect;


                    if (e.ColumnIndex == 0)
                    {
                        for (int i = 0; i < dataGridView2.Rows.Count; i++)
                        {
                            if (dataGridView2.Rows[i].Cells[0].Value.ToString() == unselect)
                            {

                                dataGridView2.Rows.Remove(dataGridView2.Rows[i]);
                                i--;
                            }

                        }
                    }
                    break;
                case "False":
                    ch1.Value = true;
                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView1.Rows[e.RowIndex].Cells["Select"].Value);
                    }
                    //   c = new OleDbConnection();
                    //   c.ConnectionString = BCSConnectionString;

                    if (dataGridView2.Rows.Count != 0)
                    {
                        for (int r = 0; r < dataGridView2.Rows.Count; r++)//****************************
                        {
                            if (dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() == dataGridView2.Rows[r].Cells[0].Value.ToString())//******************
                            {
                                MessageBox.Show(" Already in List ");
                                enter = false;
                                break;
                            }
                            else
                            {
                                //int indd = 1;
                                //int BillIndex = 0;

                                //string IndexValue = "INSERT INTO TOD2 ([Indx],[Temp_ind]) VALUES(" + indd + "," + BillIndex + ")";
                                //cmd = new OleDbCommand(IndexValue, c);
                                //cmd.ExecuteScalar();

                                //string query = "UPDATE TOD2 SET [History]=('" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "') WHERE [Indx]=(" + indd + ")and [Temp_ind] = (" + BillIndex + ")";
                                //cmd = new OleDbCommand(query, c);
                                //cmd.ExecuteScalar();

                                //OleDbDataAdapter da = new OleDbDataAdapter("select [History] from TOD2 where Indx = " + indd + "", c);
                                //da.Fill(dt);

                            }
                        }
                    }
                    else
                    {
                        //int indd = 1;
                        //int BillIndex = 0;

                        //string IndexValue = "INSERT INTO TOD2 ([Indx],[Temp_ind]) VALUES(" + indd + "," + BillIndex + ")";
                        //OleDbCommand cmd = new OleDbCommand(IndexValue, c);
                        //cmd.ExecuteScalar();

                        //string query = "UPDATE TOD2 SET [History]=('"  + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString()+ "') WHERE [Indx]=(" + indd + ")and [Temp_ind] = (" + BillIndex + ")";
                        //cmd = new OleDbCommand(query, c);
                        //cmd.ExecuteScalar();

                        OleDbDataAdapter da = new OleDbDataAdapter("select [History] from TOD2 where History = '" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "'", c);
                        da.Fill(dt1);
                        enter = false;
                    }
                    if (dataGridView2.Rows.Count != 0 && enter == true)
                    {
                        int indd = 1;
                        OleDbDataAdapter da = new OleDbDataAdapter("select [History] from TOD2 where History = '" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "'", c);
                        da.Fill(dt1);
                    }



                    dataGridView2.DataSource = dt1;
                    c.Close();
                    enter = true;



                    break;
            }



        }
        int slno;
        string optNor;
        bool datagrid_value;
        byte checksum1 = 0;
        string Single_checksun;
        int datagridCount;
        //  DataTable dt = new DataTable();
        string[] task = new string[0];
        string[] task1 = new string[50000];
        string[] task2 = new string[50000];
        string[] task3 = new string[50000];
        bool HHT_Batch;
        private void button3_Click(object sender, EventArgs e)
        {
            dt1 = new DataTable();
            try
            {
                datagrid_value = false;
                foreach (DataGridViewRow dr in dataGridView1.Rows)
                {
                    dr.Cells[0].Value = true;
                    datagrid_value = true;
                }

                datagridCount = dataGridView1.Rows.Count;
                HHT_Batch = true;
                if (HHT_Batch)
                {
                    Array.Clear(task3, 0, task3.Length);
                    for (int i = 0; i < dataGridView1.Rows.Count; i++)
                    {
                        task3[i] = dataGridView1.Rows[i].Cells[1].Value.ToString();
                        //  string d = task3.ToString();


                    }
                    OleDbConnection c = new OleDbConnection(ConnectionString);
                    c.Open();
                    string[] masterarr = new string[0];
                    string dbQuery = "DELETE * FROM Paste_Errors";
                    OleDbCommand cmd = new OleDbCommand(dbQuery, c);
                    cmd.ExecuteNonQuery();

                    //  for (int test1 = 0; test1 <= datagridCount; test1++)
                    int indd = 1;
                    int BillIndex = 0;
                    for (int test1 = 0; test1 < datagridCount; test1++)
                    {

                        string IndexValue = "INSERT INTO Paste_Errors ([Index],[Temp_Index]) VALUES(" + indd + "," + BillIndex + ")";
                        cmd = new OleDbCommand(IndexValue, c);
                        cmd.ExecuteScalar();
                        // BillIndex = j;
                        string query = "UPDATE Paste_Errors SET [History]=('" + task3[test1] + "') WHERE [Index]=(" + indd + ")and [Temp_Index] = (" + BillIndex + ")";
                        cmd = new OleDbCommand(query, c);
                        cmd.ExecuteScalar();
                        BillIndex++;
                        //OleDbDataAdapter da = new OleDbDataAdapter("select * from UploadTxtfile where Unit_No = " + task3[test1] + "", c);
                        //da.Fill(dt);

                        //c.Close();
                    }
                    rangetable = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter("select [History] from Paste_Errors where Index = " + indd + "", c);
                    da.Fill(rangetable);

                    dataGridView2.DataSource = rangetable;
                    //  dt = new DataTable();
                    c.Close();
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
            }
            foreach (DataGridViewRow dr in dataGridView1.Rows)
            {
                dr.Cells[0].Value = false;
                datagrid_value = false;
            }
            //  HHT_Batch = false;
        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox2.Checked == true)
            {
                textBox1.Visible = true;
                textBox1.Clear();
            }
            else
            {
                textBox1.Visible = false;
                textBox1.Clear();

            }

        }

        private void button4_Click(object sender, EventArgs e)
        {
            for (int test1 = 0; test1 < dataGridView2.RowCount; test1++)
            {
                dataGridView2.Rows.RemoveAt(test1);
                test1--;
            }
            foreach (DataGridViewRow dr in dataGridView1.Rows)
            {
                dr.Cells[0].Value = false;
                datagrid_value = false;
            }
        }

        private void button5_Click(object sender, EventArgs e)
        {
            OleDbConnection c = new OleDbConnection(ConnectionString);
            c.Open();
            try
            {
                if (textBox1.Text != "" && checkBox2.Checked == true)
                {
                    string err = errorProvider1.GetError(dataGridView1);
                    if (errorProvider1.GetError(dataGridView1) == "" || errorProvider1.GetError(dataGridView1) == null)
                    {
                        // OleDbConnection c = new OleDbConnection(ConnectionString);

                        string[] tableArray = new string[] { "consumer_report", "GeneralTbl", "GeneralTbl", "Billing", "Billing", "Billing", "Billing" };
                        string[] columnArray = new string[] { "ConsumerId", "MeterSerialNo", "Meter RTC", "Para1", "Para2", "Para1", "Para2" };
                        string[] parameterArray = new string[] { "ConsumerID", "MeterSerialNo", "Meter RTC", "Present KWH", "Present MD", "KWH(H1)", "MD(H1)" };
                        string[] parameterlist = new string[dataGridView2.Rows.Count - 1];
                        string[] parametelength = new string[dataGridView2.Rows.Count - 1];

                        for (int i = 0; i < dataGridView2.Rows.Count - 1; i++)
                        {
                            parameterlist[i] = Convert.ToString(dataGridView2.Rows[i].Cells[0].Value);
                            // parametelength[i] = Convert.ToString(dataGridView1.Rows[i].Cells[1].Value);
                        }
                        string fname = "";
                        SaveFileDialog SD = new SaveFileDialog();
                        if (comboBox2.SelectedIndex == 0)
                            SD.Filter = "All files (*.text)|*.text|All files (*.text)|*.text";
                        else if (comboBox2.SelectedIndex == 1)
                            SD.Filter = "All files (*.csv)|*.csv|All files (*.csv)|*.csv";
                        else if (comboBox2.SelectedIndex == 2)
                            SD.Filter = "All files (*.xls)|*.xls|All files (*.xls)|*.xls";
                        SD.InitialDirectory = Application.StartupPath;
                        SD.FileName = "ASCII";
                        SD.Title = "Save As";
                        if (SD.ShowDialog() == DialogResult.OK)
                            fname = SD.FileName;
                        object misValue = System.Reflection.Missing.Value;
                        Microsoft.Office.Interop.Excel.Application app = new Microsoft.Office.Interop.Excel.Application();
                        Microsoft.Office.Interop.Excel.Workbook wb = app.Workbooks.Add(misValue);
                        Microsoft.Office.Interop.Excel.Worksheet ws = wb.Worksheets.get_Item(1);
                        if (comboBox2.SelectedIndex == 1)
                        {
                            string HeaderLine = "";
                            for (int i = 0; i < parameterlist.Length; i++)
                                HeaderLine = HeaderLine + parameterlist[i] + ",";
                            File.AppendAllText(fname, HeaderLine + "\r\n");
                        }
                        if (comboBox2.SelectedIndex == 2)
                        {
                            for (int i = 0; i < parameterlist.Length; i++)
                                ws.Cells[1, i + 1] = parameterlist[i];
                        }

                        string query = "select [Index] from GeneralTbl where [MeterserialNo]='" + textBox1.Text + "'";
                        DataTable dt = new DataTable();
                        OleDbDataAdapter da = new OleDbDataAdapter(query, c);
                        da.Fill(dt);
                        string value = "";
                        int bill = 0;
                        int billcnt = 0;
                        DataTable dtt = new DataTable();
                        if (dt.Rows.Count >= 1)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                if (comboBox1.SelectedIndex == 1)
                                {
                                    string Indexz = "Select [Temp_Index] from Billing_Profile where [Index] = " + Convert.ToString(dt.Rows[i][0]) + "";
                                    //   c.Open();

                                    OleDbDataAdapter da1 = new OleDbDataAdapter(Indexz, c);
                                    da1.Fill(dtt);
                                    //    c.Close();
                                    billcnt = 0;
                                    bill = Convert.ToInt32(Convert.ToString(dtt.Rows[i][0]));
                                }
                                string line = "";
                                //    c.Open();

                                for (int j = 0; j < parameterlist.Length; j++)
                                {
                                    //string table_name = tableArray[Array.IndexOf(parameterArray, parameterlist[j])];
                                    if (comboBox1.SelectedIndex == 0)
                                    {
                                        string table_name = "Instantaneousprofile";
                                        string column_name = parameterlist[j];

                                        query = "select [" + column_name + "] from " + table_name + " where [Index] = " + Convert.ToString(dt.Rows[i][0]) + " ";

                                        OleDbCommand cmd = new OleDbCommand(query, c);
                                        value = Convert.ToString(cmd.ExecuteScalar());

                                    }
                                    else if (comboBox1.SelectedIndex == 1)
                                    {
                                        string table_name = "Billing_Profile";
                                        string column_name = parameterlist[j];

                                        query = "select [" + column_name + "] from " + table_name + " where [Index] = " + Convert.ToString(dt.Rows[i][0]) + " and [Temp_Index] = (" + bill + ")";

                                        OleDbCommand cmd = new OleDbCommand(query, c);
                                        value = Convert.ToString(cmd.ExecuteScalar());

                                    }
                                    if (comboBox2.SelectedIndex == 0 && value != "")
                                    {
                                        value = value.Replace(" ", string.Empty);
                                        value = value.Replace("/", string.Empty);
                                        value = value.Replace(":", string.Empty);
                                        value = value.Replace(".", string.Empty);
                                        value = value.Replace("on", string.Empty);

                                    }
                                    line = line + value + "@";
                                    //if (j == parameterlist.Length - 1&&billcnt<dtt.Rows.Count-1)
                                    //{
                                    //    j = -1;
                                    //    billcnt++;
                                    //    bill++;
                                    //}
                                }
                                //  c.Close();

                                if (comboBox2.SelectedIndex == 0)
                                {
                                    line = line.Replace("@", string.Empty);
                                    File.AppendAllText(fname, line + "\r\n");
                                }
                                else if (comboBox2.SelectedIndex == 1)
                                {
                                    line = line.Replace("@", ",");
                                    File.AppendAllText(fname, line + "\r\n");
                                }
                                else if (comboBox2.SelectedIndex == 2)
                                {
                                    string[] rowarray = line.Split('@');
                                    for (int k = 0; k < rowarray.Length; k++)
                                        ws.Cells[i + 2, k + 1] = rowarray[k];
                                    Microsoft.Office.Interop.Excel.Range rng = ws.get_Range("A1", "Z1");
                                    rng.Font.Bold = true;
                                    rng.EntireColumn.AutoFit();
                                }
                            }
                            if (comboBox2.SelectedIndex == 2)
                            {
                                wb.SaveAs(fname, Microsoft.Office.Interop.Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Microsoft.Office.Interop.Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                                wb.Close(true, misValue, misValue);
                                app.Quit();
                            }
                            MessageBox.Show("File created.");
                            Help.ShowHelp(this, fname);
                        }
                        else
                            // MessageBox.Show(errorProvider1.GetError(dataGridView1));
                            MessageBox.Show("Enter Correct Meter Serial Number");
                    }
                }
                else if (checkBox3.Checked == true)
                {
                    string err = errorProvider1.GetError(dataGridView1);
                    if (errorProvider1.GetError(dataGridView1) == "" || errorProvider1.GetError(dataGridView1) == null)
                    {
                        // OleDbConnection c = new OleDbConnection(ConnectionString);

                        string[] tableArray = new string[] { "consumer_report", "GeneralTbl", "GeneralTbl", "Billing", "Billing", "Billing", "Billing" };
                        string[] columnArray = new string[] { "ConsumerId", "MeterSerialNo", "Meter RTC", "Para1", "Para2", "Para1", "Para2" };
                        string[] parameterArray = new string[] { "ConsumerID", "MeterSerialNo", "Meter RTC", "Present KWH", "Present MD", "KWH(H1)", "MD(H1)" };
                        string[] parameterlist = new string[dataGridView2.Rows.Count - 1];
                        string[] parametelength = new string[dataGridView2.Rows.Count - 1];

                        for (int i = 0; i < dataGridView2.Rows.Count - 1; i++)
                        {
                            parameterlist[i] = Convert.ToString(dataGridView2.Rows[i].Cells[0].Value);
                            // parametelength[i] = Convert.ToString(dataGridView1.Rows[i].Cells[1].Value);
                        }
                        string fname = "";
                        SaveFileDialog SD = new SaveFileDialog();
                        if (comboBox2.SelectedIndex == 0)
                            SD.Filter = "All files (*.text)|*.text|All files (*.text)|*.text";
                        else if (comboBox2.SelectedIndex == 1)
                            SD.Filter = "All files (*.csv)|*.csv|All files (*.csv)|*.csv";
                        else if (comboBox2.SelectedIndex == 2)
                            SD.Filter = "All files (*.xls)|*.xls|All files (*.xls)|*.xls";
                        SD.InitialDirectory = Application.StartupPath;
                        SD.FileName = "ASCII";
                        SD.Title = "Save As";
                        if (SD.ShowDialog() == DialogResult.OK)
                            fname = SD.FileName;
                        object misValue = System.Reflection.Missing.Value;

                        Microsoft.Office.Interop.Excel.Application app = new Microsoft.Office.Interop.Excel.Application();
                        Microsoft.Office.Interop.Excel.Workbook wb = app.Workbooks.Add(misValue);
                        Microsoft.Office.Interop.Excel.Worksheet ws = wb.Worksheets.get_Item(1);
                        if (comboBox2.SelectedIndex == 1)
                        {
                            string HeaderLine = "";
                            for (int i = 0; i < parameterlist.Length; i++)
                                HeaderLine = HeaderLine + parameterlist[i] + ",";
                            File.AppendAllText(fname, HeaderLine + "\r\n");
                        }
                        if (comboBox2.SelectedIndex == 2)
                        {
                            for (int i = 0; i < parameterlist.Length; i++)
                                ws.Cells[1, i + 1] = parameterlist[i];
                        }
                        string query = "Select COUNT(*) FROM GeneralTbl";
                        //  string query = "select [Index] from GeneralTbl where [MeterserialNo]='" + textBox1.Text + "'";
                        DataTable dt = new DataTable();
                        OleDbDataAdapter da = new OleDbDataAdapter(query, c);
                        da.Fill(dt);
                        string InstanseCounter = "Select COUNT(*) FROM GeneralTbl";
                        //  c.Open();
                        OleDbCommand cmd = new OleDbCommand(InstanseCounter, c);
                        Index1 = (Int32)cmd.ExecuteScalar();
                        //  c.Close();

                        int i1 = 1;

                        string value = "";
                        int bill = 0;
                        int cli = 0;
                        int billcnt = 0;
                        DataTable dtt = new DataTable();
                        while (i1 < Index1 + 1)
                        {
                            for (int i = 0; i < dt.Rows.Count; i++)
                            {
                                if (comboBox1.SelectedIndex == 1)
                                {
                                    string Indexz = "Select [Temp_Index] from Billing_Profile where [Index] = " + i1 + "";
                                    //       c.Open();
                                    dtt = new DataTable();
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(Indexz, c);
                                    da1.Fill(dtt);
                                    //      c.Close();
                                    billcnt = 0;
                                    //bill = Convert.ToInt32(Convert.ToString(dtt.Rows[i][0]));
                                }
                                if (comboBox1.SelectedIndex == 0)
                                {
                                    string Indexz = "Select * from Instantaneousprofile where [Index] = " + i1 + "";
                                    //       c.Open();
                                    dtt = new DataTable();
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(Indexz, c);
                                    da1.Fill(dtt);
                                    //      c.Close();
                                    // billcnt = 0;
                                    //bill = Convert.ToInt32(Convert.ToString(dtt.Rows[i][0]));
                                }
                                string line = "";
                                //    c.Open();
                                if (dtt.Rows.Count >= 1)
                                {
                                    for (int j = 0; j < parameterlist.Length; j++)
                                    {
                                        //bill = Convert.ToInt32(Convert.ToString(dtt.Rows[i][0]));
                                        //string table_name = tableArray[Array.IndexOf(parameterArray, parameterlist[j])];
                                        if (comboBox1.SelectedIndex == 0)
                                        {
                                            string table_name = "Instantaneousprofile";
                                            string column_name = parameterlist[j];

                                            query = "select [" + column_name + "] from " + table_name + " where [Index] = " + i1 + " ";

                                            cmd = new OleDbCommand(query, c);
                                            value = Convert.ToString(cmd.ExecuteScalar());

                                        }
                                        else if (comboBox1.SelectedIndex == 1)
                                        {
                                            bill = Convert.ToInt32(Convert.ToString(dtt.Rows[i][0]));
                                            string table_name = "Billing_Profile";
                                            string column_name = parameterlist[j];

                                            query = "select [" + column_name + "] from " + table_name + " where [Index] = " + i1 + " and [Temp_Index] = (" + bill + ")";

                                            cmd = new OleDbCommand(query, c);
                                            value = Convert.ToString(cmd.ExecuteScalar());

                                        }
                                        if (comboBox2.SelectedIndex == 0 && value != "")
                                        {
                                            value = value.Replace(" ", string.Empty);
                                            value = value.Replace("/", string.Empty);
                                            value = value.Replace(":", string.Empty);
                                            value = value.Replace(".", string.Empty);
                                            value = value.Replace("on", string.Empty);


                                        }
                                        line = line + value + "@";
                                        //if (j == parameterlist.Length - 1&&billcnt<dtt.Rows.Count-1)
                                        //{
                                        //    j = -1;
                                        //    billcnt++;
                                        //    bill++;
                                        //}
                                    }
                                }
                                //   c.Close();

                                if (comboBox2.SelectedIndex == 0)
                                {
                                    //  line = line.Replace("@", string.Empty);
                                    File.AppendAllText(fname, line + "\r\n");
                                }
                                else if (comboBox2.SelectedIndex == 1)
                                {
                                    line = line.Replace("@", ",");
                                    File.AppendAllText(fname, line + "\r\n");
                                }
                                else if (comboBox2.SelectedIndex == 2)
                                {
                                    string[] rowarray = line.Split('@');
                                    for (int k = 0; k < rowarray.Length; k++)
                                        ws.Cells[cli + 2, k + 1] = rowarray[k];
                                    Microsoft.Office.Interop.Excel.Range rng = ws.get_Range("A1", "Z1");
                                    rng.Font.Bold = true;
                                    rng.EntireColumn.AutoFit();
                                }
                                cli++;
                            }
                            i1++;
                        }
                        if (comboBox2.SelectedIndex == 2)
                        {
                            wb.SaveAs(fname, Microsoft.Office.Interop.Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Microsoft.Office.Interop.Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                            wb.Close(true, misValue, misValue);
                            app.Quit();
                        }

                        MessageBox.Show("File created.");
                        Help.ShowHelp(this, fname);
                        //else
                        //    // MessageBox.Show(errorProvider1.GetError(dataGridView1));
                        //    MessageBox.Show("Enter Correct Meter Serial Number");
                    }
                }
            }
            catch (Exception o)
            {
                MessageBox.Show(o.Message);
            }
            c.Close();
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked == true)
            {
                dataGridView1.Visible = true;
                dataGridView2.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = true;
                button3.Visible = true;
                button4.Visible = true;
                button5.Visible = true;
                comboBox1.Visible = true;
                comboBox2.Visible = true;
                label1.Visible = true;
                label2.Visible = true;

            }
            else
            {
                dataGridView1.Visible = false;
                dataGridView2.Visible = false;
                checkBox2.Visible = false;
                checkBox3.Visible = false;
                button3.Visible = false;
                button4.Visible = false;
                button5.Visible = false;
                comboBox1.Visible = false;
                comboBox2.Visible = false;
                label1.Visible = false;
                label2.Visible = false;
            }
        }
        NewProtoBCS.xml f = new NewProtoBCS.xml();
        string[] mtt = new string[0];
        string[] mttrtc = new string[0];
        private void button6_Click(object sender, EventArgs e)
        {
            for (int t = 0; t < dataGridView6.Rows.Count; t++)
            {
                Array.Resize(ref mtt, mtt.Length + 1);
                mtt[mtt.Length - 1] = dataGridView6.Rows[t].Cells[0].Value.ToString();
                Array.Resize(ref mttrtc, mttrtc.Length + 1);
                mttrtc[mttrtc.Length - 1] = dataGridView6.Rows[t].Cells[1].Value.ToString();
            }
            f.createXML(mtt, mttrtc);
        }

        private void checkBox4_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox4.Checked)
            {
                textBox2.Visible = true;
                dateTimePicker1.Visible = false;
                checkBox6.Checked = false;
                checkBox5.Checked = false;
            }
            //if (!checkBox4.Checked && !checkBox5.Checked)
            //{
            //    textBox2.Visible = false;
            //    dateTimePicker1.Visible = false;
            //}
        }

        private void checkBox5_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox5.Checked)
            {
                textBox2.Clear();
                textBox2.Visible = false;
                dateTimePicker1.Visible = true;
                checkBox6.Checked = false;
                checkBox4.Checked = false;
            }
            //if (!checkBox5.Checked && !checkBox4.Checked)
            //{
            //    textBox2.Visible = false;
            //    dateTimePicker1.Visible = false;
            //}
        }

        private void checkBox6_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox6.Checked)
            {
                textBox2.Clear();
                textBox2.Visible = false;
                dateTimePicker1.Visible = false;
                checkBox5.Checked = false;
                checkBox4.Checked = false;
            }
        }

        private void dataGridView3_CellContentClick(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {
            OleDbConnection con = new OleDbConnection(ConnectionString);

            con.Open();
            string[] masterarr = new string[0];

            ch1 = (DataGridViewCheckBoxCell)dataGridView1.Rows[dataGridView1.CurrentRow.Index].Cells[0];
            if (ch1.Value == null)
                ch1.Value = false;
            switch (ch1.Value.ToString())
            {
                case "True":
                    ch1.Value = false;

                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView1.Rows[e.RowIndex].Cells["Select"].Value);
                    }
                    // ind = e.RowIndex;
                    string unselect = dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString();
                    dataGridView2.SelectionMode = DataGridViewSelectionMode.FullRowSelect;


                    if (e.ColumnIndex == 0)
                    {
                        for (int i = 0; i < dataGridView2.Rows.Count; i++)
                        {
                            if (dataGridView2.Rows[i].Cells[0].Value.ToString() == unselect)
                            {

                                dataGridView2.Rows.Remove(dataGridView2.Rows[i]);
                                i--;
                            }

                        }
                    }
                    break;
                case "False":
                    ch1.Value = true;
                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView1.Rows[e.RowIndex].Cells["Select"].Value);
                    }

                    if (dataGridView2.Rows.Count != 0)
                    {
                        for (int r = 0; r < dataGridView2.Rows.Count; r++)//****************************
                        {
                            if ((dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() == dataGridView2.Rows[r].Cells[0].Value.ToString()) && dataGridView1.Rows[e.RowIndex].Cells[2].Value.ToString() == dataGridView2.Rows[r].Cells[1].Value.ToString())//******************
                            {
                                MessageBox.Show(" Already in List ");
                                enter = false;
                                break;
                            }
                            else
                            {


                            }
                        }
                    }
                    else
                    {

                        OleDbDataAdapter da = new OleDbDataAdapter("select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [MeterSerialNo] = '" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "'and [Real Time Clock (Date and Time)] = ('" + dataGridView1.Rows[e.RowIndex].Cells[2].Value.ToString() + "')", con);
                        da.Fill(dt1);
                        enter = false;
                    }
                    if (dataGridView2.Rows.Count < 2 && enter == true)
                    {
                        int indd = 1;
                        OleDbDataAdapter da = new OleDbDataAdapter("select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [MeterSerialNo] = '" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "'and [Real Time Clock (Date and Time)] = ('" + dataGridView1.Rows[e.RowIndex].Cells[2].Value.ToString() + "')", con);
                        da.Fill(dt1);
                    }

                    if (dataGridView2.Rows.Count < 2)
                    {

                        dataGridView2.DataSource = dt1;
                        con.Close();
                        enter = true;
                    }
                    else
                    {
                        MessageBox.Show("Only 2 meters can be added");
                    }



                    break;
            }
        }

        private void button7_Click(object sender, EventArgs e)
        {
            for (int test1 = 0; test1 < dataGridView6.RowCount; test1++)
            {
                dataGridView6.Rows.RemoveAt(test1);
                test1--;
            }
            foreach (DataGridViewRow dr in dataGridView5.Rows)
            {
                dr.Cells[0].Value = false;
                datagrid_value = false;
            }
        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {
            for (int test1 = 0; test1 < dataGridView5.RowCount; test1++)
            {
                dataGridView5.Rows.RemoveAt(test1);
                test1--;
            }
            if (comboBox3.SelectedIndex == 2)
            {
                dateTimePicker1.Visible = true;
                label4.Visible = true;
                button8.Visible = true;
                //  button2.Visible = true;
            }
            else if (comboBox3.SelectedIndex == 1)
            {
                dateTimePicker1.Visible = false;
                label4.Visible = false;
                button8.Visible = false;
                OleDbConnection con = new OleDbConnection(ConnectionString);
                con.Open();
                string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                DataTable dt = new DataTable();
                OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                da.Fill(dt);
                dataGridView5.DataSource = dt;
                TreeNode tNode;

                con.Close();
            }
            else if (comboBox3.SelectedIndex == 0)
            {
                dateTimePicker1.Visible = false;
                label4.Visible = false;
                button8.Visible = false;
                OleDbConnection con = new OleDbConnection(ConnectionString);
                con.Open();
                string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                DataTable dt = new DataTable();
                OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                da.Fill(dt);
                dataGridView5.DataSource = dt;
                TreeNode tNode;

                con.Close();
            }
        }

        private void dataGridView5_CellContentClick(object sender, System.Windows.Forms.DataGridViewCellEventArgs e)
        {
            OleDbConnection con = new OleDbConnection(ConnectionString);

            con.Open();
            string[] masterarr = new string[0];

            ch1 = (DataGridViewCheckBoxCell)dataGridView5.Rows[dataGridView5.CurrentRow.Index].Cells[0];
            if (ch1.Value == null)
                ch1.Value = false;
            switch (ch1.Value.ToString())
            {
                case "True":
                    ch1.Value = false;

                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView5.Rows[e.RowIndex].Cells["dataGridViewCheckBoxColumn1"].Value);
                    }
                    // ind = e.RowIndex;
                    string unselect = dataGridView5.Rows[e.RowIndex].Cells[1].Value.ToString();
                    dataGridView6.SelectionMode = DataGridViewSelectionMode.FullRowSelect;


                    if (e.ColumnIndex == 0)
                    {
                        for (int i = 0; i < dataGridView6.Rows.Count; i++)
                        {
                            if (dataGridView6.Rows[i].Cells[0].Value.ToString() == unselect)
                            {

                                dataGridView6.Rows.Remove(dataGridView6.Rows[i]);
                                i--;
                            }

                        }
                    }
                    break;
                case "False":
                    ch1.Value = true;
                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView5.Rows[e.RowIndex].Cells["dataGridViewCheckBoxColumn1"].Value);
                    }

                    if (dataGridView6.Rows.Count != 0)
                    {
                        for (int r = 0; r < dataGridView6.Rows.Count; r++)//****************************
                        {
                            if ((dataGridView5.Rows[e.RowIndex].Cells[1].Value.ToString() == dataGridView6.Rows[r].Cells[0].Value.ToString()) && dataGridView5.Rows[e.RowIndex].Cells[2].Value.ToString() == dataGridView6.Rows[r].Cells[1].Value.ToString())//******************
                            {
                                MessageBox.Show(" Already in List ");
                                enter = false;
                                break;
                            }
                            else
                            {


                            }
                        }
                    }
                    else
                    {

                        OleDbDataAdapter da = new OleDbDataAdapter("select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [MeterSerialNo] = '" + dataGridView5.Rows[e.RowIndex].Cells[1].Value.ToString() + "'and [Real Time Clock (Date and Time)] = ('" + dataGridView5.Rows[e.RowIndex].Cells[2].Value.ToString() + "')", con);
                        da.Fill(dt1);
                        enter = false;
                    }
                    if (dataGridView6.Rows.Count < 2 && enter == true)
                    {
                        int indd = 1;
                        OleDbDataAdapter da = new OleDbDataAdapter("select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [MeterSerialNo] = '" + dataGridView5.Rows[e.RowIndex].Cells[1].Value.ToString() + "'and [Real Time Clock (Date and Time)] = ('" + dataGridView5.Rows[e.RowIndex].Cells[2].Value.ToString() + "')", con);
                        da.Fill(dt1);
                    }

                    //if (dataGridView2.Rows.Count < 2)
                    //{

                    dataGridView6.DataSource = dt1;
                    con.Close();
                    enter = true;
                    //}
                    //else
                    //{
                    //    MessageBox.Show("Only 2 meters can be added");
                    //}



                    break;
            }
        }

        private void button8_Click(object sender, EventArgs e)
        {
            OleDbConnection con = new OleDbConnection(ConnectionString);
            con.Open();
            string dtt = dateTimePicker1.Value.ToShortDateString();
            string query = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [Date] = '" + dtt + "'";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query, con);
            da.Fill(dt);
            dataGridView5.DataSource = dt;
        }



    }
}

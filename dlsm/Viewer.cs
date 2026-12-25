using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using CrystalDecisions.CrystalReports.Engine;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using CrystalDecisions.CrystalReports;
using CrystalDecisions.Shared;
using System.Data.OleDb;
using System.IO;
using System.Drawing.Imaging;
using System.Configuration;

namespace dlsm
{
    public partial class Viewer : Form
    {
        public Viewer(string srlno, string reportt, string pdfprint, string[] arrayreports)
        {
            mtrsrl = srlno;
            reporttype = reportt;
            reportprivew = pdfprint;
            reportss = new string[arrayreports.Length];
            Node = new string[arrayreports.Length];
            Array.Copy(arrayreports, reportss, arrayreports.Length);
            Array.Copy(arrayreports, Node, arrayreports.Length);
            InitializeComponent();
            this.FormClosed += Viewer_FormClosed;
        }

        private void Viewer_FormClosed(object sender, FormClosedEventArgs e)
        {
            try
            {
                ReportDocument rpt = crystalReportViewer1.ReportSource as ReportDocument;
                if (rpt != null)
                {
                    crystalReportViewer1.ReportSource = null;
                    rpt.Close();
                    rpt.Dispose();
                }
            }
            catch
            {
            }
            JetAccess.Close(con);
            con = null;
            JetAccess.ReleasePool();
        }

        string mtrsrl = "";
        string reporttype = "";
        string reportprivew = "";
        string[] reportss = new string[0];
        string mtrrtc = "", mtrrtc1 = "", cmmtr = "";
        // string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        OleDbConnection con;
        OleDbCommand cmd;
        string mtrtype = "";
        string TempFolder = "";
        string path = "";
        Int32 srindex;
        Int32 ph = 1;
        OleDbDataReader dr;
        OleDbDataAdapter da;
        string gg = "";

        TreeNode newNode3;
        string[] Node = new string[0];
        string dbpath = @"C:\AEWBCS\Smart_BCS\1PH\" + Login_Page.bcsversion;
        public void printt()
        {
            con.Close();
            string login = "";
            string passWd = "aewsiddhant";
            try
            {

                string connectionString = null;
                string sql = null;
                con = new OleDbConnection(ConnectionString);
                con.Close();
                con.Open();

                if (reporttype != "All Meter" && reporttype != "")
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };
                    string mtr = "";
                    string g = mtrsrl.ToString();
                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    gg = hh[1] + " " + hh[2];

                    string gg1 = hh[1] + hh[2];
                    string DATE = hh[1].Replace("/", "");
                    string TIME = hh[2].Replace(":", "");
                    gg1 = gg1.Replace("/", "");
                    gg1 = gg1.Replace(":", "");
                    string meterserialno = mtrsrl.ToString();
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    con.Open();
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string ch1 = (cmd.ExecuteScalar().ToString());
                    string Index = ch1.ToString();
                    srindex = (Convert.ToInt32(Index) + 1);
                    sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + srindex + "";
                    OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                    DataSet ds1 = new DataSet();
                    dscmd.Fill(ds1, "GeneralTbl");


                    string select_table11 = "SELECT History FROM TOD2 where Index LIKE'" + ph + "'";
                    cmd = new OleDbCommand(select_table11, con);
                    string ConsumerLocation1 = (String)cmd.ExecuteScalar();

                    SaveFileDialog _SD = new SaveFileDialog();


                    string foldername1 = "DLSMRP";
                    string allpath = mtr + "_" + DATE + "_" + TIME;

                    if (!Directory.Exists(@"C:\AEWBCS\Smart_BCS\1PH\" + foldername1))
                    {
                        Directory.CreateDirectory(@"C:\AEWBCS\1PH\" + foldername1);
                    }
                    string abz = (@"C:\AEWBCS\\Smart_BCS\\1PH\\DLSMRP\\" + allpath);
                    if (Directory.Exists(@"C:\AEWBCS\Smart_BCS\1PH\DLSMRP\"))
                    {

                        Directory.CreateDirectory(@"C:\AEWBCS\Smart_BCS\1PH\DLSMRP\" + allpath);

                        path = @"C:\AEWBCS\Smart_BCS\1PH\DLSMRP\" + allpath;

                    }
                    TempFolder = path;
                    OleDbDataReader dr1;
                    string query11 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                    cmd = new OleDbCommand(query11, con);
                    string checkindbill11 = (cmd.ExecuteScalar().ToString());

                    string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill11 + "";

                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                    string query111 = "Select [MeterDetail] from GeneralTbl where [Index] = " + checkindbill11 + "";

                    OleDbCommand cmd11 = new OleDbCommand(query111, con);
                    string mtrde = (cmd11.ExecuteScalar().ToString());
                    if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                    {
                        mtrtype = "3phase";
                    }
                    else if (chechmtrtype.Contains("1P-2W") || chechmtrtype.Contains("1-Ph, 2-Wire, Static Watt-Hour Smart Meter"))
                    {
                        mtrtype = "1-Ph, 2-Wire";
                    }
                    else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                    {
                        mtrtype = "3phase";
                    }
                    ExportOptions CrExportOptions;
                    DiskFileDestinationOptions CrDiskFileDestinationOptions = new DiskFileDestinationOptions();
                    PdfRtfWordFormatOptions CrFormatTypeOptions = new PdfRtfWordFormatOptions();
                    query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                    cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());

                    for (int i = 0; i < Node.Length; i++)
                    {

                        if (Node[i].ToString() == "Name Plate Details")
                        {
                            DataSet ds = new DataSet();

                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "GeneralTbl");
                            string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "Cmri");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {


                                if (ds.Tables["Cmri"].Rows.Count >= 1 && ds.Tables["Cmri"].Rows[0][0].ToString() == "Direct-Meter")
                                {


                                    DirectnameplateNew cryRpt = new DirectnameplateNew();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\NamePlate Details Report.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }
                                else
                                {


                                    //NamePlatedetails objRpt = new NamePlatedetails();
                                    DirectnameplateNew cryRpt = new DirectnameplateNew();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\NamePlate Details Report.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }

                            }
                            else
                            {
                                //MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                con.Close();
                            }

                        }

                        else if (Node[i].ToString() == "Instantaneous Profile")
                        {
                            DataSet ds = new DataSet();
                            string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }
                            string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            string kwhexport = ds.Tables["Billing1"].Rows[0][61].ToString();
                            string kvahexport = ds.Tables["Billing1"].Rows[0][62].ToString();
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                if (mtrtype == "3phase" || (mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire"))
                                {
                                    //phaseINST objRpt = new phaseINST();

                                    INST_For_All cryRpt = new INST_For_All();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();


                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Instantaneous Profile Report.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }

                            }
                            else
                            {
                                // MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "Daily Load Profile")
                        {
                            string[] vl = new string[3] { "Daily Load Profile", "Daily Load Profile(Consumption)", "Daily Load Derived Report" };
                            foreach (string rep in vl)
                            {
                                if (rep.ToString() == "Daily Load Profile")
                                {
                                    string a = "";
                                    DataSet ds = new DataSet();
                                    //  OleDbDataReader dr1;
                                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                    da1.Fill(ds, "GeneralTbl1");
                                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                    {
                                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                        // c.Open();
                                        cmd1 = new OleDbCommand(Test, con);
                                        dr1 = cmd1.ExecuteReader();
                                    }

                                    string cmdd1 = "SELECT * FROM Day_Load_Profile_up  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] DESC";
                                    // string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                                    da = new OleDbDataAdapter(cmdd1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1 && mtrtype == "3phase")
                                    {
                                        // Dayload objRpt = new Dayload();
                                        Copy_of_Dayload cryRpt = new Copy_of_Dayload();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();

                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }
                                    else if (ds.Tables["Billing1"].Rows.Count >= 1 && (mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire") && Login_Page.boardname != "PSPCL")
                                    {
                                        if (REPORT_VIEW.sort == "FIFO")
                                        {

                                            singlephaseCopy_of_Dayload cryRpt = new singlephaseCopy_of_Dayload();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();

                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                        else
                                        {
                                            DescsinglephaseCopy_of_Dayload cryRpt = new DescsinglephaseCopy_of_Dayload();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();

                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }

                                    }
                                    else if (ds.Tables["Billing1"].Rows.Count >= 1 && (mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire") && Login_Page.boardname == "PSPCL")
                                    {

                                        DayloadwithoutMD cryRpt = new DayloadwithoutMD();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();

                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();

                                    }
                                }

                                if (rep.ToString() == "Daily Load Profile(Consumption)")
                                {
                                    DataSet ds = new DataSet();

                                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                    da1.Fill(ds, "GeneralTbl1");
                                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                    {
                                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                        // c.Open();
                                        cmd1 = new OleDbCommand(Test, con);
                                        dr1 = cmd1.ExecuteReader();
                                    }
                                    string sql1 = "SELECT * FROM Day_Load_Profile_up  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] DESC";
                                    da = new OleDbDataAdapter(sql1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1 && mtrtype == "3phase")
                                    {
                                        // Dayload objRpt = new Dayload();
                                        phaseDayload cryRpt = new phaseDayload();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();

                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Profile(Consumption).pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }
                                    else if (ds.Tables["Billing1"].Rows.Count >= 1 && (mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire"))
                                    {

                                        SinglephaseDayload cryRpt = new SinglephaseDayload();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();

                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Profile(Consumption).pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();

                                    }
                                }
                                if (rep.ToString() == "Daily Load Derived Report")
                                {
                                    DataSet ds = new DataSet();

                                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                    da1.Fill(ds, "GeneralTbl1");
                                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                    {
                                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                        // c.Open();
                                        cmd1 = new OleDbCommand(Test, con);
                                        dr1 = cmd1.ExecuteReader();
                                    }
                                    string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] DESC";
                                    da = new OleDbDataAdapter(sql1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                    {
                                        // Dayload objRpt = new Dayload();
                                        phaseDayloadDrived cryRpt = new phaseDayloadDrived();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();

                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Derived Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }
                                    else
                                    {

                                        phaseDayloadDrived cryRpt = new phaseDayloadDrived();

                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();

                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Derived Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }
                                }
                            }
                        }
                        else if (Node[i].ToString() == "Block Load Profile")
                        {

                            string[] vl = new string[5] { "Load Surevy Derived Report", "Block Load Profile", "MAX/MIN Load Surevy Report", "Load Surevy Energy Report", "Load Surevy VI Report" };
                            foreach (string rep in vl)
                            {

                                string a = "";

                                if (rep.ToString() == "Load Surevy Derived Report")
                                {

                                    DataSet ds = new DataSet();

                                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                    da1.Fill(ds, "GeneralTbl1");
                                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                    {
                                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                        cmd1 = new OleDbCommand(Test, con);
                                        dr1 = cmd1.ExecuteReader();
                                    }
                                    string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                                    da = new OleDbDataAdapter(sql1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                    {
                                        if (mtrtype == "3phase")
                                        {

                                            Copy_of_phaseLoadSurvey cryRpt = new Copy_of_phaseLoadSurvey();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy Derived Profile.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                        else
                                        {
                                            Copy_of_phaseLoadSurvey cryRpt = new Copy_of_phaseLoadSurvey();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy Derived Profile.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                    }
                                    else
                                    {

                                        con.Close();
                                    }
                                }
                                if (rep.ToString() == "Block Load Profile")
                                {

                                    DataSet ds = new DataSet();
                                    string typereport = "";

                                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                    da1.Fill(ds, "GeneralTbl1");
                                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                    {
                                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                        // c.Open();
                                        cmd1 = new OleDbCommand(Test, con);
                                        dr1 = cmd1.ExecuteReader();
                                    }
                                    string sql1 = "SELECT * FROM [LoadSuervay] WHERE [Index] = " + checkindbill1 + " ";

                                    da = new OleDbDataAdapter(sql1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                    {
                                        if (mtrtype == "3phase")
                                        {
                                            phaseLoadSurvey cryRpt = new phaseLoadSurvey();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                        else
                                        {
                                            if (REPORT_VIEW.sort == "FIFO")
                                            {
                                                AscLoadSurvey cryRpt = new AscLoadSurvey();

                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile Report.pdf";
                                                CrExportOptions = cryRpt.ExportOptions;
                                                {
                                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                                }
                                                cryRpt.Export();
                                                cryRpt.Close();
                                            }
                                            else
                                            {

                                                LoadSurvey cryRpt = new LoadSurvey();
                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile Report.pdf";
                                                CrExportOptions = cryRpt.ExportOptions;
                                                {
                                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                                }
                                                cryRpt.Export();
                                                cryRpt.Close();
                                            }
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                        con.Close();
                                    }
                                }
                                if (rep.ToString() == "Load Surevy VI Report")
                                {
                                    DataSet ds = new DataSet();

                                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                    da1.Fill(ds, "GeneralTbl1");
                                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                    {
                                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                        cmd1 = new OleDbCommand(Test, con);
                                        dr1 = cmd1.ExecuteReader();
                                    }
                                    string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                                    da = new OleDbDataAdapter(sql1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                    {
                                        if (mtrtype == "3phase")
                                        {

                                            VI_phaseLoadSurvey cryRpt = new VI_phaseLoadSurvey();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy VI Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                        else
                                        {
                                            Copy_of_VI_phaseLoadSurvey cryRpt = new Copy_of_VI_phaseLoadSurvey();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy VI Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                    }
                                    else
                                    {

                                        con.Close();
                                    }
                                }
                                if (rep.ToString() == "Load Surevy Energy Report")
                                {
                                    DataSet ds = new DataSet();

                                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                    da1.Fill(ds, "GeneralTbl1");
                                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                    {
                                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                        cmd1 = new OleDbCommand(Test, con);
                                        dr1 = cmd1.ExecuteReader();
                                    }
                                    string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                                    da = new OleDbDataAdapter(sql1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                    {
                                        if (mtrtype == "3phase")
                                        {

                                            kwhphaseLoadSurvey cryRpt = new kwhphaseLoadSurvey();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy Energy Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                        else if ((mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire"))
                                        {
                                            singlekwhphaseLoadSurvey cryRpt = new singlekwhphaseLoadSurvey();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy Energy Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                    }
                                    else
                                    {

                                        con.Close();
                                    }
                                }
                                if (rep.ToString() == "MAX/MIN Load Surevy Report")
                                {
                                    DataSet ds = new DataSet();

                                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                    da1.Fill(ds, "GeneralTbl1");
                                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                    {
                                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                        cmd1 = new OleDbCommand(Test, con);
                                        dr1 = cmd1.ExecuteReader();
                                    }
                                    string sql1 = "SELECT * FROM LoadSuervayMAXMIN WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                                    da = new OleDbDataAdapter(sql1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                    {
                                        if (mtrtype == "3phase")
                                        {

                                            maxldreport cryRpt = new maxldreport();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\MAX/MIN Load Surevy Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                        else
                                        {
                                            LoadSurvey cryRpt = new LoadSurvey();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\MAX/MIN Load Surevy Report.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                            cryRpt.Close();
                                        }
                                    }
                                    else
                                    {
                                        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                        con.Close();
                                    }
                                }
                            }
                        }


                        else if (Node[i].ToString() == "Power Failure")
                        {
                            DataSet ds = new DataSet();

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }
                            string sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {

                                Power_Fail cryRpt = new Power_Fail();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Power Failure Report.pdf";
                                CrExportOptions = cryRpt.ExportOptions;
                                {
                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                }
                                cryRpt.Export();
                                cryRpt.Close();
                            }
                            else
                            {
                                MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                con.Close();
                            }
                        }


                        else if (Node[i].ToString() == "Tamper_Summary")
                        {
                            DataSet ds = new DataSet();
                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "GeneralTbl");

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }

                            string sql1 = "SELECT * FROM Temper_Summary    WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {

                                if (mtrtype == "3phase")
                                {
                                    // BiMode1 cryRpt = new BiMode1();
                                    TAMPER_Summary cryRpt = new TAMPER_Summary();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Tamper_Summary.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }
                                else
                                {
                                    // BiMode1 cryRpt = new BiMode1();
                                    TAMPER_Summary cryRpt = new TAMPER_Summary();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Tamper_Summary.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }
                            }
                        }
                        else if (Node[i].ToString() == "NONROLLOVER TAMPER Profile")
                        {
                            DataSet ds = new DataSet();

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }

                            string sql1 = "SELECT * FROM NonRollOver_tampnew WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {

                                if (mtrtype == "3phase" || (mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire"))
                                {

                                    //   NONROLLOVER_TAMPER_Profile objRpt = new NONROLLOVER_TAMPER_Profile();
                                    Single_Phase_NONROLLOVER_TAMPER_Profile cryRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\NonRollOver_Tamper_Profile Report.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }
                                else
                                {

                                }
                            }
                        }
                        else if (Node[i].ToString() == "Current Event Profile")
                        {
                            DataSet ds = new DataSet();

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                // c.Open();
                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }

                            string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {

                                if (mtrtype == "3phase")
                                {

                                    Current_Phase_Tamp cryRpt = new Current_Phase_Tamp();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current Tamper Profile Report.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }
                                else
                                {
                                    if (REPORT_VIEW.sort == "FIFO")
                                    {
                                        singlephaseCurrent_Phase_Tamp cryRpt = new singlephaseCurrent_Phase_Tamp();

                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current Tamper Profile Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }
                                    else
                                    {
                                        singlephaseCurrent_Phase_Tampwithduration cryRpt = new singlephaseCurrent_Phase_Tampwithduration();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current Tamper Profile Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }

                                }
                            }
                            else
                            {

                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "Other Event Profile")
                        {
                            DataSet ds = new DataSet();

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }

                            string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {

                                if (mtrtype == "3phase")
                                {

                                    Phase_Tamp cryRpt = new Phase_Tamp();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Other Tamper Profile Report.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }
                                else
                                {
                                    if (REPORT_VIEW.sort == "FIFO")
                                    {
                                        Tamp cryRpt = new Tamp();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Other Tamper Profile Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }
                                    else
                                    {
                                        Tampduration cryRpt = new Tampduration();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Other Tamper Profile Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }


                                }
                            }
                            else
                            {

                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "Voltage Event Profile")
                        {
                            DataSet ds = new DataSet();


                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                // c.Open();
                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }

                            string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {

                                if (mtrtype == "3phase")
                                {

                                    Voltage_Phase_Tamp cryRpt = new Voltage_Phase_Tamp();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage Tamper Profile Report.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();
                                }
                                else
                                {
                                    if (REPORT_VIEW.sort == "FIFO")
                                    {
                                        Single_Voltage_Phase_Tamp cryRpt = new Single_Voltage_Phase_Tamp();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage Tamper Profile Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }
                                    else
                                    {
                                        Single_Voltage_Phase_Tampwithduration cryRpt = new Single_Voltage_Phase_Tampwithduration();

                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage Tamper Profile Report.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                        cryRpt.Close();
                                    }


                                }
                            }
                            else
                            {

                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "Billing Profile")
                        {
                            DataSet ds = new DataSet();

                            sql = "SELECT * FROM TransStatus WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "GeneralTbl2");

                            string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO consumer_report " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                // c.Open();
                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }


                            string sql1 = "SELECT * FROM Billing_Profile2 WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");

                            string mtamper = "";
                            string kwhexport = "";
                            string kvahexport = "";
                            try
                            {
                                string qu = "Select [PFY] from GeneralTbl where [Index] = " + checkindbill1 + "";

                                OleDbCommand cm = new OleDbCommand(qu, con);
                                string billprofile = (cm.ExecuteScalar().ToString());
                                Int32 bil = Convert.ToInt32(billprofile);
                                if (ds.Tables["Billing1"].Rows.Count >= 1)
                                {

                                    crystalReportViewer1.Refresh();

                                    Copy_of_INST_For_All cryRpt = new Copy_of_INST_For_All();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile Report.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                    cryRpt.Close();

                                }
                                else
                                {

                                    con.Close();
                                }
                            }
                            catch (Exception o)
                            {
                                crystalReportViewer1.Refresh();
                                Copy_of_INST_For_All cryRpt = new Copy_of_INST_For_All();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile Report.pdf";
                                CrExportOptions = cryRpt.ExportOptions;
                                {
                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                }
                                cryRpt.Export();
                                cryRpt.Close();
                            }
                        }
                        else if (Node[i].ToString() == "TOD")
                        {
                            DataSet ds = new DataSet();

                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "GeneralTbl");

                            string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";

                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing");
                            sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";

                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");

                            sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";

                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing");

                            string t1kwmd = ds.Tables["Billing"].Rows[0][31].ToString();
                            string t1kvamd = ds.Tables["Billing"].Rows[0][49].ToString();
                            string t1kvah = ds.Tables["Billing"].Rows[0][19].ToString();

                            sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";

                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            string noofzone = ds.Tables["Billing1"].Rows[0][0].ToString();

                            if (ds.Tables["Billing1"].Rows.Count >= 1 && (noofzone == "8" || noofzone == "7") && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                                {
                                    TOD11 cryRpt = new TOD11();

                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (t1kvamd == "" && t1kwmd == "")
                                {
                                    TOD8zonewithoutMD cryRpt = new TOD8zonewithoutMD();

                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                                else if (t1kvamd == "" && t1kvah == "")
                                {
                                    TOD8zonewithoutkvah cryRpt = new TOD8zonewithoutkvah();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                            }


                            else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "2" || noofzone == "1") && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                                {
                                    TOD2zone cryRpt = new TOD2zone();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                                else if (t1kvamd == "" && t1kwmd == "")
                                {
                                    TOD2zonewithoutMD cryRpt = new TOD2zonewithoutMD();
                                    // todd objRpt = new todd();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                                else if (t1kvamd == "" && t1kvah == "")
                                {
                                    TOD2zonewithoutkvah cryRpt = new TOD2zonewithoutkvah();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                            }
                            else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "4" || noofzone == "3") && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                                {
                                    TOD4zone cryRpt = new TOD4zone();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                                else if (t1kvamd == "" && t1kwmd == "")
                                {
                                    TOD4zonewithoutMD cryRpt = new TOD4zonewithoutMD();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (t1kvamd == "" && t1kvah == "")
                                {
                                    TOD4zonewithoutkvah cryRpt = new TOD4zonewithoutkvah();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();


                                }
                            }
                            else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "6" || noofzone == "5") && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                                {
                                    TOD6zone cryRpt = new TOD6zone();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (t1kvamd == "" && t1kwmd == "")
                                {
                                    TOD6zonewithoutMD cryRpt = new TOD6zonewithoutMD();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (t1kvamd == "" && t1kvah == "")
                                {
                                    TOD6zonewithoutkvah cryRpt = new TOD6zonewithoutkvah();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }

                        }
                        else if (Node[i].ToString() == "Programmable Parameter")
                        {
                            DataSet ds = new DataSet();

                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "GeneralTbl");

                            string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            query1 = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";
                            //   con.Open();
                            cmd1 = new OleDbCommand(query1, con);
                            string pseq = (cmd1.ExecuteScalar().ToString());

                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                if (pseq != "")
                                {
                                    Programable_Parameter cryRpt = new Programable_Parameter();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Programable_Parameter.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else
                                {
                                    Programable_Parameter_withoutPSeq cryRpt = new Programable_Parameter_withoutPSeq();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Programable_Parameter.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                        }
                        else if (Node[i].ToString() == "Self Diagnostic")
                        {
                            DataSet ds = new DataSet();


                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                // c.Open();
                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }

                            string sql1 = "SELECT * FROM TransStatus_up WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                // LoadSurvey objRpt = new LoadSurvey();
                                Status1 cryRpt = new Status1();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Self Diagnostic Report.pdf";
                                CrExportOptions = cryRpt.ExportOptions;
                                {
                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                }
                                cryRpt.Export();
                                cryRpt.Close();
                            }
                            else
                            {

                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "Control Event Profile")
                        {
                            DataSet ds = new DataSet();

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                // c.Open();
                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }
                            string sql1 = "SELECT * FROM Event_tamper_up WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                // event_tamper objRpt = new event_tamper();
                                Eventtamp cryRpt = new Eventtamp();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Control Event Profile Report.pdf";
                                CrExportOptions = cryRpt.ExportOptions;
                                {
                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                }
                                cryRpt.Export();
                                cryRpt.Close();
                            }
                            else
                            {

                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "Active TOD")
                        {
                            DataSet ds = new DataSet();

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }
                            string sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "todtimming");
                            if (ds.Tables["todtimming"].Rows.Count >= 1)
                            {
                                TOD_timming cryRpt = new TOD_timming();

                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Active TOD Report.pdf";
                                CrExportOptions = cryRpt.ExportOptions;
                                {
                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                }
                                cryRpt.Export();
                                cryRpt.Close();
                            }
                            else
                            {
                                MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "Passive TOD")
                        {
                            DataSet ds = new DataSet();

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }
                            string sql1 = "SELECT * FROM passive_TODzones_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "todtimming");
                            if (ds.Tables["todtimming"].Rows.Count >= 1)
                            {
                                Copy_of_TOD_timming cryRpt = new Copy_of_TOD_timming();

                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Passive TOD Report.pdf";
                                CrExportOptions = cryRpt.ExportOptions;
                                {
                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                }
                                cryRpt.Export();
                                cryRpt.Close();
                            }
                            else
                            {
                                MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "TOD_Tarrif")
                        {
                            DataSet ds = new DataSet();
                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "GeneralTbl");
                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                // c.Open();
                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }
                            string sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                TOD_timming cryRpt = new TOD_timming();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD_Tarrif.pdf";
                                CrExportOptions = cryRpt.ExportOptions;
                                {
                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                }
                                cryRpt.Export();
                                cryRpt.Close();
                            }
                        }
                        else if (Node[i].ToString() == "Transaction Event")
                        {
                            DataSet ds = new DataSet();

                            string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            da1.Fill(ds, "GeneralTbl1");
                            if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            {
                                string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                // c.Open();
                                cmd1 = new OleDbCommand(Test, con);
                                dr1 = cmd1.ExecuteReader();
                            }
                            string sql1 = "SELECT * FROM transction_tampernew WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                            {
                                // transaction_event objRpt = new transaction_event();
                                Copy_of_Eventtamp cryRpt = new Copy_of_Eventtamp();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Transaction Event Report.pdf";
                                CrExportOptions = cryRpt.ExportOptions;
                                {
                                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                }
                                cryRpt.Export();
                                cryRpt.Close();
                            }
                            else
                            {
                                MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                con.Close();
                            }
                        }
                        else if (Node[i].ToString() == "POH Profile")
                        {
                            DataSet ds = new DataSet();

                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "GeneralTbl");

                            string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            //   LoadSurvey objRpt = new LoadSurvey();
                            if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables["Billing1"].Rows[0][64].ToString() != "")
                            {
                                if (mtrtype == "3phase" && mtrde.Contains("Allied"))
                                {
                                    Transaction1 cryRpt = new Transaction1();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (mtrtype == "3phase" && mtrde.Contains("GENUS"))
                                {
                                    GenusTransaction1 cryRpt = new GenusTransaction1();

                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (mtrtype == "3phase" && mtrde.Contains("HPL"))
                                {
                                    HPLTransaction1 cryRpt = new HPLTransaction1();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (mtrtype == "3phase" && mtrde.Contains("LARSEN AND TOUBRO LIMITED"))
                                {
                                    LNTTransaction1 cryRpt = new LNTTransaction1();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (mtrtype == "3phase" && mtrde.Contains("AVON"))
                                {
                                    AvonTransaction1 cryRpt = new AvonTransaction1();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else
                                {
                                    otherTransaction1 cryRpt = new otherTransaction1();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                        }

                    }

                    MessageBox.Show("PDF generated and saved successfully.\r\n\r\nFile Location:\r\n" + path, "PDF Generation Successful", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    con.Close();
                }
                else
                {
                    MessageBox.Show("First select the Meter from MeterList.");
                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
            con.Close();
        }
        // report type -> table the viewer reads for it
        private string ReportTableFor(string rt)
        {
            switch (rt)
            {
                case "Control Event Profile": return "Event_tamper_up";
                case "Transaction Event": return "transction_tampernew";
                case "Active TOD": return "TODzones_Up";
                case "Active Week": return "Active_Week_Up";
                case "Active Season": return "Active_Season_Up";
                case "Passive TOD": return "passive_TODzones_up";
                case "Passive Week": return "passive_Week_up";
                case "Passive Season": return "passive_Season_up";
                case "Non-Roll Over Event Profile": return "NonRollOver_tampnew";
                case "Current Event Profile": return "Up_Current_Temper_statusSort";
                case "Voltage Event Profile": return "Up_Voltage_Temper_statusSort";
                case "Other Event Profile": return "Voltage_tamp";
                case "Self Diagnostic": return "TransStatus_up";
                default: return null;
            }
        }

        private void WaitForReportData(string index)
        {
            string tbl = ReportTableFor(reporttype);
            if (tbl == null) return;
            int cnt = 0;
            for (int tryNo = 0; tryNo < 10; tryNo++)
            {
                try
                {
                    using (OleDbConnection wc = JetAccess.Open(ConnectionString, null))
                    using (OleDbCommand wcmd = new OleDbCommand("SELECT COUNT(*) FROM [" + tbl + "] WHERE [Index] = " + index, wc))
                    {
                        cnt = Convert.ToInt32(wcmd.ExecuteScalar());
                    }
                }
                catch { cnt = 0; }
                if (cnt > 0) return;
                System.Threading.Thread.Sleep(500);
            }
            // still empty: log what the table really holds so the cause can be seen (stale index, empty copy, ...)
            try
            {
                string held = "";
                using (OleDbConnection wc = JetAccess.Open(ConnectionString, null))
                using (OleDbCommand wcmd = new OleDbCommand("SELECT [Index], COUNT(*) FROM [" + tbl + "] GROUP BY [Index]", wc))
                using (OleDbDataReader r = wcmd.ExecuteReader())
                {
                    while (r.Read()) held += r[0] + "=" + r[1] + " rows; ";
                }
                System.IO.File.AppendAllText(@"C:\AEWBCS\SMARTBCS\1PH\ERROR_LOG\report_sql_error.txt",
                    DateTime.Now + " VIEWER no data: report=" + reporttype + " table=" + tbl + " wantedIndex=" + index + " tableHolds=[" + held + "]\r\n");
            }
            catch { }
        }

        public void show()
        {
            con = JetAccess.EnsureOpen(ConnectionString, con);

            string login = "";
            string mtr = "";
            string gg = "";
            // string passWd = "aewsiddhant";
            string passWd = "";
            OleDbDataReader dr1;
            DataSet ds = new DataSet();

            string g = mtrsrl.ToString();
            if (g.Length < 7)
            {


                mtr = g.Substring(0, 6);
                gg = g.Substring(7, 14);

            }
            //else
            //{
            //    string[] hh = new string[0];
            //    string[] ar = new string[1] { " " };

            //    hh = g.Split(' ', '\r');

            //    mtr = hh[0];
            //    if (hh[2] == "")
            //    {
            //        gg = hh[1] + "  " + hh[3];
            //    }
            //    else
            //    {
            //        gg = hh[1] + " " + hh[2];
            //    }
            //}
            else
            {
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };

                hh = g.Split(' ', '\r');

                if (hh.Length < 3)
                {
                    MessageBox.Show(
                        "Please select a valid meter reading (with date and time) from the meter list on the left, then try again.",
                        "Select a Meter Reading",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    this.Close();
                    return;
                }

                mtr = hh[0];
                if (hh[2] == "")
                {
                    if (hh.Length < 4)
                    {
                        MessageBox.Show(
                            "Please select a valid meter reading (with date and time) from the meter list on the left, then try again.",
                            "Select a Meter Reading",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Warning);
                        this.Close();
                        return;
                    }
                    gg = hh[1] + "  " + hh[3];
                }
                else
                {
                    gg = hh[1] + " " + hh[2];
                }
            }

            string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
            con = JetAccess.EnsureOpen(ConnectionString, con);
            OleDbCommand cmd = new OleDbCommand(query, con);
            string checkindbill1 = (cmd.ExecuteScalar().ToString());

            // Report tables ("..._up", "...new") are copied per meter by the report page just before this window opens.
            // Wait briefly until the rows for this meter are visible, instead of instantly saying "DATA NOT AVAILABLE".
            WaitForReportData(checkindbill1);

            string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

            OleDbCommand cmd1 = new OleDbCommand(query1, con);
            string chechmtrtype = (cmd1.ExecuteScalar().ToString());
            if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
            {
                mtrtype = "3phase";
            }
            else if (chechmtrtype.Contains("1P-2W") || chechmtrtype.Contains("1-Ph, 2-Wire, Static Watt-Hour Smart Meter"))
            {
                mtrtype = "1-Ph, 2-Wire";
                string version = "3200 Imp/kWh";
                string query1y = "UPDATE GeneralTbl SET [kwhMeterConstant]=('" + version + "') WHERE [Index]=(" + checkindbill1 + ")";
                cmd = new OleDbCommand(query1y, con);
                cmd.ExecuteScalar();
                version = "1";
                query1y = "UPDATE GeneralTbl SET [kvarhMeterConstant]=('" + version + "') WHERE [Index]=(" + checkindbill1 + ")";
                cmd = new OleDbCommand(query1y, con);
                cmd.ExecuteScalar();
            }
            else if (chechmtrtype.Contains("1P-2W Smart Meter") || chechmtrtype.Contains("1P-2W") || chechmtrtype.Contains("1-Ph, 2-Wire, Static Watt-Hour Smart Meter"))
            {
                mtrtype = "1-Ph, 2-Wire";
                string version = "3200 Imp/kWh";
                string query1y = "UPDATE GeneralTbl SET [kwhMeterConstant]=('" + version + "') WHERE [Index]=(" + checkindbill1 + ")";
                cmd = new OleDbCommand(query1y, con);
                cmd.ExecuteScalar();
                version = "1";
                query1y = "UPDATE GeneralTbl SET [kvarhMeterConstant]=('" + version + "') WHERE [Index]=(" + checkindbill1 + ")";
                cmd = new OleDbCommand(query1y, con);
                cmd.ExecuteScalar();
            }
            else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
            {
                mtrtype = "3phase";
            }
            if (reporttype == "Name Plate Details")
            {

                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "Cmri");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {


                    //if (ds.Tables["Cmri"].Rows.Count >= 1 &&
                    //    ds.Tables["Cmri"].Rows[0][0].ToString() == "Direct-Meter")
                    //{
                    //    DirectnameplateNew objRpt = new DirectnameplateNew();
                    //    objRpt.SetDataSource(ds);
                    //    // NO SetDatabaseLogon line!
                    //    objRpt.SetDatabaseLogon(login, passWd);
                        
                    //    crystalReportViewer1.ReportSource = objRpt;
                    //    crystalReportViewer1.Refresh();
                    //    con.Close();
                    //}
                    //else
                    //{
                        if (Login_Page.boardname.ToUpper() == "BSES")
                        {
                            BSESnameplateNew objRpt = new BSESnameplateNew();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            int wt = crystalReportViewer1.ToolPanelWidth;
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else
                        {

                            //NamePlatedetails objRpt = new NamePlatedetails();
                            DirectnameplateNew objRpt = new DirectnameplateNew();
                            objRpt.SetDataSource(ds);
                          //  objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            int wt = crystalReportViewer1.ToolPanelWidth;
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                  //  }

                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Load Survey Graph")
            {

                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                string sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "Cmri");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    //chartreport objRpt = new chartreport();
                    //objRpt.SetDataSource(ds);
                    //objRpt.SetDatabaseLogon(login, passWd);
                    //crystalReportViewer1.ReportSource = objRpt;
                    //int wt = crystalReportViewer1.ToolPanelWidth;
                    //crystalReportViewer1.Refresh();
                    //con.Close();




                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Day Load Graph")
            {

                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                string sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "Cmri");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {


                    if (ds.Tables["Cmri"].Rows.Count >= 1)
                    {

                        //dayloadgraphreport objRpt = new dayloadgraphreport();
                        //objRpt.SetDataSource(ds);
                        //objRpt.SetDatabaseLogon(login, passWd);
                        //crystalReportViewer1.ReportSource = objRpt;
                        //int wt = crystalReportViewer1.ToolPanelWidth;
                        //crystalReportViewer1.Refresh();
                        //con.Close();
                    }
                    else
                    {


                        NamePlatedetails objRpt = new NamePlatedetails();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        int wt = crystalReportViewer1.ToolPanelWidth;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }

                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Instantaneous Profile")
            {

                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                string kwhexport = ds.Tables["Billing1"].Rows[0][61].ToString();
                string kvahexport = ds.Tables["Billing1"].Rows[0][62].ToString();
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase" || mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire")
                    {
                        //phaseINST objRpt = new phaseINST();

                        INST_For_All objRpt = new INST_For_All();
                        objRpt.SetDataSource(ds);
                        //objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (kwhexport == "" && kvahexport == "")
                    {
                        INST objRpt = new INST();

                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (kwhexport != "" && kvahexport != "")
                    {
                        INST_SM objRpt = new INST_SM();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "MD Billing Profile")
            {
                ds = new DataSet();
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                //     string sql1 = "SELECT * FROM MDBilling_Profile  WHERE [Index] = " + checkindbill1 + "";
                string sql1 = "SELECT * FROM mdbill  WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    // Dayload objRpt = new Dayload();
                    //  mdbillINST_For_All objRpt = new mdbillINST_For_All();
                    mdbillrpt3 objRpt = new mdbillrpt3();
                    //   MDbillingprofile objRpt = new MDbillingprofile();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    //con.Close();
                }
                else
                {

                    //Copy_of_Dayload objRpt = new Copy_of_Dayload();

                    //objRpt.SetDataSource(ds);
                    //objRpt.SetDatabaseLogon(login, passWd);
                    //crystalReportViewer1.ReportSource = objRpt;

                    //crystalReportViewer1.Refresh();
                    //con.Close();


                }

            }
            else if (reporttype == "Daily Load Profile")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                //if (REPORT_VIEW.sort == "FIFO")
                //{
                    string cmdd1 = "SELECT * FROM Day_Load_Profile_up  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] ASC";

                    da = new OleDbDataAdapter(cmdd1, con);
                    da.Fill(ds, "Billing1");
                    DescsinglephaseCopy_of_Dayload objRpt = new DescsinglephaseCopy_of_Dayload();
                    //singlephaseCopy_of_Dayload objRpt = new singlephaseCopy_of_Dayload();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
                //}
                //else
                //{
                //    //  string cmdd1 = "SELECT * FROM Day_Load_Profile_up  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] DESC";
                //    string cmdd1 = "SELECT * FROM Day_Load_Profile_up  WHERE [Index] = " + checkindbill1 + "";

                //    da = new OleDbDataAdapter(cmdd1, con);
                //    da.Fill(ds, "Billing1");

                //    //DescsinglephaseCopy_of_Dayload objRpt = new DescsinglephaseCopy_of_Dayload();
                //     singlephaseCopy_of_Dayload objRpt = new singlephaseCopy_of_Dayload();
                //    objRpt.SetDataSource(ds);
                //    objRpt.SetDatabaseLogon(login, passWd);
                //    crystalReportViewer1.ReportSource = objRpt;

                //    crystalReportViewer1.Refresh();
                //    con.Close();
                //}


                // }
            }
            else if (reporttype == "Daily Load Profile(Consumption)")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Day_Load_Profile_up  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] DESC";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1 && mtrtype == "3phase")
                {
                    // Dayload objRpt = new Dayload();
                    phaseDayload objRpt = new phaseDayload();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else if (ds.Tables["Billing1"].Rows.Count >= 1 && (mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire"))
                {

                    SinglephaseDayload objRpt = new SinglephaseDayload();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();


                }
            }
            else if (reporttype == "Daily Load Derived Report")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Day_Load_Profile_up  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] DESC";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    // Dayload objRpt = new Dayload();
                    phaseDayloadDrived objRpt = new phaseDayloadDrived();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {

                    phaseDayloadDrived objRpt = new phaseDayloadDrived();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();


                }
            }
            else if (reporttype == "Uni-Directional MODE 1")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Unimode1    WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    // Dayload objRpt = new Dayload();
                    UniMode1 objRpt = new UniMode1();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {

                    UniMode1 objRpt = new UniMode1();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();


                }
            }

            else if (reporttype == "Tamper_Summary")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Temper_Summary    WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    // Dayload objRpt = new Dayload();

                    TAMPER_Summary objRpt = new TAMPER_Summary();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {

                    TAMPER_Summary objRpt = new TAMPER_Summary();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();


                }
            }
            else if (reporttype == "Block Load Profile")
            {
                string typereport = "";



                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                if (REPORT_VIEW.sort != "FIFO")
                {

                     string sql1 = "SELECT * FROM [LoadSuervay] WHERE [Index] = " + checkindbill1 + " order by  [DATEONLY] DESC ";
                  //  string sql1 = "SELECT * FROM [LoadSuervay] WHERE [Index] = " + checkindbill1 + "";

                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");

                }
                else
                {

                    string sql1 = "SELECT * FROM [LoadSuervay] WHERE [Index] = " + checkindbill1 + " order by  [DATEONLY] ASC ";

                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }
                //string sql1 = "SELECT * FROM [LoadSuervay] WHERE [Index] = " + checkindbill1 + " ";

                //da = new OleDbDataAdapter(sql1, con);
                //da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {
                        phaseLoadSurvey objRpt = new phaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (Login_Page.boardname.ToUpper() == "BSES")
                    {
                        BSES_LoadSurvey objRpt = new BSES_LoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {

                        if (REPORT_VIEW.sort != "FIFO")
                        {
                            LoadSurvey objRpt = new LoadSurvey();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else
                        {
                           // AscLoadSurvey objRpt = new AscLoadSurvey();
                            LoadSurvey objRpt = new LoadSurvey();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }

                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }

            }
            else if (reporttype == "MAX/MIN Load Surevy Report")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM LoadSuervayMAXMIN WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {

                        maxldreport objRpt = new maxldreport();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        // crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        LoadSurvey objRpt = new LoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Load Surevy Derived Report")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {

                        Copy_of_phaseLoadSurvey objRpt = new Copy_of_phaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        // crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        Copy_of_phaseLoadSurvey objRpt = new Copy_of_phaseLoadSurvey();
                        //  LoadSurvey objRpt = new LoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Load Surevy Energy Report")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {

                        kwhphaseLoadSurvey objRpt = new kwhphaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        // crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire")
                    {
                        singlekwhphaseLoadSurvey objRpt = new singlekwhphaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Load Surevy VI Report")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {

                        VI_phaseLoadSurvey objRpt = new VI_phaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        // crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        Copy_of_VI_phaseLoadSurvey objRpt = new Copy_of_VI_phaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Power Failure")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (REPORT_VIEW.sort == "FIFO")
                    {
                        Power_Fail objRpt = new Power_Fail();
                       
                       
                        objRpt.SetDataSource(ds);

                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {

                        Power_Failwithoutduration objRpt = new Power_Failwithoutduration();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }

                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Non-Roll Over Event Profile")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }

                if (REPORT_VIEW.sort == "FIFO")
                {

                    string sql1 = "SELECT * FROM NonRollOver_tampnew WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] ASC";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }
                else
                {
                    string sql1 = "SELECT * FROM NonRollOver_tampnew WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] DESC";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }


                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (REPORT_VIEW.sort == "FIFO")
                    {

                        Single_Phase_NONROLLOVER_TAMPER_Profile objRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        Single_Phase_NONROLLOVER_TAMPER_Profile objRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                        // DescSingle_Phase_NONROLLOVER_TAMPER_Profile objRpt = new DescSingle_Phase_NONROLLOVER_TAMPER_Profile();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Current Event Profile")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                if (REPORT_VIEW.sort == "FIFO")
                {
                    string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] ASC";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }
                else
                {
                    // string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                    string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (mtrtype == "3phase")
                    {

                        Current_Phase_Tamp objRpt = new Current_Phase_Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        if (Login_Page.boardname.ToUpper() == "VIZAG" || MDIParent1.lls == "ALLPWR25")
                        {
                            if (REPORT_VIEW.sort == "FIFO")
                            {

                                singlephaseCurrent_Phase_TampwithdurationVizac objRpt = new singlephaseCurrent_Phase_TampwithdurationVizac();

                                // Tamp objRpt = new Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else
                            {
                                singlephaseCurrent_Phase_TampVizac objRpt = new singlephaseCurrent_Phase_TampVizac();
                                // Tamp objRpt = new Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                        }
                        else if (Login_Page.boardname.ToUpper() == "BSES")
                        {
                            if (REPORT_VIEW.sort == "FIFO")
                            {

                                
                                BSES_Current_Tamp objRpt = new BSES_Current_Tamp();
                                // Tamp objRpt = new Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else
                            {
                                BSES_Current_Tampwithduration objRpt = new BSES_Current_Tampwithduration();
                                // Tamp objRpt = new Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                        }
                        else
                        {
                            if (REPORT_VIEW.sort == "FIFO")
                            {
                                singlephaseCurrent_Phase_Tamp objRpt = new singlephaseCurrent_Phase_Tamp();
                                

                                // Tamp objRpt = new Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else
                            {
                                singlephaseCurrent_Phase_Tampwithduration objRpt = new singlephaseCurrent_Phase_Tampwithduration();
                                // Tamp objRpt = new Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                        }

                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Other Event Profile")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                if (REPORT_VIEW.sort == "FIFO")
                {
                    string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] ASC";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }
                else
                {
                    //string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                    string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }

                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (mtrtype == "3phase")
                    {

                        Phase_Tamp objRpt = new Phase_Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        if (Login_Page.boardname.ToUpper() == "VIZAG" || MDIParent1.lls == "ALLPWR25")
                        {

                            if (REPORT_VIEW.sort == "FIFO")
                            {

                                TampdurationVizac objRpt = new TampdurationVizac();

                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else
                            {

                                TampVizac objRpt = new TampVizac();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();

                            }
                        }

                        else if (Login_Page.boardname.ToUpper() == "BSES")
                        {

                            if (REPORT_VIEW.sort == "FIFO")
                            {

                                
                                BSES_OtherTamp objRpt = new BSES_OtherTamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else
                            {

                                BSES_OtherTampduration objRpt = new BSES_OtherTampduration();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();

                            }
                        }
                        else
                        {
                            if (REPORT_VIEW.sort == "FIFO")
                            {

                                Tamp objRpt = new Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else
                            {
                                Tampduration objRpt = new Tampduration();

                               
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();

                            }
                        }

                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Voltage Event Profile")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }

                if (REPORT_VIEW.sort == "FIFO")
                {
                    string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] ASC";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }
                else
                {
                    string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                    //string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                }

                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (Login_Page.boardname.ToUpper() == "VIZAG" || MDIParent1.lls == "ALLPWR25")
                    {

                        if (REPORT_VIEW.sort == "FIFO")
                        {
                            Single_Voltage_Phase_TampwithdurationVizac objRpt = new Single_Voltage_Phase_TampwithdurationVizac();

                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();

                        }
                        else
                        {


                            Single_Voltage_Phase_TampVizac objRpt = new Single_Voltage_Phase_TampVizac();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                    }
                    else if (Login_Page.boardname.ToUpper() == "BSES")
                    {
                        if (REPORT_VIEW.sort == "FIFO")
                        {
                            
                            BSES_Voltage_Tamp objRpt = new BSES_Voltage_Tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();

                        }
                        else
                        {


                            BSES_Voltage_Tampwithduration objRpt = new BSES_Voltage_Tampwithduration();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                    }
                    else
                    {


                        if (REPORT_VIEW.sort == "FIFO")
                        {
                            
                            Single_Voltage_Phase_Tamp objRpt = new Single_Voltage_Phase_Tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();

                        }
                        else
                        {
                            Single_Voltage_Phase_Tampwithduration objRpt = new Single_Voltage_Phase_Tampwithduration();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                    }

                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Billing Profile")
            {

                string sql = "SELECT * FROM TransStatus WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl2");

                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO consumer_report " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }


                string sql1 = "SELECT * FROM Billing_Profile2 WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");

                string mtamper = "";
                string kwhexport = "";
                string kvahexport = "";
                try
                {
                    string qu = "Select [PFY] from GeneralTbl where [Index] = " + checkindbill1 + "";

                    OleDbCommand cm = new OleDbCommand(qu, con);
                    string billprofile = (cm.ExecuteScalar().ToString());
                    Int32 bil = Convert.ToInt32(billprofile);
                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {
                        if (mtrtype == "3phase")
                        {
                            if (bil > 8)
                            {
                                crystalReportViewer1.Refresh();

                                Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else
                            {
                                crystalReportViewer1.Refresh();

                                Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                        }
                        if ((mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire") && mtamper == "" && kwhexport == "" && kvahexport == "")
                        {
                            Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else if ((mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire") && mtamper == "" && kwhexport != "" && kvahexport != "")
                        {

                            Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else if ((mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire") && mtamper != "" && kwhexport != "" && kvahexport != "")
                        {

                            Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;

                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else if ((mtrtype == "1phase" || mtrtype == "1-Ph, 2-Wire") && mtamper != "" && kwhexport == "" && kvahexport == "")
                        {
                            Billingwithtampercnt objRpt = new Billingwithtampercnt();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                    }
                    else
                    {
                        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        con.Close();
                    }
                }
                catch (Exception o)
                {
                    crystalReportViewer1.Refresh();
                    Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
                }
            }
            else if (reporttype == "Billing Profile Export")
            {

                string sql = "SELECT * FROM TransStatus WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl2");

                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO consumer_report " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }


                string sql1 = "SELECT * FROM Billing_Profile2_Export WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");

                string mtamper = "";
                string kwhexport = "";
                string kvahexport = "";
                try
                {

                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {


                        crystalReportViewer1.Refresh();

                        Billing_Export objRpt = new Billing_Export();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();




                    }
                    else
                    {
                        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        con.Close();
                    }
                }
                catch (Exception o)
                {
                    crystalReportViewer1.Refresh();
                    Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
                }
            }
            else if (reporttype == "Self Diagnostic")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }

                string sql1 = "SELECT * FROM TransStatus_up WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    // LoadSurvey objRpt = new LoadSurvey();
                    if (Login_Page.boardname.ToUpper() == "BSES")
                    {
                        BSES_Status objRpt = new BSES_Status();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        Status1 objRpt = new Status1();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Control Event Profile")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Event_tamper_up WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    // event_tamper objRpt = new event_tamper();
                    Eventtamp objRpt = new Eventtamp();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Transaction Event")
            {


                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM transction_tampernew WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    // transaction_event objRpt = new transaction_event();
                    Copy_of_Eventtamp objRpt = new Copy_of_Eventtamp();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Active TOD")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "todtimming");
                if (ds.Tables["todtimming"].Rows.Count >= 1)
                {
                    TOD_timming objRpt = new TOD_timming();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Active Week")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Active_Week_Up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "todtimming");
                if (ds.Tables["todtimming"].Rows.Count >= 1)
                {
                    ActiveTODWeek objRpt = new ActiveTODWeek();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Active Season")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Active_Season_Up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "todtimming");
                if (ds.Tables["todtimming"].Rows.Count >= 1)
                {
                    ActiveTODSeason objRpt = new ActiveTODSeason();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Passive TOD")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM passive_TODzones_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "todtimming");
                if (ds.Tables["todtimming"].Rows.Count >= 1)
                {
                    Copy_of_TOD_timming objRpt = new Copy_of_TOD_timming();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Passive Week")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM passive_Week_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "todtimming");
                if (ds.Tables["todtimming"].Rows.Count >= 1)
                {
                    PassiveTODWeek objRpt = new PassiveTODWeek();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Passive Season")
            {

                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM passive_Season_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "todtimming");
                if (ds.Tables["todtimming"].Rows.Count >= 1)
                {
                    PassiveTODSeason objRpt = new PassiveTODSeason();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Configuration")
            {
                //Password nw = new Password();
                //nw.ShowDialog();
                //if (Password.pass == "AEWCONFIG")
                //{

                try
                {
                    string sql2 = "SELECT * FROM GeneralTbl WHERE [Index] = ? AND MeterSerialNo = ?";
                    da = new OleDbDataAdapter(sql2, con);
                    da.SelectCommand.Parameters.AddWithValue("?", checkindbill1);
                    da.SelectCommand.Parameters.AddWithValue("?", mtr);

                    ds = new DataSet();
                    da.Fill(ds, "GeneralTbl");

                    if (ds.Tables["GeneralTbl"].Rows.Count >= 1)
                    {
                        // close/dispose any previously loaded report so it can't hold onto old data
                        if (crystalReportViewer1.ReportSource != null)
                        {
                            ((ReportDocument)crystalReportViewer1.ReportSource).Close();
                        }

                        Configuration objRpt = new Configuration();
                        objRpt.RecordSelectionFormula = "";   // clear any leftover design-time filter
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);

                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                       // MessageBox.Show(ds.Tables["Configuration"].Rows[0]["MeterSerialNo"].ToString());
                    }
                    else
                    {
                        MessageBox.Show("DATA NOT AVAILABLE IN REPORT");
                    }
                }
                finally
                {
                    con.Close();
                }
            }

            

        }


        private void Viewer_Load(object sender, EventArgs e)
        {
            if (reportprivew == "show")
            {
                show();
            }
            else if (reportprivew == "print")
            {
                // printdata();
                printt();
            }

        }

        private void crystalReportViewer1_Load(object sender, EventArgs e)
        {

        }
    }
}

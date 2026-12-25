using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO.Ports;
using System.Data.OleDb;

namespace dlsm
{
    public partial class Compare : Form
    {
        public Compare(string [] metrs,string reports)
        {
            int ln = metrs.Length;
            Array.Resize(ref meters, metrs.Length);
            Array.Copy(metrs, meters, metrs.Length);
            reporttype = reports;
           // tampertype = tampersr;
            InitializeComponent();
        }
        string reporttype = "";
        string tampertype = "";
        string[] meters;
        string mtrrtc = "", mtrrtc1 = "", cmmtr = "";
        string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=aewsiddhant";
        // string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        OleDbConnection con;
        OleDbCommand cmd;
        string mtrsrl = "";
        public void show()
        {
            con = new OleDbConnection(ConnectionString);
            mtrsrl = meters[0].ToString();
            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";
            string mtrtype = "";
            OleDbDataReader dr1;
            if (reporttype == "Name Plate Details")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];
                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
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


                    if (ds.Tables["Cmri"].Rows.Count >= 1 && ds.Tables["Cmri"].Rows[0][0].ToString() == "DIRECT-METER")
                    {

                       // DirectNamePlatedetails objRpt = new DirectNamePlatedetails();
                        DirectnameplateNew objRpt = new DirectnameplateNew();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        int wt = crystalReportViewer1.ToolPanelWidth;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        nameplateNew objRpt = new nameplateNew();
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



            else if (reporttype == "Daily Load Profile" || reporttype == "Daily Load Profile(Consumption)" || reporttype == "Daily Load Derived Report")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }
                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");

                string sql11 = "SELECT * FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + "   order by LS_Index asc";
                da = new OleDbDataAdapter(sql11, con);
                da.Fill(ds, "dyl_rtc");


                string sqll1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sqll1, con);
                da.Fill(ds, "Billingda");

                if (ds.Tables["Billingda"].Rows.Count >= 1)
                {
                    //earth != "" && Reverse != "" && Neutral_Loss != "" &&
                    if (reporttype == "Daily Load Profile(Consumption)")
                    {
                        Dayload_Ukpcl objRpt = new Dayload_Ukpcl();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                    }

                    else if (reporttype == "Daily Load Profile")
                    {
                        // Dayload objRpt = new Dayload();
                        TamilNaduDayload objRpt = new TamilNaduDayload();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (reporttype == "Daily Load Derived Report")
                    {
                        DerivedDayload_Ukpcl objRpt = new DerivedDayload_Ukpcl();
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
                }
            }


            else if (reporttype == "Block Load Profile" || reporttype == "Block Load Profile(Demand)" || reporttype == "Load Surevy Energy Report" || reporttype == "Load Surevy VI Report")
            {
                DataSet ds = new DataSet();


                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }
                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());


                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");

                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");

                if (ds.Tables["Billing1"].Rows.Count >= 1 && reporttype == "Block Load Profile" || reporttype == "Load Surevy Derived Report" || reporttype == "Load Surevy Energy Report" || reporttype == "Load Surevy VI Report")
                {
                    if (mtrtype == "3phase")
                    {
                        phaseLoadSurvey objRpt = new phaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                    }
                    else
                    {
                        if (reporttype == "Block Load Profile")   //ADDED BY DEEPAK
                        {
                            LoadSurvey objRpt = new LoadSurvey();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                        }
                        else if (reporttype == "Load Surevy Energy Report") // ADDED BY DEEPAK
                        {
                            LoadSurveyEnergy objRpt = new LoadSurveyEnergy();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                        }
                        else if (reporttype == "Load Surevy VI Report") // ADDED BY DEEPAK
                        {
                            LoadSurveyVIReport objRpt = new LoadSurveyVIReport();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                        }

                 else if (reporttype == "Load Surevy Derived Report")
                {
                    LoadSurvey_ip objRpt = new LoadSurvey_ip();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                }
                    }
                }
               else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");

                }
            }
         


            else if (reporttype == "Day Load Graph")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];
                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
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


                    if (ds.Tables["Cmri"].Rows.Count >= 1 && ds.Tables["Cmri"].Rows[0][0].ToString() == "DIRECT-METER")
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
            else if (reporttype == "Instantaneous Profile")//Instantaneous Profile
            {
                DataSet ds = new DataSet();
                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {
                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);
                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }


                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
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
                    if (mtrtype == "3phase")
                    {
                      //  phaseINST objRpt = new phaseINST();
                        //INST_For_All objRpt = new INST_For_All();
                        Instdata_for_all objRpt = new Instdata_for_all();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (kwhexport == "" && kvahexport == "")
                    {
                       // INST objRpt = new INST();
                       // INST_For_All objRpt = new INST_For_All();
                        Instdata_for_all objRpt = new Instdata_for_all();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (kwhexport != "" && kvahexport != "")
                    {
                       // INST_SM objRpt = new INST_SM();
                       // INST_For_All objRpt = new INST_For_All();
                        Instdata_for_all objRpt = new Instdata_for_all();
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
            else if (reporttype == "Daily Load Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                     // Dayload objRpt = new Dayload();
                    //Copy_of_Dayload objRpt = new Copy_of_Dayload();
                    TamilNaduDayload objRpt = new TamilNaduDayload();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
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
            else if (reporttype == "Block Load Profile")
            {
                string typereport = "";

                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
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
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {

                        //Copy_of_phaseLoadSurvey objRpt = new Copy_of_phaseLoadSurvey();
                        //objRpt.SetDataSource(ds);
                        //objRpt.SetDatabaseLogon(login, passWd);
                        //crystalReportViewer1.ReportSource = objRpt;
                        //// crystalReportViewer1.Zoom(75);
                        //crystalReportViewer1.Refresh();
                        //con.Close();
                    }
                    else
                    {
                       // LoadSurvey objRpt = new LoadSurvey();
                        LoadSurvey_ip objRpt = new LoadSurvey_ip();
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
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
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
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "NONROLLOVER TAMPER Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }




                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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

                string sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (mtrtype == "3phase")
                    {

                        NONROLLOVER_TAMPER_Profile objRpt = new NONROLLOVER_TAMPER_Profile();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        Single_Phase_NONROLLOVER_TAMPER_Profile objRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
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
            else if (reporttype == "Current Tamper Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }


                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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

                string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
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
                        //  string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        // da = new OleDbDataAdapter(sql15, con);
                        // da.Fill(ds, "Billing15");
                        singlephaseCurrent_Phase_Tamp objRpt = new singlephaseCurrent_Phase_Tamp();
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
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Other Tamper Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }




                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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

                string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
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
                        //string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //da = new OleDbDataAdapter(sql15, con);
                        //da.Fill(ds, "Billing15");

                        Tamp objRpt = new Tamp();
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
            else if (reporttype == "Voltage Tamper Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }




                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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

                string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (mtrtype == "3phase")
                    {

                        Voltage_Phase_Tamp objRpt = new Voltage_Phase_Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;

                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        //string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //da = new OleDbDataAdapter(sql15, con);
                        //da.Fill(ds, "Billing15");

                        Single_Voltage_Phase_Tamp objRpt = new Single_Voltage_Phase_Tamp();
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
            else if (reporttype == "Billing Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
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
                        if (mtrtype == "3phase")
                        {
                            if (bil > 8)
                            {
                                crystalReportViewer1.Refresh();
                                Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                               // CrystalReport2 objRpt = new CrystalReport2();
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
                               // Copy_of_CrystalReport2 objRpt = new Copy_of_CrystalReport2();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;

                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                        }
                        if (mtrtype == "1phase" && mtamper == "" && kwhexport == "" && kvahexport == "")
                        {
                          //  Copy_of_CrystalReport2 objRpt = new Copy_of_CrystalReport2();
                            Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                            // Billing objRpt = new Billing();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else if (mtrtype == "1phase" && mtamper == "" && kwhexport != "" && kvahexport != "")
                        {

                           // Billing_SM objRpt = new Billing_SM();
                            Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else if (mtrtype == "1phase" && mtamper != "" && kwhexport != "" && kvahexport != "")
                        {

                          //  Billingwithtampercnt objRpt = new Billingwithtampercnt();
                            Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else if (mtrtype == "1phase" && mtamper != "" && kwhexport == "" && kvahexport == "")
                        {
                           // Billingwithtampercnt objRpt = new Billingwithtampercnt();
                            Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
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

                //    CrystalReport2 objRpt = new CrystalReport2();
                    Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;

                    crystalReportViewer1.Refresh();
                    con.Close();
                }
            }
            else if (reporttype == "Transaction Event")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)                                                                                                                                                                                                                                     
                {
                    transaction_event objRpt = new transaction_event();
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

            else if (reporttype == "TOD_Tarrif")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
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
        }
        public void show2()
        {
            con = new OleDbConnection(ConnectionString);
            mtrsrl = meters[1].ToString();
            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";
            string mtrtype = "";
            OleDbDataReader dr1;
            if (reporttype == "Name Plate Details")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];
                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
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


                    if (ds.Tables["Cmri"].Rows.Count >= 1 && ds.Tables["Cmri"].Rows[0][0].ToString() == "DIRECT-METER")
                    {

                      //  DirectNamePlatedetails objRpt = new DirectNamePlatedetails();
                        NamePlatedetails objRpt = new NamePlatedetails();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;
                        int wt = crystalReportViewer2.ToolPanelWidth;
                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                    else
                    {
                        NamePlatedetails objRpt = new NamePlatedetails();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;
                        int wt = crystalReportViewer2.ToolPanelWidth;
                        crystalReportViewer2.Refresh();
                        con.Close();
                    }

                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Day Load Graph")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];
                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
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


                    if (ds.Tables["Cmri"].Rows.Count >= 1 && ds.Tables["Cmri"].Rows[0][0].ToString() == "DIRECT-METER")
                    {

                        //dayloadgraphreport objRpt = new dayloadgraphreport();
                        //objRpt.SetDataSource(ds);
                        //objRpt.SetDatabaseLogon(login, passWd);
                        //crystalReportViewer2.ReportSource = objRpt;
                        //int wt = crystalReportViewer2.ToolPanelWidth;
                        //crystalReportViewer2.Refresh();
                        //con.Close();
                    }
                    else
                    {
                        NamePlatedetails objRpt = new NamePlatedetails();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;
                        int wt = crystalReportViewer2.ToolPanelWidth;
                        crystalReportViewer2.Refresh();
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
                DataSet ds = new DataSet();
                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {
                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);
                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }


                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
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
                    if (mtrtype == "3phase")
                    {
                        phaseINST objRpt = new phaseINST();

                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "1phase" && kwhexport == "" && kvahexport == "")
                    {
                       // INST objRpt = new INST();
                        Instdata_for_all objRpt = new Instdata_for_all();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;
                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                    else if (kwhexport != "" && kvahexport != "")
                    {
                        INST_SM objRpt = new INST_SM();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Daily Load Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    Dayload objRpt = new Dayload();

                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer2.ReportSource = objRpt;

                    crystalReportViewer2.Refresh();
                    con.Close();
                }
                else
                {

                    //Copy_of_Dayload objRpt = new Copy_of_Dayload();

                    //objRpt.SetDataSource(ds);
                    //objRpt.SetDatabaseLogon(login, passWd);
                    //crystalReportViewer2.ReportSource = objRpt;

                    //crystalReportViewer2.Refresh();
                    //con.Close();


                }
            }
            else if (reporttype == "Block Load Profile")
            {
                string typereport = "";

                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {
                        phaseLoadSurvey objRpt = new phaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                    else
                    {
                        LoadSurvey objRpt = new LoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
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
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {

                        //Copy_of_phaseLoadSurvey objRpt = new Copy_of_phaseLoadSurvey();
                        //objRpt.SetDataSource(ds);
                        //objRpt.SetDatabaseLogon(login, passWd);
                        //crystalReportViewer2.ReportSource = objRpt;
                      
                        //crystalReportViewer2.Refresh();
                        //con.Close();
                    }
                    else
                    {
                        LoadSurvey objRpt = new LoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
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
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    Power_Fail objRpt = new Power_Fail();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer2.ReportSource = objRpt;

                    crystalReportViewer2.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "NONROLLOVER TAMPER Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }




                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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

                string sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (mtrtype == "3phase")
                    {

                        NONROLLOVER_TAMPER_Profile objRpt = new NONROLLOVER_TAMPER_Profile();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                    else
                    {

                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Current Tamper Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }




                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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

                string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (mtrtype == "3phase")
                    {

                        Current_Phase_Tamp objRpt = new Current_Phase_Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                    else
                    {
                        //  string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        // da = new OleDbDataAdapter(sql15, con);
                        // da.Fill(ds, "Billing15");
                        singlephaseCurrent_Phase_Tamp objRpt = new singlephaseCurrent_Phase_Tamp();
                        // Tamp objRpt = new Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Other Tamper Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }




                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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

                string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (mtrtype == "3phase")
                    {

                        Phase_Tamp objRpt = new Phase_Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                    else
                    {
                        //string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //da = new OleDbDataAdapter(sql15, con);
                        //da.Fill(ds, "Billing15");

                        Tamp objRpt = new Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (reporttype == "Voltage Tamper Profile")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }




                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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

                string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {

                    if (mtrtype == "3phase")
                    {

                        Voltage_Phase_Tamp objRpt = new Voltage_Phase_Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
                    }
                    else
                    {
                        //string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //da = new OleDbDataAdapter(sql15, con);
                        //da.Fill(ds, "Billing15");

                        Single_Voltage_Phase_Tamp objRpt = new Single_Voltage_Phase_Tamp();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer2.ReportSource = objRpt;

                        crystalReportViewer2.Refresh();
                        con.Close();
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
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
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
                        if (mtrtype == "3phase")
                        {
                            if (bil > 8)
                            {
                                crystalReportViewer2.Refresh();
                                Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                               
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer2.ReportSource = objRpt;

                                crystalReportViewer2.Refresh();
                                con.Close();
                            }
                            else
                            {
                                crystalReportViewer2.Refresh();

                                Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer2.ReportSource = objRpt;

                                crystalReportViewer2.Refresh();
                                con.Close();
                            }
                        }
                        if (mtrtype == "1phase" && mtamper == "" && kwhexport == "" && kvahexport == "")
                        {
                            Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                            // Billing objRpt = new Billing();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer2.ReportSource = objRpt;
                            crystalReportViewer2.Refresh();
                            con.Close();
                        }
                        else if (mtrtype == "1phase" && mtamper == "" && kwhexport != "" && kvahexport != "")
                        {

                            Billing_SM objRpt = new Billing_SM();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer2.ReportSource = objRpt;
                            crystalReportViewer2.Refresh();
                            con.Close();
                        }
                        else if (mtrtype == "1phase" && mtamper != "" && kwhexport != "" && kvahexport != "")
                        {

                            Billingwithtampercnt objRpt = new Billingwithtampercnt();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer2.ReportSource = objRpt;
                            crystalReportViewer2.Refresh();
                            con.Close();
                        }
                        else if (mtrtype == "1phase" && mtamper != "" && kwhexport == "" && kvahexport == "")
                        {
                            Billingwithtampercnt objRpt = new Billingwithtampercnt();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer2.ReportSource = objRpt;
                            crystalReportViewer2.Refresh();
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
                    crystalReportViewer2.Refresh();

                    //CrystalReport2 objRpt = new CrystalReport2();
                    //objRpt.SetDataSource(ds);
                    //objRpt.SetDatabaseLogon(login, passWd);
                    //crystalReportViewer2.ReportSource = objRpt;

                    //crystalReportViewer2.Refresh();
                    //con.Close();
                }
            }
            else if (reporttype == "Transaction Event")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    transaction_event objRpt = new transaction_event();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer2.ReportSource = objRpt;
                    crystalReportViewer2.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }

            else if (reporttype == "TOD_Tarrif")
            {
                DataSet ds = new DataSet();

                string g = mtrsrl.ToString();
                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Meter RTC] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());

                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtype.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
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
                string sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    TOD_timming objRpt = new TOD_timming();


                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer2.ReportSource = objRpt;
                    crystalReportViewer2.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
        }
        private void Compare_Load(object sender, EventArgs e)
        {
            if (meters.Length == 2)
            {
                for (int ii = 0; ii < meters.Length;ii++ )
                {
                    if (ii == 0)
                    {
                        show();
                    }
                    else if(ii==1)
                    {
                        show2();
                    }

                }
               

            }


        }
       
    }
}

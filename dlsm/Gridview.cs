using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.IO.Ports;
using System.IO;
using System.Configuration;

namespace dlsm
{
    public partial class Gridview : Form
    {
        public Gridview(string serialno,string reports)
        {
            mtrsrl = serialno;
            reporttype = reports;
           
            InitializeComponent();
        }
       // string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=aewsiddhant";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        // string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        OleDbConnection con;
        OleDbCommand cmd;
        string mtrsrl = "";
        string reporttype = "";
        string[] gridvie = new string[0];
        private void Gridview_Load(object sender, EventArgs e)
        {
            if(reporttype=="Dayload")
            {
            
            con = new OleDbConnection(ConnectionString);
            string mtr = "";
            string gg = "";
            string mtrtype = "";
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

            string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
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
                OleDbDataReader dr1 = cmd1.ExecuteReader();
            }
            string sql1 = "SELECT [Real Time Clock (Date and Time)],[Cumulative Energy kWh(I)],[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(I)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(I)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(I)],[Cumulative Energy KVARH LEAD(E)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + " ORDER BY Timesec DESC";
         //   string sql1 = "SELECT [Real Time Clock (Date and Time)],[Cumulative Energy kWh],[Cumulative Energy kVAh],[CUMM ENERGY KVARH LAG],[CUMM ENERGY KVARH LEAD] FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + " ORDER BY Timesec DESC";
            DataTable dt = new DataTable();
            da = new OleDbDataAdapter(sql1, con);
            da.Fill(dt);
          
            if (dt.Rows.Count >= 1)
            {
                dataGridView1.DataSource = dt;
            }
            else
            {


                MessageBox.Show("No Records Present");

            }
        }
            else
            {
                con = new OleDbConnection(ConnectionString);
            string mtr = "";
            string gg = "";
            string mtrtype = "";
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

            string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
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
                OleDbDataReader dr1 = cmd1.ExecuteReader();
            }

          //  OleDbDataAdapter showSession = new OleDbDataAdapter("select  (RTC),(BlockKwhI),(BlockKwhE),(BlockKvahI),(BlockKvahE),(AverageVoltage),(AverageCurrent),(AverageNeutralCurrent) from LoadSuervay WHERE Index = " + checkindbill1 + " ORDER BY LS_Index ASC", con);
            OleDbDataAdapter showSession = new OleDbDataAdapter("select  (RTC),(BlockKwh),(BlockKvah),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlag),(BlockenergyKvarhlead) from LoadSuervay WHERE Index = " + checkindbill1 + "", con);
            showSession = new OleDbDataAdapter("select  (RTC),(BlockKwhI),(BlockKwhE),(BlockKvahI),(BlockKvahE),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlagI),(BlockenergyKvarhleadI),(BlockenergyKvarhleadE),(BlockenergyKvarhlagE),(kWI),(kWE),(KvaI),(KvaE) from LoadSuervay WHERE [Index] = " + checkindbill1 + "", con);
            
                DataTable dt = new DataTable();
           // da = new OleDbDataAdapter(sql1, con);
            showSession.Fill(dt);
          
            if (dt.Rows.Count >= 1)
            {
                dataGridView1.DataSource = dt;
            }
            else
            {
                MessageBox.Show("No Records Present");

            }
            }
        }
    }
}

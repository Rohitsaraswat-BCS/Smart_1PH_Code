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

namespace dlsm
{
    public partial class REPORT_VIEW1 : Form
    {
        public REPORT_VIEW1(string Brdd)
        {
          Boarrdd =  Brdd;
            InitializeComponent();
        }
        protected internal static string mtrnoss;
        string Boarrdd;
        string mtrrtc = "", mtrrtc1 = "", cmmtr = "";
        string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\TANGEDCO_V1.0.1\\base.mdb;Jet OLEDB:Database Password=aewsiddhant";
        // string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        OleDbConnection con;
        OleDbCommand cmd;
        public void easre()
        {
            con = new OleDbConnection(ConnectionString);
            con.Open();
            string dbQuery = "DELETE * FROM NamePlate_Details";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM passive_TODzones_Up";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();

            dbQuery = "DELETE * FROM NonRollOver_tamp";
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

            dbQuery = "DELETE * FROM TODzones_Up";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM CMRIID";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Instantaneousprofile";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM LoadSuervay";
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
            dbQuery = "DELETE * FROM Temper_statusSort";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Billing_Profile";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Day_Load_Profile";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM TODzones";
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
            dbQuery = "DELETE * FROM consumer_report";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Power_Tmp_Log";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Power_Tmp_Log_Timespan";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Up_Power_Tmp_Log";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Temper_statusSort";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Temper_statusSort_Timespan";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Voltage_tamp";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();
            dbQuery = "DELETE * FROM Voltage_Temper_statusSort";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();

            dbQuery = "DELETE * FROM Voltage_Temper_statusSort_Timespan";
            cmd = new OleDbCommand(dbQuery, con);
            cmd.ExecuteNonQuery();

            MessageBox.Show("Erasing Data Successfull...");
            cmd = new OleDbCommand(dbQuery, con);
            con.Close();
            MessageBox.Show("Erasing Data Successfull.......");
            con.Close();
        }
        decimal[] arr_kwh = new decimal[0];
        decimal[] arr_kwh_ex = new decimal[0];
        decimal[] arr_kvah = new decimal[0];
        decimal[] arr_kvah_ex = new decimal[0];
        private void REPORT_VIEW_Load(object sender, EventArgs e)
        {
           con = new OleDbConnection(ConnectionString);
           con.Open();
           string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
           DataTable dt = new DataTable();
           OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
           da.Fill(dt);
           TreeNode tNode;

           for (int y = 0; y < dt.Rows.Count; y++)
           {
               if (dt.Rows[y][0].ToString() != "" && dt.Rows[y][1].ToString() != "")
               {
                   string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();

                   treeView1.Nodes[0].Nodes.Add(mtrno);
               }
           }
           con.Close();
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
           
        }

        private void crystalReportViewer1_Load(object sender, EventArgs e)
        {

        }

           string[] trww2 = new string[0];
           TreeNode tNode;
           TreeNode newNode1;
           TreeNode newNode2;
           TreeNode newNode3;
         
           TreeNode newNode4;
           TreeNode LoadProfile;
           TreeNode TamperProfiles;
         TreeNode Dailyloadprofile = new TreeNode();
           string a = "";
           bool tamperss = false;
           string[] Tampers = new string[0];
           string mtrnos;
           bool tamperscheck = false;
           private void treeView1_NodeMouseDoubleClick(object sender, TreeNodeMouseClickEventArgs e)
           {
               treeView2.Nodes[0].Nodes.Clear();
               treeView3.Nodes[0].Nodes.Clear();
               progressBar1.Visible = false;

               if (treeView1.SelectedNode != null)
               {
                   string g = (treeView1.SelectedNode.Text.ToString());
                   mtrnoss = g;
                   con.Close();
                   string login = "";
                   string mtr = "";
                   string gg = "";
                   string passWd = "";
                   DataSet ds = new DataSet();

                   if (g.ToString() != "" && g.ToString() != "All Meter")
                   {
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
                           if (hh.Length > 2)
                           {
                               if (hh[2] == "")
                               {
                                   gg = hh[1] + "  " + hh[3];
                               }
                               else
                               {
                                   gg = hh[1] + " " + hh[2];
                               }
                           }
                           else
                           {
                               if (hh[1] == "")
                               {

                               }
                           }
                       }
                       //  treeView2.Nodes[0].Nodes.Clear();
                       if (treeView2.Nodes.Count == 0)
                       {
                           TreeNode newNode = new TreeNode("...Reports");
                           treeView2.Nodes.Add(newNode);
                       }
                       if (treeView3.Nodes.Count == 0)
                       {
                           TreeNode newNode = new TreeNode("...Charts");
                           treeView3.Nodes.Add(newNode);
                       }
                       mtrnos = g;
                       con.Open();

                       string select_table = "SELECT Location FROM consumer_report where [MeterserialNo] ='" + mtr + "'";
                       OleDbCommand cmd = new OleDbCommand(select_table, con);
                       string ConsumerLocation = (String)cmd.ExecuteScalar();
                       string repeat = (String)cmd.ExecuteScalar();
                       if (ConsumerLocation == null)

                      ConsumerLocation = "NA";
                       string select_table1 = "SELECT ConsumerID FROM consumer_report where [MeterserialNo] = '" + mtr + "'";

                       cmd = new OleDbCommand(select_table1, con);
                       string ConsumerId = (String)cmd.ExecuteScalar();
                       if (ConsumerId == null)

                       ConsumerId = "NA";
                       select_table1 = "SELECT ConsumerName FROM consumer_report where [MeterserialNo]='" + mtr + "'";

                       cmd = new OleDbCommand(select_table1, con);
                       string Consumername = (String)cmd.ExecuteScalar();
                       if (Consumername == null)
                           Consumername = "NA";

                       if (repeat == null)
                       {
                           string select_table11 = "SELECT Location FROM UploadTxtfile where [MeterserialNo] ='" + mtr + "'";
                           cmd = new OleDbCommand(select_table11, con);
                           string ConsumerLocation1 = (String)cmd.ExecuteScalar();
                           string repeat1 = (String)cmd.ExecuteScalar();
                           if (repeat1 == null || repeat1 == "NA")
                           {
                               string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + mtr + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
                               cmd = new OleDbCommand(IValue, con);
                               cmd.ExecuteReader();
                               IValue = "INSERT INTO consumer_report  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + mtr + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
                               cmd = new OleDbCommand(IValue, con);
                               cmd.ExecuteReader();
                           }

                           else
                           {
                               string IValue = "UPDATE UploadTxtfile SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "') ,[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo]='" + mtr + "'";

                               cmd = new OleDbCommand(IValue, con);
                               cmd.ExecuteReader();
                               IValue = "UPDATE consumer_report SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "') ,[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo] ='" + mtr + "'";

                               cmd = new OleDbCommand(IValue, con);
                               cmd.ExecuteReader();
                           }

                       }
                       else
                       {


                           string IValue = "UPDATE UploadTxtfile SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "'),[ConsumerName] =('" + Consumername + "')   WHERE [MeterserialNo] ='" + mtr + "'";

                           cmd = new OleDbCommand(IValue, con);
                           cmd.ExecuteReader();
                           IValue = "UPDATE consumer_report SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "'),[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo] ='" + mtr + "'";

                           cmd = new OleDbCommand(IValue, con);
                           cmd.ExecuteReader();


                       }
                       bool programch = false;
                       string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                       OleDbCommand cmd1 = new OleDbCommand(query, con);
                       string checkindbill1 = (cmd1.ExecuteScalar().ToString());

                       string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                       OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                       da.Fill(ds, "GeneralTbl");
                       sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql, con);
                       da.Fill(ds, "Cmri");

                       string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing1");
                       if (ds.Tables["GeneralTbl"].Rows.Count >= 1 && ds.Tables[0].Rows[0][0].ToString() != "")
                       {
                           if (ds.Tables["Cmri"].Rows.Count >= 1 && ds.Tables["Cmri"].Rows[0][0].ToString() == "DIRECT-METER")
                           {
                               treeView2.Nodes[0].Nodes.Add("Name Plate Details");
                           }
                           else
                           {
                               treeView2.Nodes[0].Nodes.Add("Name Plate Details");
                           }
                       }
                       string minvolt;
                       sql1 = "SELECT MinVolatge FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing1");

                       if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables["Billing1"].Rows[0][1].ToString() != "")
                       {


                           tNode = treeView2.Nodes[0].Nodes.Add("Instantaneous Profile");
                           if (ds.Tables["GeneralTbl"].Rows[0][7].ToString() == "3P-4W Whole Current Meter")
                           {

                               treeView3.Nodes[0].Nodes.Add("Phaser Diagram");

                           }

                       }

                       string dbQy1 = "DELETE * FROM Install";
                       cmd = new OleDbCommand(dbQy1, con);
                       cmd.ExecuteNonQuery();
                       string IndexV1 = "Select Max(Temp_Index) from Install";

                       OleDbDataAdapter daa11 = new OleDbDataAdapter(IndexV1, con);
                       DataTable d11 = new DataTable();
                       daa11.Fill(d11);
                       Int32 Bi1 = 0;
                       if (d11.Rows[0][0].ToString() != "")
                       {
                           int[] localIndexArray = new int[d11.Rows.Count];
                           for (int b = 0; b < d11.Rows.Count; b++)
                               localIndexArray[b] = Convert.ToInt32(d11.Rows[b][0]);

                           Bi1 = 1;
                           if (localIndexArray.Length > 0)
                           {
                               Array.Sort(localIndexArray);
                               Bi1 = localIndexArray[localIndexArray.Length - 1] + 1;
                           }
                       }
                       else
                       {
                           Bi1 = 1;
                       }

                       int u = 0;
                       string hissss = "Bill";
                       int Rnum = 0;

                       for (int Cnum = 0; Cnum < ds.Tables["Billing1"].Columns.Count; Cnum++)
                       {
                           string name = ds.Tables["Billing1"].Columns[Cnum].ColumnName.ToString();


                           if (name != "Index" && name != "Timesec")
                           {
                               if (name != "" && ds.Tables["Billing1"].Rows[Rnum][Cnum].ToString() != "")
                               {
                                   string IndexValue = "INSERT INTO Install ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                   cmd = new OleDbCommand(IndexValue, con);
                                   cmd.ExecuteScalar();
                                   IndexValue = "UPDATE  Install SET [Parameter]=('" + name + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";
                                   cmd = new OleDbCommand(IndexValue, con);
                                   cmd.ExecuteScalar();
                                   ObisCode(name);
                                   IndexValue = "UPDATE  Install SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";
                                   cmd = new OleDbCommand(IndexValue, con);
                                   cmd.ExecuteScalar();
                                   IndexValue = "UPDATE  Install SET [Current Bill]=('" + ds.Tables["Billing1"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";
                                   cmd = new OleDbCommand(IndexValue, con);
                                   cmd.ExecuteScalar();


                               }

                           }
                           Bi1++;
                       }

                       Bi1 = 1;
                       u++;



                       ds = new DataSet();
                       string[] arry = new string[13] { "Present", "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12" };

                       sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing12");
                       if (ds.Tables["Billing12"].Rows.Count >= 1)
                       {
                           string hf = "Select Min(Temp_Index) FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                           OleDbCommand cmd113 = new OleDbCommand(hf, con);
                           Int32 bill12 = Int32.Parse((cmd113.ExecuteScalar().ToString()));

                           int Cnum;
                           string dbQuery1 = "DELETE * FROM Billing_Profile_up";
                           cmd = new OleDbCommand(dbQuery1, con);
                           cmd.ExecuteNonQuery();
                           string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile_up";

                           OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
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


                           for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                           {
                               string IndexValue = "INSERT INTO Billing_Profile_up ([Temp_Index],[Index],[History]) VALUES(" + bill12 + "," + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ",'" + arry[Rnum].ToString() + "')";
                               cmd = new OleDbCommand(IndexValue, con);
                               cmd.ExecuteScalar();

                               for (Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                               {
                                   string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                                   if (name != "History" && name != "Timesec")
                                   {
                                       IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();

                                   }
                               }

                               bill12++;
                           }



                           dbQuery1 = "DELETE * FROM Billing_Profile2";
                           cmd = new OleDbCommand(dbQuery1, con);
                           cmd.ExecuteNonQuery();
                           IndexValue1 = "Select Max(Temp_Index) from Billing_Profile2";

                           tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
                           tempdtt11 = new DataTable();
                           tempdaa11.Fill(tempdtt11);
                           BillIndex1 = 0;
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

                           u = 0;
                           hissss = "Bill";
                           string query1y = "UPDATE GeneralTbl SET [ResetCount]=('" + ds.Tables["Billing12"].Rows.Count.ToString() + "') WHERE [Index]=(" + Indx + ")";
                           cmd = new OleDbCommand(query1y, con);
                           cmd.ExecuteScalar();
                           for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                           {


                               for (Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                               {
                                   string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                                   if (name != "History" && Rnum == 0 && name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "" && name != "Timesec")
                                   {
                                       string IndexValue = "INSERT INTO Billing_Profile2 ([Temp_Index],[Index]) VALUES(" + BillIndex1 + "," + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();
                                       hissss = "Current Bill";
                                   }

                                   if (name != "History" && name != "Timesec")
                                   {
                                       if (name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "")
                                       {
                                           string IndexValue = "UPDATE  Billing_Profile2 SET [Parameter]=('" + name + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           ObisCode(name);
                                           IndexValue = "UPDATE  Billing_Profile2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           IndexValue = "UPDATE  Billing_Profile2 SET [" + hissss + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           if (hissss == "Bill1" && name == "Billing Date")
                                           {
                                               string que = "UPDATE GeneralTbl SET [Lastresettime]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";
                                               cmd = new OleDbCommand(que, con);
                                               cmd.ExecuteScalar();
                                           }

                                       }

                                   }
                                   BillIndex1++;
                               }


                               BillIndex1 = 1;
                               u++;
                               hissss = "Bill" + u;

                           }

                       }
                       if (ds.Tables["Billing12"].Rows.Count==1)
                       {
                           string vl = "--";
                           string que = "UPDATE GeneralTbl SET [Lastresettime]=('" + vl + "') WHERE [Index]=(" + Indx + ")";
                           cmd = new OleDbCommand(que, con);
                           cmd.ExecuteScalar();
                       }

                       sql1 = "SELECT * FROM MDBilling_Profile WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "MDBilling");
                       if (ds.Tables["MDBilling"].Rows.Count >= 1)
                       {
                           tNode = treeView2.Nodes[0].Nodes.Add("MD Billing Profile");
                       }


                       if (ds.Tables["Billing12"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(RPh)"].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(YPh)"].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(BPh)"].ToString() != "")
                       {

                           tNode = treeView2.Nodes[0].Nodes.Add("Billing Profile");

                       }
                       else if (ds.Tables["Billing12"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                       {

                           tNode = treeView2.Nodes[0].Nodes.Add("Billing Profile");
                       }

                       //ds = new DataSet();
                       //sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                       //da = new OleDbDataAdapter(sql1, con);
                       //da.Fill(ds, "Billing2");
                       //if (ds.Tables["Billing2"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                       //{

                       //    string sq12 = "SELECT * FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                       //    da = new OleDbDataAdapter(sq12, con);
                       //    da.Fill(ds, "Billing121");
                       //    string Q11 = "DELETE * FROM Day_Load_Profile_up";
                       //    cmd = new OleDbCommand(Q11, con);
                       //    cmd.ExecuteNonQuery();
                       //    string qry1 = "Select Min(LS_Index) FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + "";
                       //    OleDbCommand c11 = new OleDbCommand(qry1, con);
                       //    Int32 billday11 = Int32.Parse((c11.ExecuteScalar().ToString()));
                       //    for (Int32 Rnumd = 0; Rnumd < ds.Tables["Billing121"].Rows.Count; Rnumd++)
                       //    {
                       //        string IndexValue = "INSERT INTO Day_Load_Profile_up ([LS_Index],[Index]) VALUES(" + billday11 + "," + ds.Tables["Billing121"].Rows[Rnumd][5].ToString() + ")";
                       //        cmd = new OleDbCommand(IndexValue, con);
                       //        cmd.ExecuteScalar();
                       //        // DataRow dr = dt.NewRow();
                       //        for (Int32 Cnumd = 0; Cnumd < ds.Tables["Billing121"].Columns.Count; Cnumd++)
                       //        {
                       //            string name = ds.Tables["Billing121"].Columns[Cnumd].ColumnName.ToString();
                       //           /// if (name != "Timesec" && name != "Index" && name != "LS_Index")
                       //                if (name != "Index" && name != "LS_Index")
                       //            {
                       //                IndexValue = "UPDATE  Day_Load_Profile_up SET [" + name + "]=('" + ds.Tables["Billing121"].Rows[Rnumd][Cnumd].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing121"].Rows[Rnumd][5].ToString() + ") and [LS_Index] = (" + billday11 + ")";
                       //                cmd = new OleDbCommand(IndexValue, con);
                       //                cmd.ExecuteScalar();

                       //            }
                       //        }

                       //        billday11++;
                       //    }

                       //    tNode = treeView2.Nodes[0].Nodes.Add("Daily Load Profile");
                       //    treeView3.Nodes[0].Nodes.Add("Daily Load Profile Graph");

                       //}
                       decimal[] arr_kwh = new decimal[0];
                       decimal[] arr_kwhexport = new decimal[0];
                       decimal[] arr_kvah = new decimal[0];
                       decimal[] arr_kvahexport = new decimal[0];
                       try
                       {
                           con = new OleDbConnection(ConnectionString);
                           if (con.State == ConnectionState.Closed)
                               con.Open();
                           sql1 = "";
                           ds = new DataSet();
                           sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                           da = new OleDbDataAdapter(sql1, con);
                           da.Fill(ds, "Billing2");

                           string kwhh = "";
                           string kvahh = "";
                           string kwhhexport = "";
                           string kvahhexport = "";
                           string day = "";
                           string month = "";
                           string year = "";
                           if (ds.Tables["Billing2"].Rows.Count >= 1)
                           {
                               for (int i = 0; i < ds.Tables["Billing2"].Rows.Count; i++)
                               {
                                   string date = ds.Tables["Billing2"].Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0, 10);
                                   TimeSpan tt = new DateTime(Convert.ToInt32(date.Substring(6, 4)), Convert.ToInt32(date.Substring(3, 2)), Convert.ToInt32(date.Substring(0, 2)), 0, 0, 0) - new DateTime(2000, 1, 1, 0, 0, 0);
                                   Int32 seconds = (Int32)(tt.TotalSeconds) - 86400;

                                   DateTime date3, date2;
                                   date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                                   date2 = date2.AddSeconds(seconds);
                                   string lastdate = date2.ToShortDateString();
                                   lastdate = lastdate.Replace('-', '/');

                                   if (i >= 0 && i < ds.Tables["Billing2"].Rows.Count)
                                   {
                                       if (i != ds.Tables["Billing2"].Rows.Count - 1)
                                       {
                                           kwhh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh(I)"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kWh(I)"].ToString())).ToString();
                                           kvahh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh(I)"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kVAh(I)"].ToString())).ToString();
                                           kwhhexport = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh(E)"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kWh(E)"].ToString())).ToString();
                                           kvahhexport = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh(E)"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kVAh(E)"].ToString())).ToString();

                                       }
                                       else
                                       {
                                           kwhh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh(I)"].ToString())).ToString();
                                           kvahh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh(I)"].ToString())).ToString();
                                           kwhhexport = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh(E)"].ToString())).ToString();
                                           kvahhexport = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh(E)"].ToString())).ToString();
                                       }
                                   }
                                   // string datt = lastdate + " 00:00";
                                   //string sql111 = "Select [Cumulative Energy kWh(I)],[Cumulative Energy kWh(E)] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [Lastdate]=('" + lastdate + "')";
                                   string sql111 = "Select [BlockKwhI],[BlockKwhE] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [DATEONLY]=(" + seconds + ")";
                                   OleDbDataAdapter da2 = new OleDbDataAdapter(sql111, con);
                                   da2.Fill(ds, "ldsytbl_kwh");

                                   for (int iv = 0; iv < ds.Tables["ldsytbl_kwh"].Rows.Count; iv++)
                                   {
                                       Array.Resize(ref arr_kwh, arr_kwh.Length + 1);
                                       arr_kwh[arr_kwh.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kwh"].Rows[iv][0].ToString());
                                       Array.Resize(ref arr_kwhexport, arr_kwhexport.Length + 1);
                                       arr_kwhexport[arr_kwhexport.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kwh"].Rows[iv][1].ToString());
                                   }
                                   Array.Sort(arr_kwh);
                                   Array.Sort(arr_kwhexport);
                                   ds.Tables["ldsytbl_kwh"].Clear();
                                   string kWI = "";
                                   string kWE = "";
                                   if (arr_kwh.Length == 0)
                                   {
                                       kWI = "-.--";
                                   }
                                   else
                                   {
                                       kWI = (arr_kwh[arr_kwh.Length - 1]).ToString();
                                   }
                                   if (arr_kwhexport.Length == 0)
                                   {
                                       kWE = "-.--";
                                   }
                                   else
                                   {
                                       kWE = (arr_kwhexport[arr_kwhexport.Length - 1]).ToString();
                                   }
                                   // string dat = lastdate + " 00:00";
                                   // string sql12 = "Select [Cumulative Energy kVAh(I)],[Cumulative Energy kVAh(E)] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [Lastdate]=('" + lastdate + "')";
                                   string sql12 = "Select [BlockKvahI],[BlockKvahE] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [DATEONLY]=(" + seconds + ")";
                                   OleDbDataAdapter da12 = new OleDbDataAdapter(sql12, con);
                                   da12.Fill(ds, "ldsytbl_kvah");
                                   for (int ii = 0; ii < ds.Tables["ldsytbl_kvah"].Rows.Count; ii++)
                                   {
                                       Array.Resize(ref arr_kvah, arr_kvah.Length + 1);
                                       arr_kvah[arr_kvah.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kvah"].Rows[ii][0].ToString());
                                       Array.Resize(ref arr_kvahexport, arr_kvahexport.Length + 1);
                                       arr_kvahexport[arr_kvahexport.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kvah"].Rows[ii][1].ToString());
                                   }
                                   Array.Sort(arr_kvah);
                                   Array.Sort(arr_kvahexport);
                                   string kVAhI = "";
                                   string kVAhE = "";
                                   if (arr_kvah.Length == 0)
                                   {
                                       kVAhI = "-.--";
                                   }

                                   else
                                   {
                                       kVAhI = (arr_kvah[arr_kvah.Length - 1]).ToString();
                                   }

                                   if (arr_kvahexport.Length == 0)
                                   {
                                       kVAhE = "-.--";
                                   }
                                   else
                                   {
                                       kVAhE = (arr_kvahexport[arr_kvahexport.Length - 1]).ToString();
                                   }

                                   ds.Tables["ldsytbl_kvah"].Clear();
                                   string IndexValue11 = "Select [Profile Period] from GeneralTbl WHERE [Index]=(" + checkindbill1 + ")";
                                   OleDbCommand cd1 = new OleDbCommand(IndexValue11, con);
                                   string min = (cd1.ExecuteScalar().ToString());
                                   if (min != "" && kWI != "-.--" && kVAhI != "-.--")
                                   {
                                       if (min == "15")
                                       {
                                           kWI = (decimal.Parse(kWI) * 4).ToString();
                                           kVAhI = (decimal.Parse(kVAhI) * 4).ToString();
                                           kWE = (decimal.Parse(kWE) * 4).ToString();
                                           kVAhE = (decimal.Parse(kVAhE) * 4).ToString();
                                       }
                                       else if (min == "30")
                                       {
                                           kWI = (decimal.Parse(kWI) * 2).ToString();
                                           kVAhI = (decimal.Parse(kVAhI) * 2).ToString();
                                           kWE = (decimal.Parse(kWE) * 2).ToString();
                                           kVAhE = (decimal.Parse(kVAhE) * 2).ToString();

                                       }
                                       else if (min == "60")
                                       {
                                           kWI = (decimal.Parse(kWI) * 1).ToString();
                                           kVAhI = (decimal.Parse(kVAhI) * 1).ToString();
                                           kWE = (decimal.Parse(kWE) * 1).ToString();
                                           kVAhE = (decimal.Parse(kVAhE) * 1).ToString();
                                       }
                                   }
                                   if (kWI == "0" || kWI == "0.00")
                                   {
                                       kWI = "-.--";
                                   }
                                   if (kVAhI == "0" || kVAhI == "0.00")
                                   {
                                       kVAhI = "-.--";
                                   }
                                   if (kWE == "0" || kWE == "0.00")
                                   {
                                       kWE = "-.--";
                                   }
                                   if (kVAhE == "0" || kVAhE == "0.00")
                                   {
                                       kVAhE = "-.--";
                                   }
                                   //date = day + "/" + month + "/" + year;
                                   date = date + " 00:00:00";
                                   //string s = "UPDATE Day_Load_Profile SET [Maxkwh] =('" + maxkwh + "'),[Maxkwhexport] =('" + maxkwhexport + "'), [Maxkvah] =('" + maxkvah + "'),[Maxkvahexport] =('" + maxkvahexport + "'), [ConsumptionkWh] =('" + kwhh + "'),[ConsumptionkWhE] =('" + kwhhexport + "'), [ConsumptionkVAh] =('" + kvahh + "'),[ConsumptionkVAhE] =('" + kvahhexport + "') WHERE [Index]=(" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + date + "')";
                                   string s = "UPDATE Day_Load_Profile SET [kWI] =('" + kWI + "') ,[kWE] =('" + kWE + "'), [kVAhI] =('" + kVAhI + "'),[kVAhE] =('" + kVAhE + "'), [Consumption_kWh] =('" + kwhh + "'),[Consumption_kWh(E)] =('" + kwhhexport + "'), [Consumption_kVAh] =('" + kvahh + "'),[Consumption_kVAh(E)] =('" + kvahhexport + "') WHERE [Index]=(" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]= ('" + date + "')";// 
                                   //  s = "UPDATE Day_Load_Profile SET [Maxkwh] =('" + maxkwh + "') ,[Maxkwhexport] =('" + maxkwhexport + "'), [Maxkvah] =('" + maxkvah + "'),[Maxkvahexport] =('" + maxkvahexport +"') WHERE [Index]=(" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]= ('" + date + "')";
                                   OleDbCommand cmmd = new OleDbCommand(s, con);
                                   cmmd.ExecuteScalar();
                                   kWI = "";
                                   kVAhI = "";
                                   arr_kwh = new decimal[0];
                                   arr_kvah = new decimal[0];
                                   arr_kwhexport = new decimal[0];
                                   arr_kvahexport = new decimal[0];
                               }

                               TreeNode newNode = new TreeNode();

                               //tNode = treeView2.Nodes[0].Nodes.Add("Day Load Profile");
                               //tNode.Nodes.Add("Daily Load Profile");
                               //tNode.Nodes.Add("Daily Load Profile(Consumption)");
                               //tNode.Nodes.Add("Daily Load Derived Report");
                               Dailyloadprofile = treeView2.Nodes[0].Nodes.Add("Day Load Profile");
                               Dailyloadprofile.Nodes.Add("Daily Load Profile");
                               Dailyloadprofile.Nodes.Add("Daily Load Profile(Consumption)");
                               Dailyloadprofile.Nodes.Add("Daily Load Derived Report");

                               treeView3.Nodes[0].Nodes.Add("Daily Load Profile Graph");
                           }
                       }
                       catch (Exception o)
                       {
                       }

                       ds = new DataSet();
                       sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing3");
                       sql1 = "SELECT * FROM LoadSuervayMAXMIN WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing4");
                       if (ds.Tables["Billing3"].Rows.Count >= 1 && ds.Tables["Billing3"].Rows[0]["Real Time Clock (Date and Time)"].ToString() != "")
                       {
                          // tNode = treeView2.Nodes[0].Nodes.Add("Load Profile");
                           LoadProfile = treeView2.Nodes[0].Nodes.Add("Load Profile");
                           TreeNode newNode = new TreeNode();
                           //tNode.Nodes.Add("Block Load Profile");
                           //tNode.Nodes.Add("Load Surevy Derived Report");

                           LoadProfile.Nodes.Add("Block Load Profile");
                           LoadProfile.Nodes.Add("Load Surevy Derived Report");
                           if (ds.Tables["Billing4"].Rows.Count >= 1 && ds.Tables["Billing4"].Rows[0]["Real Time Clock (Date and Time)"].ToString() != "")
                           {
                              // tNode.Nodes.Add("MAX/MIN Load Surevy Report");
                               LoadProfile.Nodes.Add("MAX/MIN Load Surevy Report");
                           }
                           //tNode.Nodes.Add("Load Surevy Energy Report");
                           //tNode.Nodes.Add("Load Surevy VI Report");
                           //treeView3.Nodes[0].Nodes.Add("Load Surevy Profile Graph");

                           LoadProfile.Nodes.Add("Load Surevy Energy Report");
                           LoadProfile.Nodes.Add("Load Surevy VI Report");
                           treeView3.Nodes[0].Nodes.Add("Load Surevy Profile Graph");
                       }






                       foreach (TreeNode n in treeView2.Nodes[0].Nodes)
                       {
                           if (n.ToString() == "Tampers")
                           {
                               tamperscheck = true;
                           }

                       }
                       if(tamperscheck == false)
                       {
                           TamperProfiles = treeView2.Nodes[0].Nodes.Add("Tampers"); 
                       }


                           ds = new DataSet();
                           DataTable dtt1 = new DataTable();
                           sql1 = "SELECT * FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                           da = new OleDbDataAdapter(sql1, con);
                           da.Fill(ds, "Billing5");
                           //string dbQ = "DELETE * FROM Temper_Summary";
                           //cmd = new OleDbCommand(dbQ, con);
                           //cmd.ExecuteNonQuery();
                           int BillIndex = 0;
                           if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
                           {
                               string dbQuery = "DELETE * FROM Up_Voltage_Temper_statusSort";
                               cmd = new OleDbCommand(dbQuery, con);
                               cmd.ExecuteNonQuery();

                               DataSet ds1 = new DataSet();
                               dtt1 = new DataTable();

                               string[] y = new string[12] { "Earth", "Current Reverse", "Over Current", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral Missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
                           
                               int yy = 0;
                               int sr = 1;
                               dtt1 = new DataTable();
                               string IndexValue = "Select Max(Temper_index) from Up_Voltage_Temper_statusSort";

                               OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                               DataTable tempdtt1 = new DataTable();
                               tempdaa1.Fill(tempdtt1);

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
                               ///summary//
                               //string IndexVal = "Select Max(Temper_index) from Temper_Summary";

                               //OleDbDataAdapter tempd1 = new OleDbDataAdapter(IndexVal, con);
                               //DataTable td1 = new DataTable();
                               //tempd1.Fill(td1);
                               //int BiIndex;
                               //if (tempdtt1.Rows[0][0].ToString() != "")
                               //{
                               //    int[] localIndexArray = new int[tempdtt1.Rows.Count];
                               //    for (int b = 0; b < tempdtt1.Rows.Count; b++)
                               //        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                               //    BiIndex = 1;
                               //    if (localIndexArray.Length > 0)
                               //    {
                               //        Array.Sort(localIndexArray);
                               //        BiIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                               //    }
                               //}
                               //else
                               //{
                               //    BiIndex = 1;
                               //}
                               //string IndVal = "Select Max(Temper_index) from occurTemper_statusSort";

                               //OleDbDataAdapter tem = new OleDbDataAdapter(IndVal, con);
                               //DataTable occvolt = new DataTable();
                               //tempd1.Fill(occvolt);
                               int occutamp = 1;
                               //if (occvolt.Rows[0][0].ToString() != "")
                               //{
                               //    int[] localIndexArray = new int[occvolt.Rows.Count];
                               //    for (int b = 0; b < occvolt.Rows.Count; b++)
                               //        localIndexArray[b] = Convert.ToInt32(occvolt.Rows[b][0]);

                               //    occutamp = 1;
                               //    if (localIndexArray.Length > 0)
                               //    {
                               //        Array.Sort(localIndexArray);
                               //        occutamp = localIndexArray[localIndexArray.Length - 1] + 1;
                               //    }
                               //}
                               //else
                               //{
                               //    occutamp = 1;
                               //}

                               while (yy < y.Length)
                               {

                                   ///

                                   string sql11 = "SELECT * FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";

                                   da = new OleDbDataAdapter(sql11, con);
                                   da.Fill(dtt1);

                                   string occrtc = "";
                                   string resrtc = "";
                                   string du = "";
                                   string day = "";
                                   string hourr = "";
                                   string minytt = "";
                                   string secc = "";
                                   string voltgeout = "";
                                   Int64 occsec = 0;
                                   Int64 ressec = 0;
                                   if (dtt1.Rows.Count > 1)
                                   {
                                       for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                                       {
                                           string evnt = dtt1.Rows[ii]["Event Type"].ToString();

                                           if (dtt1.Rows[ii][1].ToString() == "Occurrence")
                                           {
                                               occrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                               occsec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                               if (evnt == "Voltage In Neutral")
                                               {
                                                   string voltR = dtt1.Rows[ii]["Voltage Vr"].ToString();
                                                   string voltY = dtt1.Rows[ii]["Voltage Vy"].ToString();
                                                   string voltB = dtt1.Rows[ii]["Voltage Vb"].ToString();
                                                   string CurrR = dtt1.Rows[ii]["Current Ir"].ToString();
                                                   string CurrY = dtt1.Rows[ii]["Current Iy"].ToString();
                                                   string CurrB = dtt1.Rows[ii]["Current Ib"].ToString();
                                                   //if (float.Parse(voltR) <= 0 && float.Parse(CurrR) > 0)
                                                   //{
                                                   //    evnt = "R-Ph Voltage In Neutral";

                                                   //}
                                                   //if (float.Parse(voltY) <= 0 && float.Parse(CurrY) > 0)
                                                   //{
                                                   //    evnt = "Y-Ph Voltage In Neutral";

                                                   //}
                                                   //if (float.Parse(voltB) <= 0 && float.Parse(CurrB) > 0)
                                                   //{
                                                   //    evnt = "B-Ph Voltage In Neutral";

                                                   //}
                                               }

                                               if (resrtc != "" && resrtc.Length == 19)
                                               {
                                                   //Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                                   //Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                                   //Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                                   //Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                                   //Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                                   //Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                                   //Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                                   //Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                                   //Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                                   //Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                                   //string fy1 = occrtc.Substring(6, 4);
                                                   //string fy2 = resrtc.Substring(6, 4);
                                                   //Int32 y1 = Convert.ToInt32(fy1);
                                                   //Int32 y2 = Convert.ToInt32(fy2);
                                                   //DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                                   //DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                                   //TimeSpan myDateResult;

                                                   //myDateResult = myDate2 - myDate1;
                                                   //day = myDateResult.Days.ToString();
                                                   //hourr = myDateResult.Hours.ToString();
                                                   //minytt = myDateResult.Minutes.ToString();
                                                   //secc = myDateResult.Seconds.ToString();
                                                   //du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                                   day = "";
                                                   hourr = "";
                                                   minytt = "";
                                                   secc = "";
                                                   occrtc = "";
                                                   resrtc = "";
                                                   TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                                   du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";
                                               }
                                               else if (resrtc != "" && resrtc.Length == 16)
                                               {
                                                   //Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                                   //Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                                   //Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                                   //Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                                   //Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                                   //Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                                   //Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                                   //Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                                   //Int32 ss1 = 0;
                                                   //Int32 ss2 = 0;

                                                   //string fy1 = occrtc.Substring(6, 4);
                                                   //string fy2 = resrtc.Substring(6, 4);
                                                   //Int32 y1 = Convert.ToInt32(fy1);
                                                   //Int32 y2 = Convert.ToInt32(fy2);
                                                   //DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                                   //DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                                   //TimeSpan myDateResult;

                                                   //myDateResult = myDate2 - myDate1;
                                                   //day = myDateResult.Days.ToString();
                                                   //hourr = myDateResult.Hours.ToString();
                                                   //minytt = myDateResult.Minutes.ToString();
                                                   //secc = myDateResult.Seconds.ToString();
                                                   //du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";

                                                   day = "";
                                                   hourr = "";
                                                   minytt = "";
                                                   secc = "";
                                                   occrtc = "";
                                                   resrtc = "";
                                                   TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                                   du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                               }
                                               if (dtt1.Rows.Count != ii + 1)
                                               {
                                                   IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                   cmd = new OleDbCommand(IndexValue, con);
                                                   cmd.ExecuteScalar();
                                                   IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + evnt + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                   cmd = new OleDbCommand(IndexValue, con);
                                                   cmd.ExecuteScalar();
                                                   sr++;
                                                   BillIndex++;
                                               }
                                               else
                                               {
                                                   IndexValue = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occutamp + "," + checkindbill1.ToString() + ")";
                                                   cmd = new OleDbCommand(IndexValue, con);
                                                   cmd.ExecuteScalar();
                                                   IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + evnt + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occutamp + ")";

                                                   cmd = new OleDbCommand(IndexValue, con);
                                                   cmd.ExecuteScalar();
                                                   occutamp++;
                                               }
                                               voltgeout = evnt;
                                               du = "";

                                           }
                                           else if (dtt1.Rows[ii][1].ToString() == "Restoration")
                                           {
                                               resrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                               ressec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                               if (occrtc != "" && occrtc.Length == 19)
                                               {
                                                   //Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                                   //Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                                   //Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                                   //Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                                   //Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                                   //Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                                   //Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                                   //Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                                   //Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                                   //Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                                   //string fy1 = occrtc.Substring(6, 4);
                                                   //string fy2 = resrtc.Substring(6, 4);
                                                   //Int32 y1 = Convert.ToInt32(fy1);
                                                   //Int32 y2 = Convert.ToInt32(fy2);
                                                   //DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                                   //DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                                   //TimeSpan myDateResult;

                                                   //myDateResult = myDate2 - myDate1;
                                                   //day = myDateResult.Days.ToString();
                                                   //hourr = myDateResult.Hours.ToString();
                                                   //minytt = myDateResult.Minutes.ToString();
                                                   //secc = myDateResult.Seconds.ToString();
                                                   //du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                                   TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                                   du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                                   day = "";
                                                   hourr = "";
                                                   minytt = "";
                                                   secc = "";
                                                   occrtc = "";
                                                   resrtc = "";
                                               }
                                               else if (occrtc != "" && occrtc.Length == 16)
                                               {
                                                   //Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                                   //Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                                   //Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                                   //Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                                   //Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                                   //Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                                   //Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                                   //Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                                   //Int32 ss1 = 0;
                                                   //Int32 ss2 = 0;

                                                   //string fy1 = occrtc.Substring(6, 4);
                                                   //string fy2 = resrtc.Substring(6, 4);
                                                   //Int32 y1 = Convert.ToInt32(fy1);
                                                   //Int32 y2 = Convert.ToInt32(fy2);
                                                   //DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                                   //DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                                   //TimeSpan myDateResult;

                                                   //myDateResult = myDate2 - myDate1;
                                                   //day = myDateResult.Days.ToString();
                                                   //hourr = myDateResult.Hours.ToString();
                                                   //minytt = myDateResult.Minutes.ToString();
                                                   //secc = myDateResult.Seconds.ToString();
                                                   //du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                                   TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                                   du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                                   day = "";
                                                   hourr = "";
                                                   minytt = "";
                                                   secc = "";
                                                   occrtc = "";
                                                   resrtc = "";
                                               }
                                               //if (evnt == "Voltage In Neutral")
                                               //{
                                               //    IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + voltgeout + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                               //    cmd = new OleDbCommand(IndexValue, con);
                                               //    cmd.ExecuteScalar();
                                               //}
                                               //else
                                               //{
                                               IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                               cmd = new OleDbCommand(IndexValue, con);
                                               cmd.ExecuteScalar();
                                               IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                               cmd = new OleDbCommand(IndexValue, con);
                                               cmd.ExecuteScalar();
                                               BillIndex++;
                                               //}
                                               du = "";
                                           }


                                       }
                                       yy++;
                                   }
                                   dtt1 = new DataTable();
                                   sql1 = "SELECT * FROM occurTemper_statusSort WHERE [Index] = " + checkindbill1 + "";
                                   da = new OleDbDataAdapter(sql1, con);
                                   da.Fill(dtt1);
                                   for (Int32 i = 0; i < dtt1.Rows.Count; i++)
                                   {
                                       IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[i]["Index"].ToString() + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();

                                       IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[i]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[i]["Event_Status"].ToString() + "'),[Duration]=('" + dtt1.Rows[i]["Duration"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[i]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[i]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[i]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[i]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[i]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[i]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[i]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[i]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[i]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[i]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[i]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[i]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[i]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[i]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[i]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[i]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[i]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[i]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();
                                       BillIndex++;
                                       sr++;
                                   }
                               }
                               yy = 0;
                               while (yy < y.Length)
                               {
                                   string sql111 = "SELECT [Event Type],[Event_Status],[Duration],[Event_Code] FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'";
                                   DataTable summary = new DataTable();
                                   da = new OleDbDataAdapter(sql111, con);
                                   da.Fill(summary);
                                   int tampcntoccur = 0;
                                   int tampcntrestore = 0;
                                   string duu = "";
                                   if (summary.Rows.Count >= 1)
                                   {
                                       string cl = y[yy] + " " + "Count";
                                       string qy = "Select ['" + cl + "'] from Temper_SummaryWHERE [Index]=(" + checkindbill1 + ")";

                                       cmd1 = new OleDbCommand(qy, con);
                                       string check1 = (cmd1.ExecuteScalar().ToString());
                                       if (Convert.ToInt32(check1) * 2 == summary.Rows.Count)
                                       {
                                           string st = "Completed";
                                           string col = y[yy] + " " + "Status";
                                           string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                                           cmd = new OleDbCommand(queryy, con);
                                           cmd.ExecuteScalar();
                                       }
                                       else if (Convert.ToInt32(check1) * 2 != summary.Rows.Count)
                                       {
                                           string st = "Pending";
                                           string col = y[yy] + " " + "Status";
                                           string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                                           cmd = new OleDbCommand(queryy, con);
                                           cmd.ExecuteScalar();
                                       }
                                   }
                                   yy++;
                               }
                               //string sq = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[0] + "'";

                               //da = new OleDbDataAdapter(sq, con);
                               //da.Fill(dtt1);
                               //for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                               //{

                               //}

                                  TamperProfiles.Nodes.Add("Voltage Tamper Profile");

                           }
                   

                       ds = new DataSet();
                       string db = "DELETE * FROM occurTemper_statusSort";
                       cmd = new OleDbCommand(db, con);
                       cmd.ExecuteNonQuery();
                       sql1 = "SELECT * FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing5");
                       if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
                       {
                           string dbQuery = "DELETE * FROM Up_Current_Temper_statusSort";
                           cmd = new OleDbCommand(dbQuery, con);
                           cmd.ExecuteNonQuery();
                           DataSet ds1 = new DataSet();
                           dtt1 = new DataTable();
                           ///

                           //
                           string[] y = new string[12] { "Earth", "Current Reverse", "Over Current", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral Missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
                           
                           int yy = 0;
                           int sr = 1;
                          
                           //  int BillIndex;
                           Int32 occutamp = 1;

                           while (yy < 12)
                           {
                               dtt1 = new DataTable();
                               string IndexValue = "Select Max(Temper_index) from Up_Current_Temper_statusSort";
                               //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                               OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                               DataTable tempdtt1 = new DataTable();
                               tempdaa1.Fill(tempdtt1);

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
                               ///summary//

                               ////

                               string sql11 = "SELECT * FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";

                               da = new OleDbDataAdapter(sql11, con);
                               da.Fill(dtt1);
                               string occrtc = "";
                               string resrtc = "";
                               string du = "";
                               string day = "";
                               string hourr = "";
                               string minytt = "";
                               string secc = "";
                               Int64 occsec = 0;
                               Int64 ressec = 0;

                               for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                               {

                                   if (dtt1.Rows[ii][1].ToString() == "Occurrence")
                                   {
                                       occrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                       occsec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                       if (resrtc != "" && resrtc.Length == 19)
                                       {
                                           //Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                           //Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                           //Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                           //Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                           //Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                           //Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                           //Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                           //Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                           //Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                           //Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                           //string fy1 = occrtc.Substring(6, 4);
                                           //string fy2 = resrtc.Substring(6, 4);
                                           //Int32 y1 = Convert.ToInt32(fy1);
                                           //Int32 y2 = Convert.ToInt32(fy2);
                                           //DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                           //DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                           //TimeSpan myDateResult;

                                           //myDateResult = myDate2 - myDate1;
                                           //day = myDateResult.Days.ToString();
                                           //hourr = myDateResult.Hours.ToString();
                                           //minytt = myDateResult.Minutes.ToString();
                                           //secc = myDateResult.Seconds.ToString();
                                           //du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                           TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                           du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";

                                       }
                                       else if (resrtc != "" && resrtc.Length == 16)
                                       {
                                           //Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                           //Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                           //Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                           //Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                           //Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                           //Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                           //Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                           //Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                           //Int32 ss1 = 0;
                                           //Int32 ss2 = 0;

                                           //string fy1 = occrtc.Substring(6, 4);
                                           //string fy2 = resrtc.Substring(6, 4);
                                           //Int32 y1 = Convert.ToInt32(fy1);
                                           //Int32 y2 = Convert.ToInt32(fy2);
                                           //DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                           //DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                           //TimeSpan myDateResult;

                                           //myDateResult = myDate2 - myDate1;
                                           //day = myDateResult.Days.ToString();
                                           //hourr = myDateResult.Hours.ToString();
                                           //minytt = myDateResult.Minutes.ToString();
                                           //secc = myDateResult.Seconds.ToString();
                                           //du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                           TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                           du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";

                                       }
                                       if (dtt1.Rows.Count > ii + 1)
                                       {
                                           IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                           //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           sr++;
                                           BillIndex++;
                                       }
                                       else
                                       {
                                           string IndValue = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occutamp + "," + checkindbill1.ToString() + ")";
                                           cmd = new OleDbCommand(IndValue, con);
                                           cmd.ExecuteScalar();
                                           IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occutamp + ")";
                                           //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           occutamp++;
                                       }

                                       du = "";

                                   }
                                   else if (dtt1.Rows[ii][1].ToString() == "Restoration")
                                   {
                                       resrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                       ressec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                       if (occrtc != "" && occrtc.Length == 19)
                                       {
                                           //Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                           //Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                           //Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                           //Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                           //Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                           //Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                           //Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                           //Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                           //Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                           //Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                           //string fy1 = occrtc.Substring(6, 4);
                                           //string fy2 = resrtc.Substring(6, 4);
                                           //Int32 y1 = Convert.ToInt32(fy1);
                                           //Int32 y2 = Convert.ToInt32(fy2);
                                           //DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                           //DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                           //TimeSpan myDateResult;

                                           //myDateResult = myDate2 - myDate1;
                                           //day = myDateResult.Days.ToString();
                                           //hourr = myDateResult.Hours.ToString();
                                           //minytt = myDateResult.Minutes.ToString();
                                           //secc = myDateResult.Seconds.ToString();
                                           //du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                           TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                           du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";
                                       }
                                       else if (occrtc != "" && occrtc.Length == 16)
                                       {
                                           //Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                           //Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                           //Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                           //Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                           //Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                           //Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                           //Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                           //Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                           //Int32 ss1 = 0;
                                           //Int32 ss2 = 0;

                                           //string fy1 = occrtc.Substring(6, 4);
                                           //string fy2 = resrtc.Substring(6, 4);
                                           //Int32 y1 = Convert.ToInt32(fy1);
                                           //Int32 y2 = Convert.ToInt32(fy2);
                                           //DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                           //DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                           //TimeSpan myDateResult;

                                           //myDateResult = myDate2 - myDate1;
                                           //day = myDateResult.Days.ToString();
                                           //hourr = myDateResult.Hours.ToString();
                                           //minytt = myDateResult.Minutes.ToString();
                                           //secc = myDateResult.Seconds.ToString();
                                           //du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                           TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                           du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";
                                       }
                                       IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();
                                       IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                       //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();
                                       BillIndex++;
                                       du = "";
                                       // sr++;
                                   }


                               }
                               yy++;
                           }
                           dtt1 = new DataTable();
                           sql1 = "SELECT * FROM occurTemper_statusSort WHERE [Index] = " + checkindbill1 + "";
                           da = new OleDbDataAdapter(sql1, con);
                           da.Fill(dtt1);
                           for (Int32 i = 0; i < dtt1.Rows.Count; i++)
                           {
                               //sr++;
                               string IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[i]["Index"].ToString() + ")";
                               cmd = new OleDbCommand(IndexValue, con);
                               cmd.ExecuteScalar();
                               IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[i]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[i]["Event_Status"].ToString() + "'),[Duration]=('" + dtt1.Rows[i]["Duration"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[i]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[i]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[i]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[i]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[i]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[i]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[i]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[i]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[i]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[i]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[i]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[i]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[i]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[i]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[i]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[i]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[i]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[i]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                               cmd = new OleDbCommand(IndexValue, con);
                               cmd.ExecuteScalar();
                               BillIndex++;
                               sr++;
                           }
                           yy = 0;
                           while (yy < y.Length)
                           {
                               string sql111 = "SELECT [Event Type],[Event_Status],[Duration],[Event_Code] FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'";
                               DataTable summary = new DataTable();
                               da = new OleDbDataAdapter(sql111, con);
                               da.Fill(summary);
                               int tampcntoccur = 0;
                               int tampcntrestore = 0;
                               string duu = "";
                               if (summary.Rows.Count >= 1)
                               {
                                   string cl = y[yy] + " " + "Count";
                                   string qy = "Select [" + cl + "] from Temper_Summary WHERE [Index]=(" + checkindbill1 + ")";

                                   cmd1 = new OleDbCommand(qy, con);
                                   string check1 = (cmd1.ExecuteScalar().ToString());
                                   if (Convert.ToInt32(check1) * 2 == summary.Rows.Count)
                                   {
                                       string st = "Completed";
                                       string col = y[yy] + " " + "Status";
                                       string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                                       cmd = new OleDbCommand(queryy, con);
                                       cmd.ExecuteScalar();
                                   }
                                   else if (Convert.ToInt32(check1) * 2 != summary.Rows.Count)
                                   {
                                       string st = "Pending";
                                       string col = y[yy] + " " + "Status";
                                       string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                                       cmd = new OleDbCommand(queryy, con);
                                       cmd.ExecuteScalar();
                                   }
                               }
                               yy++;
                           }
                         
                              TamperProfiles.Nodes.Add("Current Tamper Profile");
 
                       }
                       ///
                       ds = new DataSet();
                       sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing5");
                       ////
                       if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                       {
                           string qry = "Select Min(Temp_Index) FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                           OleDbCommand c1 = new OleDbCommand(qry, con);
                           Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
                           int Rnumd;
                           int Cnumd;
                           string Q1 = "DELETE * FROM Power_Tmp_Log_Timespan";
                           cmd = new OleDbCommand(Q1, con);
                           cmd.ExecuteNonQuery();

                           for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
                           {

                               string yy = ds.Tables["Billing5"].Rows[Rnumd][2].ToString();
                               if (yy != "")
                               {
                                   DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                                   string ggy = "01/01/2000 00:00:00";
                                   DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                                   var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


                                   string IndexValue = "INSERT INTO Power_Tmp_Log_Timespan ([Temp_Index],[Index],[Real Time Clock (Date and Time)],[Event Type],[Event_Status],[Event_Code],[Timesec]) VALUES(" + billday1 + "," + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ",'" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + diffInSeconds + "')";
                                   cmd = new OleDbCommand(IndexValue, con);
                                   cmd.ExecuteScalar();
                               }
                               billday1++;
                           }
                       }
                       ///
                       ds = new DataSet();
                       sql1 = "SELECT * FROM Power_Tmp_Log_Timespan WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing4");
                       if (ds.Tables["Billing4"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                       {
                           //   LoadSurvey objRpt = new LoadSurvey();
                           string dbQuery = "DELETE * FROM Up_Power_Tmp_Log";
                           cmd = new OleDbCommand(dbQuery, con);
                           cmd.ExecuteNonQuery();
                           DataSet ds1 = new DataSet();
                           dtt1 = new DataTable();
                           //  while (yy < 22)
                           //  {
                           dtt1 = new DataTable();
                           string IndexValue = "Select Max(Temp_index) from Up_Power_Tmp_Log";
                           //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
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
                           // string sql11 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                           string sql11 = "SELECT * FROM Power_Tmp_Log_Timespan WHERE [Index] = " + checkindbill1 + "   order by Timesec asc";

                           da = new OleDbDataAdapter(sql11, con);
                           da.Fill(dtt1);
                           string occrtc = "";
                           string resrtc = "";
                           string du = "";
                           string day = "";
                           string hourr = "";
                           string minytt = "";
                           string secc = "";
                           int sr = 1;
                           for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                           {
                               IndexValue = "INSERT INTO Up_Power_Tmp_Log ([Temp_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][1].ToString() + ")";
                               cmd = new OleDbCommand(IndexValue, con);
                               cmd.ExecuteScalar();
                               if (dtt1.Rows[ii][8].ToString() == "Occurrence")
                               {
                                   occrtc = dtt1.Rows[ii][2].ToString();
                                   if (resrtc != "" && resrtc.Length == 19)
                                   {
                                       //occrtc = dtt1.Rows[ii][2].ToString();
                                       Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                       Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                       Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                       Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                       Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                       Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                       Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                       Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                       Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                       Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                       string fy1 = occrtc.Substring(6, 4);
                                       string fy2 = resrtc.Substring(6, 4);
                                       Int32 y1 = Convert.ToInt32(fy1);
                                       Int32 y2 = Convert.ToInt32(fy2);
                                       DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                       DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                       TimeSpan myDateResult;

                                       myDateResult = myDate2 - myDate1;
                                       day = myDateResult.Days.ToString();
                                       hourr = myDateResult.Hours.ToString();
                                       minytt = myDateResult.Minutes.ToString();
                                       secc = myDateResult.Seconds.ToString();
                                       du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";

                                       day = "";
                                       hourr = "";
                                       minytt = "";
                                       secc = "";
                                       occrtc = "";
                                       resrtc = "";
                                   }
                                   else if (resrtc != "" && resrtc.Length == 16)
                                   {
                                       //occrtc = dtt1.Rows[ii][2].ToString();
                                       Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                       Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                       Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                       Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                       Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                       Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                       Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                       Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                       Int32 ss1 = 0;
                                       Int32 ss2 = 0;

                                       string fy1 = occrtc.Substring(6, 4);
                                       string fy2 = resrtc.Substring(6, 4);
                                       Int32 y1 = Convert.ToInt32(fy1);
                                       Int32 y2 = Convert.ToInt32(fy2);
                                       DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                       DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                       TimeSpan myDateResult;

                                       myDateResult = myDate2 - myDate1;
                                       day = myDateResult.Days.ToString();
                                       hourr = myDateResult.Hours.ToString();
                                       minytt = myDateResult.Minutes.ToString();
                                       secc = myDateResult.Seconds.ToString();
                                       du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";

                                       day = "";
                                       hourr = "";
                                       minytt = "";
                                       secc = "";
                                       occrtc = "";
                                       resrtc = "";
                                   }
                                   IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_Index] = (" + BillIndex + ")";
                                   //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                   cmd = new OleDbCommand(IndexValue, con);
                                   cmd.ExecuteScalar();
                                   du = "";
                                   sr++;

                                   du = "";
                               }
                               else if (dtt1.Rows[ii][8].ToString() == "Restoration")
                               {
                                   if (ii == 0 && dtt1.Rows[0][9].ToString() == "Restoration")
                                   {
                                       du = "";
                                       IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();

                                       du = "";
                                   }
                                   else
                                   {
                                       resrtc = dtt1.Rows[ii][2].ToString();
                                       if (occrtc != "" && occrtc.Length == 19)
                                       {
                                           Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                           Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                           Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                           Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                           Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                           Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                           Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                           Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                           Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                           Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                           string fy1 = occrtc.Substring(6, 4);
                                           string fy2 = resrtc.Substring(6, 4);
                                           Int32 y1 = Convert.ToInt32(fy1);
                                           Int32 y2 = Convert.ToInt32(fy2);
                                           DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                           DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                           TimeSpan myDateResult;

                                           myDateResult = myDate2 - myDate1;
                                           day = myDateResult.Days.ToString();
                                           hourr = myDateResult.Hours.ToString();
                                           minytt = myDateResult.Minutes.ToString();
                                           secc = myDateResult.Seconds.ToString();
                                           du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";
                                       }
                                       else if (occrtc != "" && occrtc.Length == 16)
                                       {
                                           Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                           Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                           Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                           Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                           Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                           Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                           Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                           Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                           Int32 ss1 = 0;
                                           Int32 ss2 = 0;

                                           string fy1 = occrtc.Substring(6, 4);
                                           string fy2 = resrtc.Substring(6, 4);
                                           Int32 y1 = Convert.ToInt32(fy1);
                                           Int32 y2 = Convert.ToInt32(fy2);
                                           DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                           DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                           TimeSpan myDateResult;

                                           myDateResult = myDate2 - myDate1;
                                           day = myDateResult.Days.ToString();
                                           hourr = myDateResult.Hours.ToString();
                                           minytt = myDateResult.Minutes.ToString();
                                           secc = myDateResult.Seconds.ToString();
                                           du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";
                                       }
                                       IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();

                                   }

                                   du = "";
                               }

                               BillIndex++;
                           }
                           string evnttype = "Power Failure";
                           string sql111 = "SELECT [Event Type],[Event_Status],[Duration],[Event_Code] FROM Up_Power_Tmp_Log WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + evnttype + "'";
                               DataTable summary = new DataTable();
                               da = new OleDbDataAdapter(sql111, con);
                               da.Fill(summary);
                               int tampcntoccur = 0;
                               int tampcntrestore = 0;
                               string duu = "";
                               if (summary.Rows.Count >= 1)
                               {
                                   string cl = "Power ON/OFF Count";
                                                
                                   string qy = "Select [" + cl + "] from Temper_Summary WHERE [Index]=(" + checkindbill1 + ")";

                                   cmd1 = new OleDbCommand(qy, con);
                                   string check1 = (cmd1.ExecuteScalar().ToString());
                                   if (Convert.ToInt32(check1) * 2 == summary.Rows.Count)
                                   {
                                       string st = "Completed";
                                       string col = "Power ON/OFF" + " " + "Status";
                                       string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                                       cmd = new OleDbCommand(queryy, con);
                                       cmd.ExecuteScalar();
                                   }
                                   else if (Convert.ToInt32(check1) * 2 != summary.Rows.Count)
                                   {
                                       string st = "Pending";
                                       string col ="Power ON/OFF" + " " + "Status";
                                       string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                                       cmd = new OleDbCommand(queryy, con);
                                       cmd.ExecuteScalar();
                                   }
                               }


                                   // tNode = treeView2.Nodes[0].Nodes.Add("Voltage Tamper Profile");
                                 
                           
                           TamperProfiles.Nodes.Add("Power Failure");



                       }

                       ds = new DataSet();
                       sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing8");
                       //  if (ds.Tables["Billing8"].Rows.Count >= 1 && programch==true)
                       if (ds.Tables["Billing8"].Rows.Count >= 1)
                       {

                           // tNode = treeView2.Nodes[0].Nodes.Add("Programmable Parameter");
                       }
                       ds = new DataSet();
                       sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing9");
                       if (ds.Tables["Billing9"].Rows.Count >= 1)
                       {
                           //   LoadSurvey objRpt = new LoadSurvey();
                           //    comboBox1.Items.Add("Self Diagnostic");
                           //   tNode = treeView2.Nodes[0].Nodes.Add("Self Diagnostic");
                       }
                       ds = new DataSet();
                       sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing10");
                       if (ds.Tables["Billing10"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                       {
                           // comboBox1.Items.Add("Transaction Event");
                         //  tNode = treeView2.Nodes[0].Nodes.Add("Transaction Event");

                               // tNode = treeView2.Nodes[0].Nodes.Add("Voltage Tamper Profile");
                               TamperProfiles.Nodes.Add("Transaction Event");

                       }



                       ds = new DataSet();
                       sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing5");
                       if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
                       {
                           string dbQuery = "DELETE * FROM Voltage_tamp";
                           cmd = new OleDbCommand(dbQuery, con);
                           cmd.ExecuteNonQuery();
                           DataSet ds1 = new DataSet();
                           dtt1 = new DataTable();

                           string[] y = new string[12] { "Earth", "Current Reverse", "Over Current", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral Missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
                           
                           int yy = 0;
                           int sr = 1;
                           
                           dbQuery = "DELETE * FROM occurTemper_statusSort";
                           cmd = new OleDbCommand(dbQuery, con);
                           cmd.ExecuteNonQuery();
                           int occtamp = 1;

                           // int BillIndex;
                           while (yy < y.Length)
                           {
                               dtt1 = new DataTable();
                               string IndexValue = "Select Max(Temper_index) from Voltage_tamp";
                               //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                               OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                               DataTable tempdtt1 = new DataTable();
                               tempdaa1.Fill(tempdtt1);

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
                               ///summary

                               // string sql11 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                               string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";

                               da = new OleDbDataAdapter(sql11, con);
                               da.Fill(dtt1);
                               string occrtc = "";
                               string resrtc = "";
                               string du = "";
                               string day = "";
                               string hourr = "";
                               string minytt = "";
                               string secc = "";
                               Int64 occsec = 0;
                               Int64 ressec = 0;
                               for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                               {

                                   if (dtt1.Rows[ii][1].ToString() == "Occurrence")
                                   {
                                       occrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                       occsec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                       if (resrtc != "" && resrtc.Length == 19)
                                       {
                                           TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                           du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";

                                       }
                                       else if (resrtc != "" && resrtc.Length == 16)
                                       {
                                           TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                           du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";

                                       }
                                       if (dtt1.Rows.Count > ii + 1)
                                       {
                                           IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                           //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           sr++;
                                           BillIndex++;
                                       }
                                       else
                                       {
                                           string InValue = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occtamp + "," + checkindbill1.ToString() + ")";
                                           cmd = new OleDbCommand(InValue, con);
                                           cmd.ExecuteScalar();
                                           IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occtamp + ")";
                                           //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                           cmd = new OleDbCommand(IndexValue, con);
                                           cmd.ExecuteScalar();
                                           occtamp++;
                                       }

                                       du = "";

                                   }
                                   else if (dtt1.Rows[ii][1].ToString() == "Restoration")
                                   {
                                       resrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                       ressec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                       if (occrtc != "" && occrtc.Length == 19)
                                       {
                                           TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                           du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";
                                       }
                                       else if (occrtc != "" && occrtc.Length == 16)
                                       {
                                           TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                           du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                           day = "";
                                           hourr = "";
                                           minytt = "";
                                           secc = "";
                                           occrtc = "";
                                           resrtc = "";
                                       }

                                       IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();
                                       IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                       //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                       cmd = new OleDbCommand(IndexValue, con);
                                       cmd.ExecuteScalar();
                                       BillIndex++;
                                       du = "";
                                       //    sr++;
                                   }


                               }
                               yy++;
                           }
                           dtt1 = new DataTable();
                           sql1 = "SELECT * FROM occurTemper_statusSort WHERE [Index] = " + checkindbill1 + "";
                           da = new OleDbDataAdapter(sql1, con);
                           da.Fill(dtt1);
                           for (Int32 i = 0; i < dtt1.Rows.Count; i++)
                           {

                               string IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[i]["Index"].ToString() + ")";
                               cmd = new OleDbCommand(IndexValue, con);
                               cmd.ExecuteScalar();
                               IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[i]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[i]["Event_Status"].ToString() + "'),[Duration]=('" + dtt1.Rows[i]["Duration"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[i]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[i]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[i]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[i]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[i]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[i]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[i]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[i]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[i]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[i]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[i]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[i]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh(I)]=('" + dtt1.Rows[i]["Cumulative Energy kWh(I)"].ToString() + "'),[Cumulative Energy kWh(E)]=('" + dtt1.Rows[i]["Cumulative Energy kWh(E)"].ToString() + "'),[Cumulative Energy kVAh(I)]=('" + dtt1.Rows[i]["Cumulative Energy kVAh(I)"].ToString() + "'),[Cumulative Energy kVAh(E)]=('" + dtt1.Rows[i]["Cumulative Energy kVAh(E)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[i]["Signed Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[i]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                               cmd = new OleDbCommand(IndexValue, con);
                               cmd.ExecuteScalar();
                               BillIndex++;
                               sr++;
                           }
                           yy = 0;
                           while (yy < y.Length)
                           {
                               string sql111 = "SELECT [Event Type],[Event_Status],[Duration],[Event_Code] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'";
                               DataTable summary = new DataTable();
                               da = new OleDbDataAdapter(sql111, con);
                               da.Fill(summary);
                               int tampcntoccur = 0;
                               int tampcntrestore = 0;
                               string duu = "";
                               if (summary.Rows.Count >= 1)
                               {
                                   string cl = y[yy] + " " + "Count";
                                   string qy = "Select [" + cl + "] from Temper_Summary WHERE [Index]=(" + checkindbill1 + ")";

                                   cmd1 = new OleDbCommand(qy, con);
                                   string check1 = (cmd1.ExecuteScalar().ToString());
                                   if (Convert.ToInt32(check1) * 2 == summary.Rows.Count)
                                   {
                                       string st = "Completed";
                                       string col = y[yy] + " " + "Status";
                                       string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                                       cmd = new OleDbCommand(queryy, con);
                                       cmd.ExecuteScalar();
                                   }
                                   else if (Convert.ToInt32(check1) * 2 != summary.Rows.Count)
                                   {
                                       string st = "Pending";
                                       string col = y[yy] + " " + "Status";
                                       string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                                       cmd = new OleDbCommand(queryy, con);
                                       cmd.ExecuteScalar();
                                   }
                               }
                               yy++;
                           }

                               // tNode = treeView2.Nodes[0].Nodes.Add("Voltage Tamper Profile");
                              TamperProfiles.Nodes.Add("Other Tamper Profile");

                        //   tNode = treeView2.Nodes[0].Nodes.Add("Other Tamper Profile");
                       }

                       ds = new DataSet();
                       sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing5");
                       if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables["Billing5"].Rows[0][4].ToString() != "")
                       {


                           tNode = treeView2.Nodes[0].Nodes.Add("NONROLLOVER TAMPER Profile");


                       }
                       ds = new DataSet();
                       sql1 = "SELECT * FROM Temper_Summary WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing5");
                       if (ds.Tables["Billing5"].Rows.Count >= 1)
                       {
                           tNode = treeView2.Nodes[0].Nodes.Add("Tamper_Summary");
                       }
                       ds = new DataSet();
                       sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing11");
                       if (ds.Tables["Billing11"].Rows.Count >= 1)
                       {
                           //  comboBox1.Items.Add("Active TOD Zone");
                           tNode = treeView2.Nodes[0].Nodes.Add("TOD_Tarrif");
                       }

                       ds = new DataSet();
                       sql1 = "SELECT * FROM Active_TODzones WHERE [Index] = " + checkindbill1 + "";
                       da = new OleDbDataAdapter(sql1, con);
                       da.Fill(ds, "Billing12");
                       if (ds.Tables["Billing12"].Rows.Count >= 1)
                       {
                           // comboBox1.Items.Add("Passive TOD Zone");
                           //   tNode = treeView2.Nodes[0].Nodes.Add("Active TOD Zone");
                       }
                       //ds = new DataSet();
                       //sql1 = "SELECT * FROM Active_Season WHERE [Index] = " + checkindbill1 + "";
                       //da = new OleDbDataAdapter(sql1, con);
                       //da.Fill(ds, "Billing13");
                       //if (ds.Tables["Billing13"].Rows.Count >= 1)
                       //{

                       //    tNode = treeView2.Nodes[0].Nodes.Add("Active Season");

                       //}
                       //ds = new DataSet();
                       //sql1 = "SELECT * FROM passive_Season WHERE [Index] = " + checkindbill1 + "";
                       //da = new OleDbDataAdapter(sql1, con);
                       //da.Fill(ds, "Billing14");
                       //if (ds.Tables["Billing14"].Rows.Count >= 1)
                       //{
                       //   // comboBox1.Items.Add("Passive Season");
                       //    tNode = treeView2.Nodes[0].Nodes.Add("Passive Season");
                       //}
                       //con.Close();
                   }
                   con.Close();

               }
           }



//        private void treeView1_NodeMouseDoubleClick(object sender, TreeNodeMouseClickEventArgs e)
//           {

         
//               if (con.State == ConnectionState.Closed)
//                   con.Open();

//             //  DataSet dss = new DataSet();
//             //  string bill = "4";
//             //  string sqllj = "SELECT * FROM LoadSuervay WHERE [Index] = " + bill + "";
//             ////  string sqllj = "SELECT * FROM GeneralTbl WHERE [Index] = " + bill + "";
//             //  OleDbDataAdapter aa = new OleDbDataAdapter(sqllj, con);
//             //  aa.Fill(dss, "GeneralTbl_Profile_Period");
//             //  string pro_intt = dss.Tables["GeneralTbl_Profile_Period"].Rows[0][3].ToString();

//               tamperss = false;
//            if (treeView2.Nodes.Count == 0)
//            {
//                TreeNode newNode = new TreeNode("...Reports");
//                treeView2.Nodes.Add(newNode);
//            }
//            treeView2.Nodes[0].Nodes.Clear();
     
//            treeView3.Nodes[0].Nodes.Clear();
//            string sql1 = "";
//            DataSet ds = new DataSet();
//            string checkindbill1 = "";
//            string mtr = "";

          
//           // TreeNode tNode;
//           // con.Open();
//            string minvolt;
//            //////////******************Instantaneous_Profile///////////////////////////////////
          
//                //sql1 = "SELECT MinVolatge FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
//                //da = new OleDbDataAdapter(sql1, con);
//                //da.Fill(ds, "Billing1");
//                sql1 = "";
//                if (treeView1.SelectedNode != null)
//                {
//                    string g = (treeView1.SelectedNode.Text.ToString());
//                   // string g = (treeView1.SelectedNode.Text.Substring(2, treeView1.SelectedNode.Text.Length-2).ToString());
//                    if (g.Length < 7)
//                    {
//                        mtr = g.Substring(0, 6);
//                        gg = g.Substring(7, 14);
//                    }
//                    else
//                    {
//                        string[] hh = new string[0];
//                        string[] ar = new string[1] { " " };

//                        hh = g.Split(' ', '\r');
//                        mtr = hh[0];
//                        if (hh.Length > 2)
//                        {
//                            if (hh[2] == "")
//                            {
//                                gg = hh[1] + "  " + hh[3];
//                            }
//                            else
//                            {
//                                gg = hh[1] + " " + hh[2];
//                            }
//                        }
//                        else
//                        {
//                            if (hh[1] == "")
//                            {

//                            }
//                        }
//                    }
//                }

//                try
//                {
//                    if (con.State == ConnectionState.Closed)
//                        con.Open();
//                ds = new DataSet();
//                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
//                OleDbCommand cmd1 = new OleDbCommand(query, con);
//                checkindbill1 = (cmd1.ExecuteScalar().ToString());

//                sql1 = "SELECT * FROM Install WHERE [Index] = " + checkindbill1 + "";
//                da = new OleDbDataAdapter(sql1, con);
//                da.Fill(ds, "Instt");

//                if (ds.Tables["Instt"].Rows.Count >= 1) //&& ds.Tables[1].Rows[0][1].ToString() != "")
//                {
//                    treeView2.Nodes[0].Nodes.Add("Instantaneous Profile");
//                }
//            }
                
//            catch
//            {
//            }
//            con.Close();



//            //try
//            //{
//            //    if (con.State == ConnectionState.Closed)
//            //        con.Open();
//            //    ds = new DataSet();
//            //    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
//            //    OleDbCommand cmd1 = new OleDbCommand(query, con);
//            //    checkindbill1 = (cmd1.ExecuteScalar().ToString());

//            //    sql1 = "SELECT * FROM Billing_Profile_upp WHERE [Index] = " + checkindbill1 + "";
//            //    da = new OleDbDataAdapter(sql1, con);
//            //    da.Fill(ds, "Billing");

                 

//            //    if (ds.Tables["Billing"].Rows.Count >= 1) //&& ds.Tables[1].Rows[0][1].ToString() != "")
//            //    {
//            //        treeView2.Nodes[0].Nodes.Add("Billing Profile");
//            //    }
//            //}

//            //catch
//            //{
//            //}
//            //con.Close();
////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
////////////******************Block_Load////& Block_load_Profile///////////////////////////////////

//            try
//            {
//                if (con.State == ConnectionState.Closed)
//                    con.Open();
//                sql1 = "";
//                ds = new DataSet();
//                sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
//                da = new OleDbDataAdapter(sql1, con);
//                da.Fill(ds, "Billing3");


//                //string sqll = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
//                //OleDbDataAdapter daa = new OleDbDataAdapter(sqll, con);
//                //daa.Fill(ds, "GeneralTbl_Profile_Period");
//                //string pro_int = ds.Tables["GeneralTbl_Profile_Period"].Rows[0]["Demand Period"].ToString();
//                //if (pro_int == "15")
//                //{
//                //    multip = 4;
//                //}
//                //else if (pro_int == "30")
//                //{
//                //    multip = 2;
//                //}
//                //string sql14 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
//                //daa = new OleDbDataAdapter(sql14, con);
//                //daa.Fill(ds, "ldsy_data");
//                //Int32 temp_index = int.Parse(ds.Tables["ldsy_data"].Rows[0]["LS_Index"].ToString());
//                //for (int count = 0; count < ds.Tables["ldsy_data"].Rows.Count; count++)
//                //{
//                //    kwh = "";
//                //    kvah = "";
//                //    kwh = ((decimal.Parse(ds.Tables["ldsy_data"].Rows[count][0].ToString()) * multip)).ToString();
//                //    kvah = ((decimal.Parse(ds.Tables["ldsy_data"].Rows[count][1].ToString()) * multip)).ToString();
//                //    string query12 = "UPDATE LoadSuervay SET [Block_Kwh_Mul_IP]=('" + kwh + "') , [Block_Kvah_mUL_ip]=('" + kvah + "') WHERE [Index]=(" + checkindbill1 + ") and [LS_Index]=(" + temp_index + ")  ";
//                //    cmd = new OleDbCommand(query12, con);
//                //    cmd.ExecuteScalar();
//                //    temp_index++;
//                //}


//                if (ds.Tables["Billing3"].Rows.Count >= 1 && ds.Tables[0].Rows[0]["Real Time Clock (Date and Time)"].ToString() != "")
//                {
//                    newNode3 = treeView2.Nodes[0].Nodes.Add("Block Load");
//                    newNode3.Nodes.Add("Block Load Profile");
//                    newNode3.Nodes.Add("Block Load Profile(Demand)");
//                }
//            }
//            catch (Exception o)
//            {
//            }
//            con.Close();
////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
////////////******************Dayload_Profile/////////////////////////////////////////////////////////////////////////////////////
//            try
//            {
//                if (con.State == ConnectionState.Closed)
//                    con.Open();
//                string sql12 = "SELECT * FROM Day_Load_Profile_up WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
//                da = new OleDbDataAdapter(sql12, con);
//                da.Fill(ds, "Billing12");
//                string hf = "Select Min(LS_Index) FROM Day_Load_Profile_up WHERE [Index] = " + checkindbill1 + "";
//                OleDbCommand cmd113 = new OleDbCommand(hf, con);
//                Int32 bill12 = Int32.Parse((cmd113.ExecuteScalar().ToString()));
//                int Rnum;
//                int Cnum;
//                string dbQuery1 = "DELETE * FROM Day_Load_Profile";
//                cmd = new OleDbCommand(dbQuery1, con);
//                cmd.ExecuteNonQuery();
//                string IndexValue1 = "Select Max(LS_Index) from Day_Load_Profile";
//                //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
//                OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
//                DataTable tempdtt11 = new DataTable();
//                tempdaa11.Fill(tempdtt11);
//                int BillIndex1;
//                if (tempdtt11.Rows[0][0].ToString() != "")
//                {
//                    int[] localIndexArray = new int[tempdtt11.Rows.Count];
//                    for (int b = 0; b < tempdtt11.Rows.Count; b++)
//                        localIndexArray[b] = Convert.ToInt32(tempdtt11.Rows[b][0]);

//                    BillIndex1 = 1;
//                    if (localIndexArray.Length > 0)
//                    {
//                        Array.Sort(localIndexArray);
//                        BillIndex1 = localIndexArray[localIndexArray.Length - 1] + 1;
//                    }
//                }
//                else
//                {
//                    BillIndex1 = 1;
//                }
               
//                for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
//                {
//                    string IndexValue = "INSERT INTO Day_Load_Profile ([LS_Index],[Index]) VALUES(" + bill12 + "," + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";
//                    cmd = new OleDbCommand(IndexValue, con);
//                    cmd.ExecuteScalar();

//                    for (Cnum = 0; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
//                    {
//                        string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
//                        if (name != "Timesec" && name != "LSPOH" && name != "LS_Index" && name != "Index")
//                        {
//                            IndexValue = "UPDATE  Day_Load_Profile SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [LS_Index] = (" + bill12 + ")";
//                            cmd = new OleDbCommand(IndexValue, con);
//                            cmd.ExecuteScalar();
//                        }
//                    }

//                    bill12++;
//                }
//                con.Close();
//            }
//            catch (Exception o)
//            {

//            }
//            try
//            {
                
//                sql1 = "";
//                ds = new DataSet();
//                 sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
//                da = new OleDbDataAdapter(sql1, con);
//                da.Fill(ds, "Billing2");
//                if (ds.Tables["Billing2"].Rows.Count >= 1)
//                {
//                    treeView2.Nodes[0].Nodes.Add("Daily Load Profile");
//                }
//            }
//            catch
//            {
//            }
//            con.Close();
//            ////////////////********"Daily Load Profile(Consumption)"//////////////
//            try
//            {
//                if (con.State == ConnectionState.Closed)
//                    con.Open();
//                sql1 = "";
//                ds = new DataSet();
//                sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
//                da = new OleDbDataAdapter(sql1, con);
//                da.Fill(ds, "Billing2");

//                string kwhh = "";
//                string kvahh = "";
//                string kwhh_export = "";
//                string kvahh_export = "";
//                string day = "";
//                string month = "";
//                string year = "";
//                if (ds.Tables["Billing2"].Rows.Count >= 1)
//                {
//                    for (int i = 0; i < ds.Tables["Billing2"].Rows.Count; i++)
//                    {
//                        string date = ds.Tables["Billing2"].Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0,10);
//                        TimeSpan tt = new DateTime(Convert.ToInt32(date.Substring(6, 4)), Convert.ToInt32(date.Substring(3, 2)), Convert.ToInt32(date.Substring(0, 2)), 0, 0, 0) - new DateTime(2000, 1, 1, 0, 0, 0);
//                        Int32 seconds = (Int32)(tt.TotalSeconds) - 86400;

//                        DateTime date3, date2;
//                        date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
//                        date2 = date2.AddSeconds(seconds);
//                        string lastdate = date2.ToShortDateString();
//                        lastdate = lastdate.Replace('-', '/');
                      
//                        if (i>= 0 && i < ds.Tables["Billing2"].Rows.Count)
//                        {
//                            if (i != ds.Tables["Billing2"].Rows.Count - 1)
//                            {
//                                //kwhh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kWh"].ToString())).ToString();
//                                //kvahh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kVAh"].ToString())).ToString();
//                                //kwhh_export = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kWh"].ToString())).ToString();
//                                //kvahh_export = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kVAh"].ToString())).ToString();
//                                kwhh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh(I)"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kWh(I)"].ToString())).ToString();
//                                kvahh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh(I)"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kVAh(I)"].ToString())).ToString();
//                                kwhh_export = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh(E)"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kWh(E)"].ToString())).ToString();
//                                kvahh_export = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh(E)"].ToString()) - decimal.Parse(ds.Tables["Billing2"].Rows[i + 1]["Cumulative Energy kVAh(E)"].ToString())).ToString();
//                            }
//                            else
//                            {
//                                //kwhh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh"].ToString())).ToString();
//                                //kvahh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh"].ToString())).ToString();
//                                kwhh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh(I)"].ToString())).ToString();
//                                kvahh = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh(I)"].ToString())).ToString();
//                                kwhh_export = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kWh(E)"].ToString())).ToString();
//                                kvahh_export = (decimal.Parse(ds.Tables["Billing2"].Rows[i]["Cumulative Energy kVAh(E)"].ToString())).ToString();
//                            }
//                            }
//                        //Block Kwh
//                       // string sql111 = "Select [kWh-I] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [DATEONLY]=('" + lastdate + "')";
//                       // OleDbDataAdapter da2 = new OleDbDataAdapter(sql111, con);
//                       // da2.Fill(ds, "ldsytbl_kwh-I");

//                       // for (int iv = 0; iv < ds.Tables["ldsytbl_kwh-I"].Rows.Count; iv++)
//                       // {
//                       //     Array.Resize(ref arr_kwh, arr_kwh.Length + 1);
//                       //     arr_kwh[arr_kwh.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kwh"].Rows[iv][0].ToString());
//                       // }
//                       // Array.Sort(arr_kwh);
//                       // ds.Tables["ldsytbl_kwh"].Clear();
//                       // string maxkwh = "";
//                       // if (arr_kwh.Length == 0)
//                       // {
//                       //     maxkwh = "N/A";
//                       // }
//                       // else
//                       // {
//                       // maxkwh = (arr_kwh[arr_kwh.Length - 1]).ToString();
//                       // }



//                       //sql111 = "Select [kWh-E] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [DATEONLY]=('" + lastdate + "')";
//                       //da2 = new OleDbDataAdapter(sql111, con);
//                       // da2.Fill(ds, "ldsytbl_kwh-E");

//                       // for (int iv = 0; iv < ds.Tables["ldsytbl_kwh-E"].Rows.Count; iv++)
//                       // {
//                       //     Array.Resize(ref arr_kwh_ex, arr_kwh_ex.Length + 1);
//                       //     arr_kwh_ex[arr_kwh_ex.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kwh-E"].Rows[iv][0].ToString());
//                       // }
//                       // Array.Sort(arr_kwh_ex);
//                       // ds.Tables["ldsytbl_kwh-E"].Clear();
//                       // string maxkwh_ex = "";
//                       // if (arr_kwh.Length == 0)
//                       // {
//                       //     maxkwh_ex = "N/A";
//                       // }
//                       // else
//                       // {
//                       //     maxkwh_ex = (arr_kwh_ex[arr_kwh_ex.Length - 1]).ToString();
//                       // }

//                       // string sql12 = "Select [kVAh-I] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [DATEONLY]=('" + lastdate + "')";
//                       // OleDbDataAdapter da12 = new OleDbDataAdapter(sql12, con);
//                       // da12.Fill(ds, "ldsytbl_kvah");
//                       // for (int ii = 0; ii < ds.Tables["ldsytbl_kvah"].Rows.Count; ii++)
//                       // {
//                       //     Array.Resize(ref arr_kvah, arr_kvah.Length + 1);
//                       //     arr_kvah[arr_kvah.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kvah"].Rows[ii][0].ToString());
//                       // }
//                       // Array.Sort(arr_kvah);
//                       // string maxkvah = "";
//                       // if (arr_kvah.Length == 0)
//                       // {
//                       //     maxkvah = "N/A";
//                       // }
//                       // else
//                       // {
//                       //     maxkvah = (arr_kvah[arr_kvah.Length - 1]).ToString();
//                       // }
                       
//                       // ds.Tables["ldsytbl_kvah"].Clear();



//                       // sql12 = "Select [kVAh-E] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [DATEONLY]=('" + lastdate + "')";
//                       // da12 = new OleDbDataAdapter(sql12, con);
//                       // da12.Fill(ds, "ldsytbl_kvah_ex");
//                       // for (int ii = 0; ii < ds.Tables["ldsytbl_kvah_ex"].Rows.Count; ii++)
//                       // {
//                       //     Array.Resize(ref arr_kvah_ex, arr_kvah_ex.Length + 1);
//                       //     arr_kvah_ex[arr_kvah_ex.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kvah_ex"].Rows[ii][0].ToString());
//                       // }
//                       // Array.Sort(arr_kvah_ex);
//                       //  string  maxkvah_ex = "";
//                       // if (arr_kvah_ex.Length == 0)
//                       // {
//                       //     maxkvah_ex = "N/A";
//                       // }
//                       // else
//                       // {
//                       //     maxkvah_ex = (arr_kvah_ex[arr_kvah_ex.Length - 1]).ToString();
//                       // }

//                       // ds.Tables["ldsytbl_kvah_ex"].Clear();


//                       // string IndexValue11 = "Select [Profile Period] from GeneralTbl WHERE [Index]=(" + checkindbill1 + ")";
//                       // OleDbCommand cd1 = new OleDbCommand(IndexValue11, con);
//                       // string min = (cd1.ExecuteScalar().ToString());
//                       // if (min != "" && maxkwh != "N/A" && maxkvah != "N/A" && maxkwh_ex != "N/A" && maxkvah_ex != "N/A")
//                       // {
//                       //     if (min == "15")
//                       //     {
//                       //         maxkwh = (decimal.Parse(maxkwh) * 4).ToString();
//                       //         maxkwh_ex = (decimal.Parse(maxkwh_ex) * 4).ToString();
//                       //         maxkvah = (decimal.Parse(maxkvah) * 4).ToString();
//                       //         maxkvah_ex = (decimal.Parse(maxkvah_ex) * 4).ToString();
//                       //     }
//                       //     else if (min == "30")
//                       //     {
//                       //         maxkwh = (decimal.Parse(maxkwh) * 2).ToString();
//                       //         maxkwh_ex = (decimal.Parse(maxkwh_ex) * 2).ToString();
//                       //         maxkvah = (decimal.Parse(maxkvah) * 2).ToString();
//                       //         maxkvah_ex = (decimal.Parse(maxkvah_ex) * 2).ToString();
//                       //     }
//                       //     else if (min == "60")
//                       //     {
//                       //         maxkwh = (decimal.Parse(maxkwh) * 1).ToString();
//                       //         maxkwh_ex = (decimal.Parse(maxkwh_ex) * 1).ToString();
//                       //         maxkvah = (decimal.Parse(maxkvah) * 1).ToString();
//                       //         maxkvah_ex = (decimal.Parse(maxkvah_ex) * 1).ToString();
//                       //     }
//                       // }
//                       // if (maxkwh == "0" || maxkwh == "0.00")
//                       // {
//                       //     maxkwh = "-.--";
//                       // }
//                       // if (maxkvah == "0" || maxkvah == "0.00")
//                       // {
//                       //     maxkvah = "-.--";
//                       // }
//                       // if (maxkwh_ex == "0" || maxkwh_ex == "0.00")
//                       // {
//                       //     maxkwh_ex = "-.--";
//                       // }
//                       // if (maxkvah_ex == "0" || maxkvah_ex == "0.00")
//                       // {
//                       //     maxkvah_ex = "-.--";
//                       // }
                       
//                        //date = day + "/" + month + "/" + year;
//                        date = date + " 00:00:00";
//                      //  string sql = "UPDATE Day_Load_Profile SET [Maxkwh] =('" + maxkwh + "'), [Maxkvah] =('" + maxkvah + "'), [Consumption_kWh] =('" + kwhh + "'), [Maxkvah_ex] =('" + maxkvah_ex + "'), [Consumption_kVAh] =('" + kvahh + "'), [Maxkwh_ex] =('" + maxkvah_ex + "') WHERE [Index]=(" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + date + "')";
//                        string sql = "UPDATE Day_Load_Profile SET [Consumption_kWh] =('" + kwhh + "'),[Consumption_kVAh] =('" + kvahh + "'),[Consumption_kWh(E)] =('" + kwhh_export + "'),[Consumption_kVAh(E)] =('" + kvahh_export + "') WHERE [Index]=(" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + date + "')";
//                        OleDbCommand cmmd = new OleDbCommand(sql, con);
//                        cmmd.ExecuteScalar();
//                        //maxkwh = "";
//                        //maxkvah = "";
//                        arr_kwh = new decimal[0];
//                        arr_kvah = new decimal[0];
//                    }
//                    treeView2.Nodes[0].Nodes.Add("Daily Load Profile(Consumption)");
//                }
//            }
//            catch(Exception o)
//            {
//            }
//            con.Close();


//            ///////////////*****************Load Survey Derived Report///////////////////////
//            try
//            {
//                if (ds.Tables["Billing2"].Rows.Count >= 1)
//                {
//                    if (con.State == ConnectionState.Closed)
//                        con.Open();


//                    for (int i = 0; i < ds.Tables["Billing2"].Rows.Count; i++)
//                    {
//                        string date = ds.Tables["Billing2"].Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0, 10);
//                        TimeSpan tt = new DateTime(Convert.ToInt32(date.Substring(6, 4)), Convert.ToInt32(date.Substring(3, 2)), Convert.ToInt32(date.Substring(0, 2)), 0, 0, 0) - new DateTime(2000, 1, 1, 0, 0, 0);
//                        Int32 seconds = (Int32)(tt.TotalSeconds) - 86400;

//                        DateTime date3, date2;
//                        date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
//                        date2 = date2.AddSeconds(seconds);
//                        string lastdate = date2.ToShortDateString();
//                        lastdate = lastdate.Replace('-', '/');


//                        string sql111 = "Select [Block KwhI] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + lastdate + "')";
//                        OleDbDataAdapter da2 = new OleDbDataAdapter(sql111, con);
//                        da2.Fill(ds, "ldsytbl_kwh-I");

//                        for (int iv = 0; iv < ds.Tables["ldsytbl_kwh-I"].Rows.Count; iv++)
//                        {
//                            Array.Resize(ref arr_kwh, arr_kwh.Length + 1);
//                            arr_kwh[arr_kwh.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kwh-I"].Rows[iv][0].ToString());
//                        }
//                        Array.Sort(arr_kwh);
//                        ds.Tables["ldsytbl_kwh-I"].Clear();
//                        string maxkwh = "";
//                        if (arr_kwh.Length == 0)
//                        {
//                            maxkwh = "N/A";
//                        }
//                        else
//                        {
//                            maxkwh = (arr_kwh[arr_kwh.Length - 1]).ToString();
//                        }
//                        sql111 = "Select [Block KwhE] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + lastdate + "')";
//                        da2 = new OleDbDataAdapter(sql111, con);
//                        da2.Fill(ds, "ldsytbl_kwh-E");

//                        for (int iv = 0; iv < ds.Tables["ldsytbl_kwh-E"].Rows.Count; iv++)
//                        {
//                            Array.Resize(ref arr_kwh_ex, arr_kwh_ex.Length + 1);
//                            arr_kwh_ex[arr_kwh_ex.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kwh-E"].Rows[iv][0].ToString());
//                        }
//                        Array.Sort(arr_kwh_ex);
//                        ds.Tables["ldsytbl_kwh-E"].Clear();
//                        string maxkwh_ex = "";
//                        if (arr_kwh.Length == 0)
//                        {
//                            maxkwh_ex = "N/A";
//                        }
//                        else
//                        {
//                            maxkwh_ex = (arr_kwh_ex[arr_kwh_ex.Length - 1]).ToString();
//                        }

//                        string sql12 = "Select [Block KvahI] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + lastdate + "')";
//                        OleDbDataAdapter da12 = new OleDbDataAdapter(sql12, con);
//                        da12.Fill(ds, "ldsytbl_kvah");
//                        for (int ii = 0; ii < ds.Tables["ldsytbl_kvah"].Rows.Count; ii++)
//                        {
//                            Array.Resize(ref arr_kvah, arr_kvah.Length + 1);
//                            arr_kvah[arr_kvah.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kvah"].Rows[ii][0].ToString());
//                        }
//                        Array.Sort(arr_kvah);
//                        string maxkvah = "";
//                        if (arr_kvah.Length == 0)
//                        {
//                            maxkvah = "N/A";
//                        }
//                        else
//                        {
//                            maxkvah = (arr_kvah[arr_kvah.Length - 1]).ToString();
//                        }

//                        ds.Tables["ldsytbl_kvah"].Clear();



//                        sql12 = "Select [BlockKvahE] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + lastdate + "')";
//                        da12 = new OleDbDataAdapter(sql12, con);
//                        da12.Fill(ds, "ldsytbl_kvah_ex");
//                        for (int ii = 0; ii < ds.Tables["ldsytbl_kvah_ex"].Rows.Count; ii++)
//                        {
//                            Array.Resize(ref arr_kvah_ex, arr_kvah_ex.Length + 1);
//                            arr_kvah_ex[arr_kvah_ex.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kvah_ex"].Rows[ii][0].ToString());
//                        }
//                        Array.Sort(arr_kvah_ex);
//                        string maxkvah_ex = "";
//                        if (arr_kvah_ex.Length == 0)
//                        {
//                            maxkvah_ex = "N/A";
//                        }
//                        else
//                        {
//                            maxkvah_ex = (arr_kvah_ex[arr_kvah_ex.Length - 1]).ToString();
//                        }

//                        ds.Tables["ldsytbl_kvah_ex"].Clear();


//                        string IndexValue11 = "Select [Profile Period] from GeneralTbl WHERE [Index]=(" + checkindbill1 + ")";
//                        OleDbCommand cd1 = new OleDbCommand(IndexValue11, con);
//                        string min = (cd1.ExecuteScalar().ToString());
//                        if (min != "" && maxkwh != "N/A" && maxkvah != "N/A" && maxkwh_ex != "N/A" && maxkvah_ex != "N/A")
//                        {
//                            if (min == "15")
//                            {
//                                maxkwh = (decimal.Parse(maxkwh) * 4).ToString();
//                                maxkwh_ex = (decimal.Parse(maxkwh_ex) * 4).ToString();
//                                maxkvah = (decimal.Parse(maxkvah) * 4).ToString();
//                                maxkvah_ex = (decimal.Parse(maxkvah_ex) * 4).ToString();
//                            }
//                            else if (min == "30")
//                            {
//                                maxkwh = (decimal.Parse(maxkwh) * 2).ToString();
//                                maxkwh_ex = (decimal.Parse(maxkwh_ex) * 2).ToString();
//                                maxkvah = (decimal.Parse(maxkvah) * 2).ToString();
//                                maxkvah_ex = (decimal.Parse(maxkvah_ex) * 2).ToString();
//                            }
//                            else if (min == "60")
//                            {
//                                maxkwh = (decimal.Parse(maxkwh) * 1).ToString();
//                                maxkwh_ex = (decimal.Parse(maxkwh_ex) * 1).ToString();
//                                maxkvah = (decimal.Parse(maxkvah) * 1).ToString();
//                                maxkvah_ex = (decimal.Parse(maxkvah_ex) * 1).ToString();
//                            }
//                        }
//                        if (maxkwh == "0" || maxkwh == "0.00")
//                        {
//                            maxkwh = "-.--";
//                        }
//                        if (maxkvah == "0" || maxkvah == "0.00")
//                        {
//                            maxkvah = "-.--";
//                        }
//                        if (maxkwh_ex == "0" || maxkwh_ex == "0.00")
//                        {
//                            maxkwh_ex = "-.--";
//                        }
//                        if (maxkvah_ex == "0" || maxkvah_ex == "0.00")
//                        {
//                            maxkvah_ex = "-.--";
//                        }
//                        date = date + " 00:00:00";
//                        string sql = "UPDATE Day_Load_Profile SET [Maxkwh] =('" + maxkwh + "'),[Maxkvah] =('" + maxkvah + "'),[Maxkwhexport] =('" + maxkwh_ex + "'),[Maxkvahexport] =('" + maxkvah_ex + "') WHERE [Index]=(" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + date + "')";
//                        OleDbCommand cmmd = new OleDbCommand(sql, con);
//                        cmmd.ExecuteScalar();
//                        //maxkwh = "";
//                        //maxkvah = "";
//                        arr_kwh = new decimal[0];
//                        arr_kvah = new decimal[0];
//                        arr_kvah_ex = new decimal[0];
//                        arr_kvah_ex = new decimal[0];
//                    }
//                    treeView2.Nodes[0].Nodes.Add("Derived Report");
//                }
//            }
//            catch
//            {
//            }
//            con.Close();
    
//            /////////////////////////////////////////////////////////////////////////////////


//            ///////////////************************Billing Profile////////////////////////////
            

//            try
//            {
//                if (con.State == ConnectionState.Closed)
//                    con.Open();
//                ds = new DataSet();
//                sql1 = "";
//                sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
//                da = new OleDbDataAdapter(sql1, con);
//                da.Fill(ds, "Billing6");
//                if (ds.Tables["Billing6"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
//                {
//                    string[] arry = new string[13] { "Present", "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12" };
//                    string h = "Select Min(Temp_Index) FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
//                    OleDbCommand cmd11 = new OleDbCommand(h, con);
//                    Int32 bill1 = Int32.Parse((cmd11.ExecuteScalar().ToString()));
//                    int Rnum1;
//                    int Cnum1;
//                    string Query1 = "DELETE * FROM Billing_Profile_sec";
//                    cmd = new OleDbCommand(Query1, con);
//                    cmd.ExecuteNonQuery();
//                    for (Rnum1 = 0; Rnum1 < ds.Tables["Billing6"].Rows.Count; Rnum1++)
//                    {
//                        string IndexValue = "INSERT INTO Billing_Profile_sec ([Temp_Index],[Index],[History]) VALUES(" + bill1 + "," + ds.Tables["Billing6"].Rows[Rnum1][1].ToString() + ",'" + arry[Rnum1].ToString() + "')";
//                        cmd = new OleDbCommand(IndexValue, con);
//                        cmd.ExecuteScalar();
//                        // DataRow dr = dt.NewRow();
//                        for (Cnum1 = 2; Cnum1 < ds.Tables["Billing6"].Columns.Count; Cnum1++)
//                        {
//                            string name = ds.Tables["Billing6"].Columns[Cnum1].ColumnName.ToString();
//                            if (name == "BILLING Date")
//                            {

//                                string yy = ds.Tables["Billing6"].Rows[Rnum1][Cnum1].ToString();
//                                if (yy != "")
//                                {
//                                    if (yy == "00/00/00 00:00:00" || yy == "00/00/0000 00:00:00")
//                                    {
//                                        yy = "01/01/2000 00:00:00";
//                                    }
//                                    DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
//                                    string ggy = "01/01/2000 00:00:00";
//                                    DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
//                                    var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;
//                                    IndexValue = "UPDATE  Billing_Profile_sec SET [Timesec]=('" + diffInSeconds + "') WHERE [Index]=(" + ds.Tables["Billing6"].Rows[Rnum1][1].ToString() + ") and [Temp_Index] = (" + bill1 + ")";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();
//                                }
//                            }
//                            IndexValue = "UPDATE  Billing_Profile_sec SET [" + name + "]=('" + ds.Tables["Billing6"].Rows[Rnum1][Cnum1].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing6"].Rows[Rnum1][1].ToString() + ") and [Temp_Index] = (" + bill1 + ")";
//                            cmd = new OleDbCommand(IndexValue, con);
//                            cmd.ExecuteScalar();

//                            // }
//                        }

//                        bill1++;
//                    }


//                    string sql12 = "SELECT * FROM Billing_Profile_sec WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
//                    da = new OleDbDataAdapter(sql12, con);
//                    da.Fill(ds, "Billing12");
//                    string hf = "Select Min(Temp_Index) FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
//                    OleDbCommand cmd113 = new OleDbCommand(hf, con);
//                    Int32 bill12 = Int32.Parse((cmd113.ExecuteScalar().ToString()));
//                    int Rnum;
//                    int Cnum;
//                    string dbQuery1 = "DELETE * FROM Billing_Profile_up";
//                    cmd = new OleDbCommand(dbQuery1, con);
//                    cmd.ExecuteNonQuery();
//                    string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile_up";
//                    //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
//                    OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
//                    DataTable tempdtt11 = new DataTable();
//                    tempdaa11.Fill(tempdtt11);
//                    int BillIndex1;
//                    if (tempdtt11.Rows[0][0].ToString() != "")
//                    {
//                        int[] localIndexArray = new int[tempdtt11.Rows.Count];
//                        for (int b = 0; b < tempdtt11.Rows.Count; b++)
//                            localIndexArray[b] = Convert.ToInt32(tempdtt11.Rows[b][0]);

//                        BillIndex1 = 1;
//                        if (localIndexArray.Length > 0)
//                        {
//                            Array.Sort(localIndexArray);
//                            BillIndex1 = localIndexArray[localIndexArray.Length - 1] + 1;
//                        }
//                    }
//                    else
//                    {
//                        BillIndex1 = 1;
//                    }
//                    string[] arry1 = new string[4] { "18/07/2017 14:00:00", "18/07/2017 17:00:00", "19/08/2017 00:00:00", "28/05/2018 12:09:00" };
//                    Array.Sort(arry1);
//                    int Billupcol = 78;
//                    bool billupdata = false;
//                    for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
//                    {
                      

//                        for (Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
//                        {
//                            string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
//                            if (name != "History" && name != "Timesec")
//                            {
//                                if (name == "BILLING Date" || name == "BP Average power factor")
//                                {

//                                    string IndexValue = "INSERT INTO Billing_Profile_up ([Temp_Index],[Index],[History]) VALUES(" + bill12 + "," + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ",'" + arry[Rnum].ToString() + "')";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();

//                                    // IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
//                                    IndexValue = "UPDATE  Billing_Profile_up SET [BP Average power factor]=('" + name + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();

//                                    if (name == "BILLING Date")
//                                    {
//                                        IndexValue = "UPDATE  Billing_Profile_up SET [Cumulative Energy kWh]=('" + ds.Tables["Billing12"].Rows[Rnum][2].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                    }

//                                    else if (name == "BP Average power factor")
//                                    {
//                                        IndexValue = "UPDATE  Billing_Profile_up SET [Cumulative Energy kWh]=('" + ds.Tables["Billing12"].Rows[Rnum][4].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();

//                                    }

//                                    bill12++;
//                                }
//                                else if (name == "kWh-I" && bill12 >= 3 || billupdata == true)
//                                {
//                                    string IndexValue = "INSERT INTO Billing_Profile_up ([Temp_Index],[Index],[History]) VALUES(" + bill12 + "," + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ",'" + arry[Rnum].ToString() + "')";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();

//                                    IndexValue = "UPDATE  Billing_Profile_up SET [BP Average power factor]=('" + name + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();

//                                    IndexValue = "UPDATE  Billing_Profile_up SET [Cumulative Energy kWh]=('" + ds.Tables["Billing12"].Rows[Rnum][Billupcol].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();

//                                    bill12++;
//                                    Billupcol++;
//                                    billupdata = true;
//                                }
                               
//                            }
//                        }

//                        bill12++;
//                    }

//                    if (ds.Tables["Billing6"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
//                    {
//                        treeView2.Nodes[0].Nodes.Add("Billing Profile");
//                    }
//                }
//            }
//            catch (Exception o)
//            {
//            }
//            con.Close();
//            //////////////////////////////**Tod***//////////////////////////////////
//            try
//            {
//                if (con.State == ConnectionState.Closed)
//                    con.Open();
//                ds = new DataSet();
//                sql1 = "";
//                sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
//                da = new OleDbDataAdapter(sql1, con);
//                da.Fill(ds, "Billing61");
//                sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
//                // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
//                da = new OleDbDataAdapter(sql1, con);
//                da.Fill(ds, "Billing7");
//                string bd = ds.Tables["Billing61"].Rows[0]["BILLING Date"].ToString();
//                if (ds.Tables["Billing7"].Rows.Count >= 1 && ds.Tables["Billing61"].Rows.Count >= 1 && ds.Tables["Billing61"].Rows[0]["BILLING Date"].ToString() != "")
//                {
//                    treeView2.Nodes[0].Nodes.Add("TOD");
//                }
//            }
//            catch (Exception o)
//            {
//            }
//            con.Close();
///////////////////////////////////////////////////////////////////////////////////////////////
//            ///////////////************************Tamper Profile////////////////////////////
          
//            //////////////////////////////////////////////////////////////////////////////////
//            try
//            {
//                if (con.State == ConnectionState.Closed)
//                    con.Open();
//                // con.Close();
//                string login = "";
//                mtr = "";
//               // string gg = "";
//                string passWd = "";
//                sql1 = "";
//                ds = new DataSet();
//                //comboBox1.Items.Clear();
//                if (treeView1.SelectedNode != null)
//                {
//                    //string g = (treeView1.SelectedNode.Text.ToString());
//                    //if (g.Length < 7)
//                    //{


//                    //    mtr = g.Substring(0, 6);
//                    //    gg = g.Substring(7, 14);

//                    //}
//                    //else
//                    //{
//                    //    string[] hh = new string[0];
//                    //    string[] ar = new string[1] { " " };

//                    //    hh = g.Split(' ', '\r');

//                    //    mtr = hh[0];
//                    //    if (hh.Length > 2)
//                    //    {
//                    //        if (hh[2] == "")
//                    //        {
//                    //            gg = hh[1] + "  " + hh[3];
//                    //        }
//                    //        else
//                    //        {
//                    //            gg = hh[1] + " " + hh[2];
//                    //        }
//                    //    }
//                    //    else
//                    //    {
//                    //        if (hh[1] == "")
//                    //        {

//                    //        }
//                    //    }
//                    //}

//                    //string select_table = "SELECT Location FROM consumer_report where [MeterserialNo] ='" + mtr + "'";
//                    //cmd = new OleDbCommand(select_table, con);
//                    //string ConsumerLocation = (String)cmd.ExecuteScalar();
//                    //string repeat = (String)cmd.ExecuteScalar();
//                    //if (ConsumerLocation == null)
//                    //    //  ConsumerLocation = " BHOPAL";
//                    //    ConsumerLocation = "NA";
//                    //string select_table1 = "SELECT ConsumerID FROM consumer_report where [MeterserialNo] = '" + mtr + "'";
//                    //// string select_table1 = "SELECT ConsumerID FROM consumer_report where MeterserialNo LIKE'" + serialno + "'";
//                    //cmd = new OleDbCommand(select_table1, con);
//                    //string ConsumerId = (String)cmd.ExecuteScalar();
//                    //if (ConsumerId == null)
//                    //    // ConsumerId = "BHOPAL";
//                    //    ConsumerId = "NA";
//                    //select_table1 = "SELECT ConsumerName FROM consumer_report where [MeterserialNo]='" + mtr + "'";
//                    //// string select_table1 = "SELECT ConsumerID FROM consumer_report where MeterserialNo LIKE'" + serialno + "'";
//                    //cmd = new OleDbCommand(select_table1, con);
//                    //string Consumername = (String)cmd.ExecuteScalar();
//                    //if (Consumername == null)
//                    //    // ConsumerId = "BHOPAL";
//                    //    Consumername = "NA";
//                    //if (repeat == null)
//                    //{
//                    //    //string IValue1 = "INSERT INTO consumer_report  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
//                    //    //cmd = new OleDbCommand(IValue1, con);
//                    //    //cmd.ExecuteReader();
//                    //    string select_table11 = "SELECT Location FROM UploadTxtfile where [MeterserialNo] ='" + mtr + "'";
//                    //    cmd = new OleDbCommand(select_table11, con);
//                    //    string ConsumerLocation1 = (String)cmd.ExecuteScalar();
//                    //    string repeat1 = (String)cmd.ExecuteScalar();
//                    //    if (repeat1 == null || repeat1 == "NA")
//                    //    {
//                    //        string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + mtr + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
//                    //        cmd = new OleDbCommand(IValue, con);
//                    //        cmd.ExecuteReader();
//                    //        IValue = "INSERT INTO consumer_report  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + mtr + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
//                    //        cmd = new OleDbCommand(IValue, con);
//                    //        cmd.ExecuteReader();
//                    //    }
//                    //    else
//                    //    {
//                    //        string IValue = "UPDATE UploadTxtfile SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "') ,[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo]='" + mtr + "'";
//                    //        // string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
//                    //        cmd = new OleDbCommand(IValue, con);
//                    //        cmd.ExecuteReader();
//                    //        IValue = "UPDATE consumer_report SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "') ,[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo] ='" + mtr + "'";
//                    //        // string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
//                    //        cmd = new OleDbCommand(IValue, con);
//                    //        cmd.ExecuteReader();
//                    //    }
//                    //    //string vl = "INSERT INTO UploadTxtfile ([MeterserialNo]) VALUES('" + serialno + "')";
//                    //    //cmd = new OleDbCommand(vl, con);
//                    //    //cmd.ExecuteReader();
//                    //}
//                    //else
//                    //{

//                    //    //string IValue12 = "delete * from UploadTxtfile    WHERE MeterserialNo LIKE'" + serialno + "'";     
//                    //    //cmd = new OleDbCommand(IValue12, con);
//                    //    //cmd.ExecuteReader();
//                    //    //IValue12 = "delete * from consumer_report    WHERE MeterserialNo LIKE'" + serialno + "'";          
//                    //    //cmd = new OleDbCommand(IValue12, con);
//                    //    //cmd.ExecuteReader();
//                    //    //string select_table11 = "SELECT Location FROM UploadTxtfile where MeterserialNo LIKE'" + serialno + "'";
//                    //    //cmd = new OleDbCommand(select_table11, con);
//                    //    //string ConsumerLocation1 = (String)cmd.ExecuteScalar();
//                    //    //string repeat1 = (String)cmd.ExecuteScalar();
//                    //    //if (repeat1 == null || repeat1 == "NA")
//                    //    //{
//                    //    //    string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
//                    //    //    cmd = new OleDbCommand(IValue, con);
//                    //    //    cmd.ExecuteReader();
//                    //    //   IValue = "INSERT INTO consumer_report  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
//                    //    //    cmd = new OleDbCommand(IValue, con);
//                    //    //    cmd.ExecuteReader();
//                    //    //}
//                    //    //else
//                    //    //{
//                    //    string IValue = "UPDATE UploadTxtfile SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "'),[ConsumerName] =('" + Consumername + "')   WHERE [MeterserialNo] ='" + mtr + "'";

//                    //    cmd = new OleDbCommand(IValue, con);
//                    //    cmd.ExecuteReader();
//                    //    IValue = "UPDATE consumer_report SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "'),[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo] ='" + mtr + "'";

//                    //    cmd = new OleDbCommand(IValue, con);
//                    //    cmd.ExecuteReader();
//                    //    //   }

//                    //}
//                    bool programch = false;
//                    //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
//                    //OleDbCommand cmd1 = new OleDbCommand(query, con);
//                    //checkindbill1 = (cmd1.ExecuteScalar().ToString());


//                    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
//                    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
//                    da.Fill(ds, "GeneralTbl");

//                   // sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
//                    //sql1 = "SELECT * FROM Instforall WHERE [Index] = " + checkindbill1 + "";                     // Comment by Deepak
//                    //da = new OleDbDataAdapter(sql1, con);
//                    //da.Fill(ds, "Billing1");
//                    if (ds.Tables["GeneralTbl"].Rows.Count >= 1)//&& ds.Tables[0].Rows[0][0].ToString() != ""
//                    {
//                        // comboBox1.Items.Add("Name Plate Details");
//                        treeView2.Nodes[0].Nodes.Add("Name Plate Details");
//                    }
//                }
//            }
//            catch
//            {
//            }
//            con.Close();



//                        //    string qry = "Select Min(LS_Index) FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + "";
//                        //    OleDbCommand c1 = new OleDbCommand(qry, con);
//                        //    Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
//                        //    int Rnumd;
//                        //    int Cnumd;
//                        //    string Q1 = "DELETE * FROM Day_Load_Profile_up";
//                        //    cmd = new OleDbCommand(Q1, con);
//                        //    cmd.ExecuteNonQuery();
//                        //    for (Rnumd = 0; Rnumd < ds.Tables["Billing2"].Rows.Count; Rnumd++)
//                        //    {
//                        //        string IndexValue = "INSERT INTO Day_Load_Profile_up ([LS_Index],[Index]) VALUES(" + billday1 + "," + ds.Tables["Billing2"].Rows[Rnumd][4].ToString() + ")";
//                        //        cmd = new OleDbCommand(IndexValue, con);
//                        //        cmd.ExecuteScalar();

//                        //        for (Cnumd = 0; Cnumd < ds.Tables["Billing2"].Columns.Count; Cnumd++)
//                        //        {
//                        //            string name = ds.Tables["Billing2"].Columns[Cnumd].ColumnName.ToString();
//                        //            if (name == "Real Time Clock (Date and Time)")
//                        //            {

//                        //                string yy = ds.Tables["Billing2"].Rows[Rnumd][Cnumd].ToString();
//                        //                DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
//                        //                string ggy = "01/01/2000 00:00:00";
//                        //                DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
//                        //                var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;
//                        //                IndexValue = "UPDATE  Day_Load_Profile_up SET [Timesec]=('" + diffInSeconds + "') WHERE [Index]=(" + ds.Tables["Billing2"].Rows[Rnumd][4].ToString() + ") and [LS_Index] = (" + billday1 + ")";
//                        //                cmd = new OleDbCommand(IndexValue, con);
//                        //                cmd.ExecuteScalar();
//                        //            }
//                        //            string dd = ds.Tables["Billing2"].Rows[Rnumd][Cnumd].ToString();
//                        //            if (dd == "")
//                        //            {
//                        //                dd = "0";
//                        //            }
//                        //            if (name != "LS_Index" && name != "Index")
//                        //            {
//                        //                IndexValue = "UPDATE  Day_Load_Profile_up SET [" + name + "]=('" + dd + "') WHERE [Index]=(" + ds.Tables["Billing2"].Rows[Rnumd][4].ToString() + ") and [LS_Index] = (" + billday1 + ")";
//                        //                cmd = new OleDbCommand(IndexValue, con);
//                        //                cmd.ExecuteScalar();
//                        //            }
//                        //            // }
//                        //        }

//                        //        billday1++;
//                        //    }
//                        //    for (Rnumd = 0; Rnumd < ds.Tables["Billing2"].Rows.Count; Rnumd++)
//                        //    {

//                        //        string yy = ds.Tables["Billing2"].Rows[Rnumd][3].ToString();
//                        //        DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
//                        //        string ggy = "01/01/2000 00:00:00";
//                        //        DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
//                        //        var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


//                        //        string IndexValue = "INSERT INTO Day_Load_Profile_up ([Cumulative Energy kWh],[Cumulative Energy kVAh],[Real Time Clock (Date and Time)],[Timesec],[Index],[LS_Index]) VALUES(" + ds.Tables["Billing2"].Rows[Rnumd][0].ToString() + ",'" + ds.Tables["Billing2"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing2"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing2"].Rows[Rnumd][8].ToString() + "'," + billday1 + ")";
//                        //        cmd = new OleDbCommand(IndexValue, con);
//                        //        cmd.ExecuteScalar();

//                        //        billday1++;
//                        //    }
//                        //    string sq12 = "SELECT * FROM Day_Load_Profile_up WHERE [Index] = " + checkindbill1 + "    order by  Timesec DESC";
//                        //    da = new OleDbDataAdapter(sq12, con);
//                        //    da.Fill(ds, "Billing121");
//                        //    string sql11 = "SELECT * FROM Day_Load_Profile_up WHERE [Index] = " + checkindbill1 + "   order by Timesec asc";
//                        //    da = new OleDbDataAdapter(sql11, con);
//                        //    DataTable dty = new DataTable();
//                        //    da.Fill(dty);
//                        //    string Q11 = "DELETE * FROM Day_Load_Profile_up";
//                        //    cmd = new OleDbCommand(Q11, con);
//                        //    cmd.ExecuteNonQuery();
//                        //    string qry1 = "Select Min(LS_Index) FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + "";
//                        //    OleDbCommand c11 = new OleDbCommand(qry1, con);
//                        //    Int32 billday11 = Int32.Parse((c11.ExecuteScalar().ToString()));
//                        //    for (Rnumd = 0; Rnumd < ds.Tables["Billing121"].Rows.Count; Rnumd++)
//                        //    {
//                        //        string IndexValue = "INSERT INTO Day_Load_Profile_up ([LS_Index],[Index]) VALUES(" + billday11 + "," + ds.Tables["Billing121"].Rows[Rnumd][5].ToString() + ")";
//                        //        cmd = new OleDbCommand(IndexValue, con);
//                        //        cmd.ExecuteScalar();

//                        //        for (Cnumd = 0; Cnumd < ds.Tables["Billing121"].Columns.Count; Cnumd++)
//                        //        {
//                        //            string name = ds.Tables["Billing121"].Columns[Cnumd].ColumnName.ToString();
//                        //            if (name != "Timesec" && name != "Index" && name != "LS_Index")
//                        //            {
//                        //                IndexValue = "UPDATE  Day_Load_Profile_up SET [" + name + "]=('" + ds.Tables["Billing121"].Rows[Rnumd][Cnumd].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing121"].Rows[Rnumd][5].ToString() + ") and [LS_Index] = (" + billday11 + ")";
//                        //                cmd = new OleDbCommand(IndexValue, con);
//                        //                cmd.ExecuteScalar();
//                        //            }
//                        //        }

//                        //        billday11++;

                    
//                    //try
//                    //{

//                    //        //comboBox1.Items.Add("Daily Load Profile");
//                    //        string ssql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
//                    //        da = new OleDbDataAdapter(ssql1, con);
//                    //        da.Fill(ds, "instpro");
//                    //        string earth = ds.Tables["instpro"].Rows[0][68].ToString();
//                    //        string Reverse = ds.Tables["instpro"].Rows[0][69].ToString();
//                    //        string Neutral_Loss = ds.Tables["instpro"].Rows[0][70].ToString();
//                    //        if (earth != "" && Reverse != "" && Neutral_Loss != "")
//                    //        {
//                    //           // comboBox1.Items.Add("Daily Load Profile(Consumption)");
//                    //            treeView2.Nodes[0].Nodes.Add("Daily Load Profile(Consumption)");
//                    //        }
//                    //    }
                    
//                    //catch (Exception o)
//                    //{

//                    //}


                    
                    
                    
//                    //try
//                    //{
//                    //    ds = new DataSet();
//                    //    sql1 = "";
//                    //    sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
//                    //    da = new OleDbDataAdapter(sql1, con);
//                    //    da.Fill(ds, "Billing61");
//                    //    sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
//                    //    // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
//                    //    da = new OleDbDataAdapter(sql1, con);
//                    //    da.Fill(ds, "Billing7");
//                    //    if (ds.Tables["Billing7"].Rows.Count >= 1 && ds.Tables["Billing61"].Rows.Count >= 1 && ds.Tables["Billing61"].Rows[0][2].ToString() != "")
//                    //    {
//                    //       // comboBox1.Items.Add("TOD");
//                    //        treeView2.Nodes[0].Nodes.Add("TOD");
//                    //        // programch = true;
//                    //    }
//                    //}
//                    //catch (Exception o)
//                    //{
//                    //}
//                    ////////////////////****Programmable_Parameter******/////////////////////////////////
//            try
//            {
//                if (con.State == ConnectionState.Closed)
//                    con.Open();
//                ds = new DataSet();
//                sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
//                da = new OleDbDataAdapter(sql1, con);
//                da.Fill(ds, "Billing8");
//                //  if (ds.Tables["Billing8"].Rows.Count >= 1 && programch==true)
//                if (ds.Tables["Billing8"].Rows.Count >= 1)
//                {
//                    treeView2.Nodes[0].Nodes.Add("Programmable Parameter");
//                }
//            }
//            catch (Exception o)
//            {
//            }
//            con.Close();
// //////////////////////////////////////////////////////////////////////////////////////

////////////////////////////////Tampers_Check////////////////////////////////////////////
//                foreach (TreeNode tn in treeView2.Nodes[0].Nodes)
//                {
//                    a = "";
//                    a = tn.ToString();
//                    a = a.Remove(0, 10);
//                    if (a == "Tampers")
//                    {
//                        tamperss = true;
//                        break;
//                    }
//                }
            
//////////////////////////////////////////////////////////////////////////
//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "";
//                         sql1 = "SELECT * FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing5");

//                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
//                        {
//                            string qry = "Select Min(Temper_index) FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
//                            OleDbCommand c1 = new OleDbCommand(qry, con);
//                            Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
//                            int Rnumd;
//                            int Cnumd;
//                            string Q1 = "DELETE * FROM Voltage_Temper_statusSort_Timespan";
//                            cmd = new OleDbCommand(Q1, con);
//                            cmd.ExecuteNonQuery();
//                            for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
//                            {

//                                string yy = ds.Tables["Billing5"].Rows[Rnumd][3].ToString();
//                                DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
//                                string ggy = "01/01/2000 00:00:00";
//                                DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
//                                var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


//                                string IndexValue = "INSERT INTO Voltage_Temper_statusSort_Timespan ([Event Type],[Event_Status],[Event_Code],[Real Time Clock (Date and Time)],[Timesec],[Voltage],[Active ccurrent],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[Neutral Current],[Phase Current],[Cumulative Energy kVAh],[Cumulative Energy kWh],[Power Factor],[TRANSACTION TAMP EVENT],[OTHER TAMPER EVENT],[Temper_index],[Index]) VALUES('" + ds.Tables["Billing5"].Rows[Rnumd][0].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing5"].Rows[Rnumd][4].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][5].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][6].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][10].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][11].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][12].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][13].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][14].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][15].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][16].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][17].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][18].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][19].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][20].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][21].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][22].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][23].ToString() + "')";
//                                cmd = new OleDbCommand(IndexValue, con);
//                                cmd.ExecuteScalar();

//                                billday1++;
//                            }
//                        }
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM Voltage_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing5");

//                        if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
//                        {
//                            string dbQuery = "DELETE * FROM Up_Voltage_Temper_statusSort";
//                            cmd = new OleDbCommand(dbQuery, con);
//                            cmd.ExecuteNonQuery();
//                            DataSet ds1 = new DataSet();
//                            DataTable dtt1 = new DataTable();

//                            string[] y = new string[22] { "Earth", "Phase-R CT reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT open", "Phase-Y CT open", "Phase-B CT open", "Current Unbalance", "CT byPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
//                            int yy = 0;
//                            int sr = 1;
//                            while (yy < 22)
//                            {
//                                dtt1 = new DataTable();
//                                string IndexValue = "Select Max(Temper_index) from Up_Voltage_Temper_statusSort";
//                                //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
//                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
//                                DataTable tempdtt1 = new DataTable();
//                                tempdaa1.Fill(tempdtt1);
//                                int BillIndex;
//                                if (tempdtt1.Rows[0][0].ToString() != "")
//                                {
//                                    int[] localIndexArray = new int[tempdtt1.Rows.Count];
//                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
//                                        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

//                                    BillIndex = 1;
//                                    if (localIndexArray.Length > 0)
//                                    {
//                                        Array.Sort(localIndexArray);
//                                        BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
//                                    }
//                                }
//                                else
//                                {
//                                    BillIndex = 1;
//                                }
//                                string sql11 = "SELECT * FROM Voltage_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
//                                //   string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by RTC asc";

//                                da = new OleDbDataAdapter(sql11, con);
//                                da.Fill(dtt1);
//                                string occrtc = "";
//                                string resrtc = "";
//                                string du = "";
//                                string day = "";
//                                string hourr = "";
//                                string minytt = "";
//                                string secc = "";
//                                for (int ii = 0; ii < dtt1.Rows.Count; ii++)
//                                {
//                                    IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][24].ToString() + ")";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();
//                                    if (dtt1.Rows[ii][1].ToString() == "Occurrence")
//                                    {
//                                        occrtc = dtt1.Rows[ii][3].ToString();
//                                        if (resrtc != "")
//                                        {
//                                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
//                                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
//                                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
//                                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
//                                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
//                                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
//                                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
//                                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
//                                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
//                                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

//                                            string fy1 = occrtc.Substring(6, 4);
//                                            string fy2 = resrtc.Substring(6, 4);
//                                            Int32 y1 = Convert.ToInt32(fy1);
//                                            Int32 y2 = Convert.ToInt32(fy2);
//                                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
//                                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

//                                            TimeSpan myDateResult;

//                                            myDateResult = myDate2 - myDate1;
//                                            day = myDateResult.Days.ToString();
//                                            hourr = myDateResult.Hours.ToString();
//                                            minytt = myDateResult.Minutes.ToString();
//                                            secc = myDateResult.Seconds.ToString();
//                                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
//                                            day = "";
//                                            hourr = "";
//                                            minytt = "";
//                                            secc = "";
//                                            occrtc = "";
//                                            resrtc = "";

//                                        }
//                                        //  IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //  //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //  cmd = new OleDbCommand(IndexValue, con);
//                                        // cmd.ExecuteScalar();
//                                        IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                        du = "";
//                                        sr++;

//                                    }
//                                    else if (dtt1.Rows[ii][1].ToString() == "Restoration")
//                                    {
//                                        resrtc = dtt1.Rows[ii][3].ToString();
//                                        if (occrtc != "")
//                                        {
//                                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
//                                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
//                                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
//                                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
//                                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
//                                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
//                                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
//                                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
//                                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
//                                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

//                                            string fy1 = occrtc.Substring(6, 4);
//                                            string fy2 = resrtc.Substring(6, 4);
//                                            Int32 y1 = Convert.ToInt32(fy1);
//                                            Int32 y2 = Convert.ToInt32(fy2);
//                                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
//                                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

//                                            TimeSpan myDateResult;

//                                            myDateResult = myDate2 - myDate1;
//                                            day = myDateResult.Days.ToString();
//                                            hourr = myDateResult.Hours.ToString();
//                                            minytt = myDateResult.Minutes.ToString();
//                                            secc = myDateResult.Seconds.ToString();
//                                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
//                                            day = "";
//                                            hourr = "";
//                                            minytt = "";
//                                            secc = "";
//                                            occrtc = "";
//                                            resrtc = "";
//                                        }
//                                        IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                        //IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //cmd = new OleDbCommand(IndexValue, con);
//                                        //cmd.ExecuteScalar();
//                                        du = "";
//                                        //  sr++;
//                                    }
//                                    //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                    //cmd = new OleDbCommand(IndexValue, con);
//                                    //cmd.ExecuteScalar();
//                                    BillIndex++;
//                                }
//                                yy++;
//                            }

//                            //  treeView2 trnode = new treeView2();
//                            //trww2 = new string[0];
//                            //foreach (TreeNode tn in treeView2.Nodes[0].Nodes)
//                            //{
//                            //    string a = tn.ToString();
//                            //    a = a.Remove(0, 10);
//                            //    Array.Resize(ref trww2, trww2.Length + 1);
//                            //    trww2[trww2.Length - 1] = a;
//                            //}
//                            //for (int k = 0; k < trww2.Length; k++)
//                            //{
//                            //    if (trww2[k] == "Tampers")
//                            //    {
//                            //        treeView2.Nodes[0].Nodes[0].Nodes.Add("Voltage Tamper Profile");
//                            //    }
//                            //    else
//                            //    {
//                            //        treeView2.Nodes[0].Nodes.Add("Tampers");
//                            //        treeView2.Nodes[0].Nodes["Tampers"].Nodes[0].Nodes.Add("Voltage Tamper Profile");
//                            //    }
//                            //}
//                            //  treeView2.Nodes[0].Nodes.Add("Voltage Tamper Profile");
//                          //  newNode1 = treeView2.Nodes[0].Nodes.Add("Tampers");


//                            if (tamperss == true)
//                            {
//                                newNode1.Nodes.Add("Voltage Tamper Profile");
//                            }
//                            else
//                            {
                                
//                               newNode1 = treeView2.Nodes[0].Nodes.Add("Tampers");
//                               newNode1.Nodes.Add("Voltage Tamper Profile");
//                               tamperss = true;
//                            }

//                        }
//                    }
//                    catch
//                    {
//                    }
//            con.Close();

//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "";
//                        sql1 = "SELECT * FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing5");

//                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
//                        {
//                            string qry = "Select Min(Temper_index) FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
//                            OleDbCommand c1 = new OleDbCommand(qry, con);
//                            Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
//                            int Rnumd;
//                            int Cnumd;
//                            string Q1 = "DELETE * FROM Current_Temper_statusSort_Timespan";
//                            cmd = new OleDbCommand(Q1, con);
//                            cmd.ExecuteNonQuery();
//                            for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
//                            {
//                                string yy = ds.Tables["Billing5"].Rows[Rnumd][3].ToString();
//                                DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
//                                string ggy = "01/01/2000 00:00:00";
//                                DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
//                                var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;
//                                string IndexValue = "INSERT INTO Current_Temper_statusSort_Timespan ([Event Type],[Event_Status],[Event_Code],[Real Time Clock (Date and Time)],[Timesec],[Voltage],[Active ccurrent],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[Neutral Current],[Phase Current],[Cumulative Energy kVAh],[Cumulative Energy kWh],[Power Factor],[TRANSACTION TAMP EVENT],[OTHER TAMPER EVENT],[Temper_index],[Index]) VALUES('" + ds.Tables["Billing5"].Rows[Rnumd][0].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing5"].Rows[Rnumd][4].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][5].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][6].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][10].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][11].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][12].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][13].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][14].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][15].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][16].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][17].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][18].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][19].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][20].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][21].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][22].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][23].ToString() + "')";
//                                cmd = new OleDbCommand(IndexValue, con);
//                                cmd.ExecuteScalar();

//                                billday1++;
//                            }
//                        }
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM Current_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing5");
//                        if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
//                        {
//                            string dbQuery = "DELETE * FROM Up_Current_Temper_statusSort";
//                            cmd = new OleDbCommand(dbQuery, con);
//                            cmd.ExecuteNonQuery();
//                            DataSet ds1 = new DataSet();
//                            DataTable dtt1 = new DataTable();
//                            ///

//                            //
//                            string[] y = new string[22] { "Earth", "Phase-R CT reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT open", "Phase-Y CT open", "Phase-B CT open", "Current Unbalance", "CT byPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
//                            int yy = 0;
//                            int sr = 1;
//                            while (yy < 22)
//                            {
//                                dtt1 = new DataTable();
//                                string IndexValue = "Select Max(Temper_index) from Up_Current_Temper_statusSort";
//                                //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
//                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
//                                DataTable tempdtt1 = new DataTable();
//                                tempdaa1.Fill(tempdtt1);
//                                int BillIndex;
//                                if (tempdtt1.Rows[0][0].ToString() != "")
//                                {
//                                    int[] localIndexArray = new int[tempdtt1.Rows.Count];
//                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
//                                        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

//                                    BillIndex = 1;
//                                    if (localIndexArray.Length > 0)
//                                    {
//                                        Array.Sort(localIndexArray);
//                                        BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
//                                    }
//                                }
//                                else
//                                {
//                                    BillIndex = 1;
//                                }
//                                //  string sql11 = "SELECT * FROM Current_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " order by [Real Time Clock (Date and Time)]";
//                                string sql11 = "SELECT * FROM Current_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
//                                //   string sql11 = "SELECT * FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Real Time Clock (Date and Time)]";  
//                                da = new OleDbDataAdapter(sql11, con);
//                                da.Fill(dtt1);
//                                string occrtc = "";
//                                string resrtc = "";
//                                string du = "";
//                                string day = "";
//                                string hourr = "";
//                                string minytt = "";
//                                string secc = "";
//                                for (int ii = 0; ii < dtt1.Rows.Count; ii++)
//                                {
//                                    IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][24].ToString() + ")";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();
//                                    if (dtt1.Rows[ii][1].ToString() == "Occurrence")
//                                    {
//                                        occrtc = dtt1.Rows[ii][3].ToString();
//                                        if (resrtc != "")
//                                        {
//                                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
//                                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
//                                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
//                                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
//                                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
//                                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
//                                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
//                                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
//                                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
//                                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

//                                            string fy1 = occrtc.Substring(6, 4);
//                                            string fy2 = resrtc.Substring(6, 4);
//                                            Int32 y1 = Convert.ToInt32(fy1);
//                                            Int32 y2 = Convert.ToInt32(fy2);
//                                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
//                                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

//                                            TimeSpan myDateResult;

//                                            myDateResult = myDate2 - myDate1;
//                                            day = myDateResult.Days.ToString();
//                                            hourr = myDateResult.Hours.ToString();
//                                            minytt = myDateResult.Minutes.ToString();
//                                            secc = myDateResult.Seconds.ToString();
//                                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
//                                            day = "";
//                                            hourr = "";
//                                            minytt = "";
//                                            secc = "";
//                                            occrtc = "";
//                                            resrtc = "";

//                                        }

//                                        //  IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //  //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //  cmd = new OleDbCommand(IndexValue, con);
//                                        // cmd.ExecuteScalar();
//                                        IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                        du = "";
//                                        sr++;
//                                    }
//                                    else if (dtt1.Rows[ii][1].ToString() == "Restoration")
//                                    {
//                                        resrtc = dtt1.Rows[ii][3].ToString();
//                                        if (occrtc != "")
//                                        {
//                                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
//                                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
//                                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
//                                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
//                                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
//                                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
//                                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
//                                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
//                                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
//                                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

//                                            string fy1 = occrtc.Substring(6, 4);
//                                            string fy2 = resrtc.Substring(6, 4);
//                                            Int32 y1 = Convert.ToInt32(fy1);
//                                            Int32 y2 = Convert.ToInt32(fy2);
//                                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
//                                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

//                                            TimeSpan myDateResult;

//                                            myDateResult = myDate2 - myDate1;
//                                            day = myDateResult.Days.ToString();
//                                            hourr = myDateResult.Hours.ToString();
//                                            minytt = myDateResult.Minutes.ToString();
//                                            secc = myDateResult.Seconds.ToString();
//                                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
//                                            day = "";
//                                            hourr = "";
//                                            minytt = "";
//                                            secc = "";
//                                            occrtc = "";
//                                            resrtc = "";
//                                        }

//                                        IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                        //IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //cmd = new OleDbCommand(IndexValue, con);
//                                        //cmd.ExecuteScalar();
//                                        du = "";
//                                        // sr++;
//                                    }
//                                    //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                    //cmd = new OleDbCommand(IndexValue, con);
//                                    //cmd.ExecuteScalar();
//                                    BillIndex++;
//                                }
//                                yy++;
//                            }

//                            if (tamperss == true)
//                            {
//                                newNode1.Nodes.Add("Current Tamper Profile");

//                            }
//                            else
//                            {
//                                    newNode1 = treeView2.Nodes[0].Nodes.Add("Tampers");
//                                    newNode1.Nodes.Add("Current Tamper Profile");
//                                    tamperss = true;
//                            }

//                        }
//                    }
//                    catch(Exception o)
//                    {
                       
//                    }
//                    con.Close();

//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing5");

//                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
//                        {
//                            string qry = "Select Min(Temp_Index) FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
//                            OleDbCommand c1 = new OleDbCommand(qry, con);
//                            Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
//                            int Rnumd;
//                            int Cnumd;
//                            string Q1 = "DELETE * FROM Power_Tmp_Log_Timespan";
//                            cmd = new OleDbCommand(Q1, con);
//                            cmd.ExecuteNonQuery();
//                            //for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
//                            //{
//                            //    string IndexValue = "INSERT INTO Power_Tmp_Log_Timespan ([Temp_Index],[Index]) VALUES(" + billday1 + "," + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ")";
//                            //    cmd = new OleDbCommand(IndexValue, con);
//                            //    cmd.ExecuteScalar();
//                            //    // DataRow dr = dt.NewRow();
//                            //    for (Cnumd = 0; Cnumd < ds.Tables["Billing5"].Columns.Count; Cnumd++)
//                            //    {
//                            //        string name = ds.Tables["Billing5"].Columns[Cnumd].ColumnName.ToString();
//                            //        if (name == "Real Time Clock (Date and Time)")
//                            //        {

//                            //            string yy = ds.Tables["Billing5"].Rows[Rnumd][Cnumd].ToString();
//                            //            DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
//                            //            string ggy = "01/01/2000 00:00:00";
//                            //            DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
//                            //            var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;
//                            //            IndexValue = "UPDATE  Power_Tmp_Log_Timespan SET [Timesec]=('" + diffInSeconds + "') WHERE [Index]=(" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ") and [Temp_Index] = (" + billday1 + ")";
//                            //            cmd = new OleDbCommand(IndexValue, con);
//                            //            cmd.ExecuteScalar();
//                            //        }
//                            //        string dd = ds.Tables["Billing5"].Rows[Rnumd][Cnumd].ToString();
//                            //        if (dd == "")
//                            //        {
//                            //            dd = "0";
//                            //        }
//                            //        if (name != "LS_Index" && name != "Index")
//                            //        {
//                            //            IndexValue = "UPDATE  Power_Tmp_Log_Timespan SET [" + name + "]=('" + dd + "') WHERE [Index]=(" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ") and [Temp_Index] = (" + billday1 + ")";
//                            //            cmd = new OleDbCommand(IndexValue, con);
//                            //            cmd.ExecuteScalar();
//                            //        }
//                            //        // }
//                            //    }

//                            //    billday1++;
//                            //}
//                            for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
//                            {

//                                string yy = ds.Tables["Billing5"].Rows[Rnumd][2].ToString();
//                                DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
//                                string ggy = "01/01/2000 00:00:00";
//                                DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
//                                var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


//                                string IndexValue = "INSERT INTO Power_Tmp_Log_Timespan ([Temp_Index],[Index],[Real Time Clock (Date and Time)],[Event Type],[Event_Status],[Event_Code],[Timesec]) VALUES(" + billday1 + "," + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ",'" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + diffInSeconds + "')";
//                                cmd = new OleDbCommand(IndexValue, con);
//                                cmd.ExecuteScalar();

//                                billday1++;
//                            }
//                        }
//                        ///
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM Power_Tmp_Log_Timespan WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing4");
//                        if (ds.Tables["Billing4"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
//                        {
//                            //   LoadSurvey objRpt = new LoadSurvey();
//                            string dbQuery = "DELETE * FROM Up_Power_Tmp_Log";
//                            cmd = new OleDbCommand(dbQuery, con);
//                            cmd.ExecuteNonQuery();
//                            DataSet ds1 = new DataSet();
//                            DataTable dtt1 = new DataTable();
//                            //  while (yy < 22)
//                            //  {
//                            dtt1 = new DataTable();
//                            string IndexValue = "Select Max(Temp_index) from Up_Power_Tmp_Log";
//                            //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
//                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
//                            DataTable tempdtt1 = new DataTable();
//                            tempdaa1.Fill(tempdtt1);
//                            int BillIndex;
//                            if (tempdtt1.Rows[0][0].ToString() != "")
//                            {
//                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
//                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
//                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

//                                BillIndex = 1;
//                                if (localIndexArray.Length > 0)
//                                {
//                                    Array.Sort(localIndexArray);
//                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
//                                }
//                            }
//                            else
//                            {
//                                BillIndex = 1;
//                            }
//                            // string sql11 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
//                            string sql11 = "SELECT * FROM Power_Tmp_Log_Timespan WHERE [Index] = " + checkindbill1 + "   order by Timesec asc";

//                            da = new OleDbDataAdapter(sql11, con);
//                            da.Fill(dtt1);
//                            string occrtc = "";
//                            string resrtc = "";
//                            string du = "";
//                            string day = "";
//                            string hourr = "";
//                            string minytt = "";
//                            string secc = "";
//                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
//                            {
//                                IndexValue = "INSERT INTO Up_Power_Tmp_Log ([Temp_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][1].ToString() + ")";
//                                cmd = new OleDbCommand(IndexValue, con);
//                                cmd.ExecuteScalar();
//                                if (dtt1.Rows[ii][8].ToString() == "Occurrence")
//                                {
//                                    occrtc = dtt1.Rows[ii][2].ToString();
//                                    if (resrtc != "")
//                                    {
//                                        //occrtc = dtt1.Rows[ii][2].ToString();
//                                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
//                                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
//                                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
//                                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
//                                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
//                                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
//                                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
//                                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
//                                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
//                                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

//                                        string fy1 = occrtc.Substring(6, 4);
//                                        string fy2 = resrtc.Substring(6, 4);
//                                        Int32 y1 = Convert.ToInt32(fy1);
//                                        Int32 y2 = Convert.ToInt32(fy2);
//                                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
//                                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

//                                        TimeSpan myDateResult;

//                                        myDateResult = myDate2 - myDate1;
//                                        day = myDateResult.Days.ToString();
//                                        hourr = myDateResult.Hours.ToString();
//                                        minytt = myDateResult.Minutes.ToString();
//                                        secc = myDateResult.Seconds.ToString();
//                                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
//                                        IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]='" + du + "',[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                        day = "";
//                                        hourr = "";
//                                        minytt = "";
//                                        secc = "";
//                                        occrtc = "";
//                                        resrtc = "";
//                                    }
//                                    else
//                                    {
//                                        IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]='" + du + "',[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                    }
//                                    //day = "";
//                                    //hourr = "";
//                                    //minytt = "";
//                                    //secc = "";
//                                    //occrtc = "";
//                                    //resrtc = "";
//                                    du = "";
//                                }
//                                else if (dtt1.Rows[ii][8].ToString() == "Restoration")
//                                {
//                                    if (ii == 0 && dtt1.Rows[0][8].ToString() == "Restoration")
//                                    {
//                                        du = "";
//                                        IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();

//                                        du = "";
//                                    }
//                                    else
//                                    {
//                                        resrtc = dtt1.Rows[ii][2].ToString();
//                                        if (occrtc != "")
//                                        {
//                                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
//                                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
//                                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
//                                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
//                                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
//                                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
//                                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
//                                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
//                                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
//                                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

//                                            string fy1 = occrtc.Substring(6, 4);
//                                            string fy2 = resrtc.Substring(6, 4);
//                                            Int32 y1 = Convert.ToInt32(fy1);
//                                            Int32 y2 = Convert.ToInt32(fy2);
//                                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
//                                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

//                                            TimeSpan myDateResult;

//                                            myDateResult = myDate2 - myDate1;
//                                            day = myDateResult.Days.ToString();
//                                            hourr = myDateResult.Hours.ToString();
//                                            minytt = myDateResult.Minutes.ToString();
//                                            secc = myDateResult.Seconds.ToString();
//                                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
//                                            IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
//                                            cmd = new OleDbCommand(IndexValue, con);
//                                            cmd.ExecuteScalar();
//                                            day = "";
//                                            hourr = "";
//                                            minytt = "";
//                                            secc = "";
//                                            occrtc = "";
//                                            resrtc = "";
//                                        }
//                                        else
//                                        {
//                                            IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
//                                            cmd = new OleDbCommand(IndexValue, con);
//                                            cmd.ExecuteScalar();
//                                        }
//                                    }
//                                    //day = "";
//                                    //hourr = "";
//                                    //minytt = "";
//                                    //secc = "";
//                                    //occrtc = "";
//                                    //resrtc = "";
//                                    du = "";
//                                }
//                                //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                //cmd = new OleDbCommand(IndexValue, con);
//                                //cmd.ExecuteScalar();
//                                BillIndex++;
//                            }
//                            // yy++;
//                            //  }
//                            //   comboBox1.Items.Add("Power Failure");
//                            //treeView2.Nodes[0].Nodes.Add("Power Failure");
//                            if (tamperss == true)
//                            {
//                                newNode1.Nodes.Add("Power Failure");
//                            }
//                            else
//                            {  
//                                    newNode1 = treeView2.Nodes[0].Nodes.Add("Tampers");
//                                    newNode1.Nodes.Add("Power Failure");
//                                    tamperss = true;
//                            }

//                        }
//                    }
//                    catch (Exception o)
//                    {
//                    }
//            con.Close();


//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing10");
//                        if (ds.Tables["Billing10"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
//                        {
//                            if (tamperss == true)
//                            {
//                                newNode1.Nodes.Add("Transaction Event");
//                            }
//                            else
//                            {
//                                newNode1 = treeView2.Nodes[0].Nodes.Add("Tampers");
//                                newNode1.Nodes.Add("Transaction Event");
//                                tamperss = true;
//                            }
//                        }
//                    }
//                    catch
//                    {
//                    }
//                    con.Close();

//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "";
//                         sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing5");

//                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
//                        {
//                            string qry = "Select Min(Temper_index) FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
//                            OleDbCommand c1 = new OleDbCommand(qry, con);
//                            Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
//                            int Rnumd;
//                            int Cnumd;
//                            string Q1 = "DELETE * FROM Temper_statusSort_Timespan";
//                            cmd = new OleDbCommand(Q1, con);
//                            cmd.ExecuteNonQuery();
//                            for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
//                            {

//                                string yy = ds.Tables["Billing5"].Rows[Rnumd][3].ToString();
//                                DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
//                                string ggy = "01/01/2000 00:00:00";
//                                DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
//                                var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


//                                string IndexValue = "INSERT INTO Temper_statusSort_Timespan ([Event Type],[Event_Status],[Event_Code],[Real Time Clock (Date and Time)],[Timesec],[Voltage],[Active ccurrent],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[Neutral Current],[Phase Current],[Cumulative Energy kVAh],[Cumulative Energy kWh],[Power Factor],[TRANSACTION TAMP EVENT],[OTHER TAMPER EVENT],[Temper_index],[Index]) VALUES('" + ds.Tables["Billing5"].Rows[Rnumd][0].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing5"].Rows[Rnumd][4].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][5].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][6].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][10].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][11].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][12].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][13].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][14].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][15].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][16].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][17].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][18].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][19].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][20].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][21].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][22].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][23].ToString() + "')";
//                                cmd = new OleDbCommand(IndexValue, con);
//                                cmd.ExecuteScalar();

//                                billday1++;
//                            }
//                        }
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing5");

//                        if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
//                        {
//                            string dbQuery = "DELETE * FROM Voltage_tamp";
//                            cmd = new OleDbCommand(dbQuery, con);
//                            cmd.ExecuteNonQuery();
//                            DataSet ds1 = new DataSet();
//                            DataTable dtt1 = new DataTable();

//                            string[] y = new string[22] { "Earth", "Phase-R CT reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT open", "Phase-Y CT open", "Phase-B CT open", "Current Unbalance", "CT byPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
//                            int yy = 0;
//                            int sr = 1;
//                            while (yy < 22)
//                            {
//                                dtt1 = new DataTable();
//                                string IndexValue = "Select Max(Temper_index) from Voltage_tamp";
//                                //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
//                                OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
//                                DataTable tempdtt1 = new DataTable();
//                                tempdaa1.Fill(tempdtt1);
//                                int BillIndex;
//                                if (tempdtt1.Rows[0][0].ToString() != "")
//                                {
//                                    int[] localIndexArray = new int[tempdtt1.Rows.Count];
//                                    for (int b = 0; b < tempdtt1.Rows.Count; b++)
//                                        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

//                                    BillIndex = 1;
//                                    if (localIndexArray.Length > 0)
//                                    {
//                                        Array.Sort(localIndexArray);
//                                        BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
//                                    }
//                                }
//                                else
//                                {
//                                    BillIndex = 1;
//                                }
//                                //  string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Real Time Clock (Date and Time)]";
//                                string sql11 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
//                                // string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Real Time Clock (Date and Time)]";
//                                da = new OleDbDataAdapter(sql11, con);
//                                da.Fill(dtt1);
//                                string occrtc = "";
//                                string resrtc = "";
//                                string du = "";
//                                string day = "";
//                                string hourr = "";
//                                string minytt = "";
//                                string secc = "";
//                                for (int ii = 0; ii < dtt1.Rows.Count; ii++)
//                                {
//                                    IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][24].ToString() + ")";
//                                    cmd = new OleDbCommand(IndexValue, con);
//                                    cmd.ExecuteScalar();
//                                    if (dtt1.Rows[ii][1].ToString() == "Occurrence")
//                                    {
//                                        occrtc = dtt1.Rows[ii][3].ToString();
//                                        if (resrtc != "")
//                                        {
//                                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
//                                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
//                                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
//                                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
//                                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
//                                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
//                                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
//                                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
//                                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
//                                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

//                                            string fy1 = occrtc.Substring(6, 4);
//                                            string fy2 = resrtc.Substring(6, 4);
//                                            Int32 y1 = Convert.ToInt32(fy1);
//                                            Int32 y2 = Convert.ToInt32(fy2);
//                                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
//                                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

//                                            TimeSpan myDateResult;

//                                            myDateResult = myDate2 - myDate1;
//                                            day = myDateResult.Days.ToString();
//                                            hourr = myDateResult.Hours.ToString();
//                                            minytt = myDateResult.Minutes.ToString();
//                                            secc = myDateResult.Seconds.ToString();
//                                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
//                                            day = "";
//                                            hourr = "";
//                                            minytt = "";
//                                            secc = "";
//                                            occrtc = "";
//                                            resrtc = "";

//                                        }

//                                        // IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        // //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //  cmd = new OleDbCommand(IndexValue, con);
//                                        //  cmd.ExecuteScalar();
//                                        IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                        du = "";
//                                        sr++;
//                                    }
//                                    else if (dtt1.Rows[ii][1].ToString() == "Restoration")
//                                    {
//                                        resrtc = dtt1.Rows[ii][3].ToString();
//                                        if (occrtc != "")
//                                        {
//                                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
//                                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
//                                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
//                                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
//                                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
//                                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
//                                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
//                                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
//                                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
//                                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

//                                            string fy1 = occrtc.Substring(6, 4);
//                                            string fy2 = resrtc.Substring(6, 4);
//                                            Int32 y1 = Convert.ToInt32(fy1);
//                                            Int32 y2 = Convert.ToInt32(fy2);
//                                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
//                                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

//                                            TimeSpan myDateResult;

//                                            myDateResult = myDate2 - myDate1;
//                                            day = myDateResult.Days.ToString();
//                                            hourr = myDateResult.Hours.ToString();
//                                            minytt = myDateResult.Minutes.ToString();
//                                            secc = myDateResult.Seconds.ToString();
//                                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
//                                            day = "";
//                                            hourr = "";
//                                            minytt = "";
//                                            secc = "";
//                                            occrtc = "";
//                                            resrtc = "";
//                                        }
//                                        IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        cmd = new OleDbCommand(IndexValue, con);
//                                        cmd.ExecuteScalar();
//                                        //IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "')[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        ////    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                        //cmd = new OleDbCommand(IndexValue, con);
//                                        //cmd.ExecuteScalar();
//                                        du = "";
//                                        //    sr++;
//                                    }
//                                    //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
//                                    //cmd = new OleDbCommand(IndexValue, con);
//                                    //cmd.ExecuteScalar();
//                                    BillIndex++;
//                                }
//                                yy++;
//                            }
//                            if (tamperss == true)
//                            {

//                                newNode1.Nodes.Add("Other Tamper Profile");
//                            }
//                            else
//                            {
//                                newNode1 = treeView2.Nodes[0].Nodes.Add("Tampers");
//                                newNode1.Nodes.Add("Other Tamper Profile");
//                                tamperss = true;
//                            }

//                        }
//                    }
//                    catch
//                    {
//                    }
//                    con.Close();
//                    ////////////////////////////Non Roll Over Profile Report//////////////////////////////////
//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "";
//                        sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing5");
//                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables["Billing5"].Rows[0][4].ToString() != "")
//                        {
//                            newNode1.Nodes.Add("Non Roll Over Profile Report");
//                        }
//                    }
//                    catch
//                    {
//                    }
//                    con.Close();
//                    newNode2 = treeView2.Nodes[0].Nodes.Add("Activity Calender");
//                    ////////////////////////////Active_Tod_Zone//////////////////////////////////
//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM Active_TODzones WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing11");
//                        if (ds.Tables["Billing11"].Rows.Count >= 1)
//                        {
//                            newNode2.Nodes.Add("Active TOD Zone");
//                        }
//                    }
//                    catch (Exception o)
//                    {
//                    }
//                    con.Close();
//             ////////////////////////////Passive_Tod_Zone//////////////////////////////////
//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM passive_TODzones WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing12");
//                        if (ds.Tables["Billing12"].Rows.Count >= 1)
//                        {
//                            newNode2.Nodes.Add("Passive TOD Zone");
//                        }
//                    }
//                    catch (Exception o)
//                    {
//                    }
//                    con.Close();
//                 ///////////////////////////Active Season//////////////////////////////
//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM Active_Season WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing13");
//                        if (ds.Tables["Billing13"].Rows.Count >= 1)
//                        {
//                            newNode2.Nodes.Add("Active Season");
//                        }
//                    }
//                    catch (Exception o)
//                    {
//                    }
//                    con.Close();
//                ////////////////////////////Passive_Season////////////////////////////
                  
//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();
//                        sql1 = "SELECT * FROM passive_Season WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing14");
//                        if (ds.Tables["Billing14"].Rows.Count >= 1)
//                        {
//                            newNode2.Nodes.Add("Passive Season");
//                        }
//                    }
//                    catch (Exception o)
//                    {
//                    }

//                    con.Close();

//                    ///////////////////////////////Self Diagnostic//////////////////////////////////
//                    try
//                    {
//                        if (con.State == ConnectionState.Closed)
//                            con.Open();
//                        ds = new DataSet();

//                        sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
//                        da = new OleDbDataAdapter(sql1, con);
//                        da.Fill(ds, "Billing9");
//                        if (ds.Tables["Billing9"].Rows.Count >= 1)
//                        {
//                            treeView2.Nodes[0].Nodes.Add("Self Diagnostic");
//                        }
//                     }
//                    catch (Exception o)
//                    {
//                    }
                    
//            con.Close();
//        }



        string data = "";
        public void ObisCode(string obiscode)
        {
            data = "";
            if (obiscode == "00005E5B0BFF")
            { data = "Category"; }
            if (obiscode == "01005B1B00FF")
            { data = "AvgNeutral Current"; }
            if (obiscode == "0100600500FF")
            { data = "selfDiagnostic"; }
            if (obiscode == "0100600501FF")
            { data = "Phase Sequence"; }
            if (obiscode == "0100600502FF")
            { data = "Voltage Sequence"; }
            if (obiscode == "00005E5B0CFF")
            { data = "Meter Rating"; }
            if (obiscode == "0000000100FF")
            { data = "BILLING PERIOD COUNTER"; }
            if (obiscode == "0000000101FF")
            { data = "AVAILABLE BILLINGPERIOD"; }

            if (obiscode == "BILLING PERIOD")
            { data = "0.0.0.1.2.255"; }  ///
            if (obiscode == "BILLING Date")
            { data = "0.0.0.1.2.255"; }
            if (obiscode == "Real Time Clock (Date and Time)")///
            { data = "0.0.1.0.0.255"; }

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

            if (obiscode == "CUMULATIVE TAMP COUNT")///
            { data = "0.0.94.91.0.255"; }

            if (obiscode == "Cumulative Power Failure Duration")///
            { data = "0.0.94.91.8.255"; }

            if (obiscode == "00005E5B09FF")
            { data = "METER TYPE"; }
            if (obiscode == "00002A0000FF")
            //   { data = "METER Make"; }
            { data = "Logical Device name"; }
            if (obiscode == "MeterSerialNo")///
            { data = "0.0.96.1.0.255"; }

            if (obiscode == "Cumulative Active Maximum Demand(I)")///
            { data = "1.0.1.2.0.255"; }
            if (obiscode == "Cumulative Active Maximum Demand(E)")///
            { data = "1.0.2.2.0.255"; }

           

            if (obiscode == "MeterSerialNo")///
            { data = "0.0.96.1.0.255"; }

            if (obiscode == "0000600101FF")
            { data = "MeterDetail"; }

            if (obiscode == "0000600104FF")
            { data = "MANUFACTURE YEAR"; }

            if (obiscode == "0000600200FF")
            { data = "Cumulative Programming Count"; }
            if (obiscode == "0000600700FF")
            { data = "Power Failures Count"; }
            if (obiscode == "0000600B00FF")
            { data = "VOLTAGE TAMP PROFILE"; }
            if (obiscode == "0000600B01FF")
            { data = "CURRENT TAMP EVENT"; }
            if (obiscode == "0000600B02FF")
            { data = "POWER TAMPER EVENT"; }
            if (obiscode == "0000600B03FF")
            { data = "TRANSACTION TAMP EVENT"; }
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
            { data = "OTHER TAMPER LOG"; }
            if (obiscode == "0000636205FF")
            { data = "NONROLLOVER TAMPER LOG"; }

            if (obiscode == "0100000200FF")
            { data = "MeterVersion"; }
            if (obiscode == "0100000402FF")
            { data = "CT RATIO"; }
            if (obiscode == "0100000403FF")
            { data = "PT RATIO"; }
            if (obiscode == "0100000800FF")
            { data = "Demand Period"; }
            if (obiscode == "0100000804FF")
            { data = "Profile Period"; }
            if (obiscode == "0100010700FF")
            { data = "Active Power (kW)"; }

            if (obiscode == "Block energy Kvarh-lag")  ///
            { data = "1.0.5.29.0.255"; }
            if (obiscode == "Block energy Kvarh-lead")///
            { data = "1.0.8.29.0.255"; }

            if (obiscode == "Cumulative Energy kWh(I)")//
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh(I)")//
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "0100030700FF")
            { data = "Signed Reactive Power-kVAr(+Lag,-Lead)"; }
            ///

            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ1(I)")//
            { data = "1.0.8.8.1.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ2(I)")//
            { data = "1.0.8.8.2.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ3(I)")//
            { data = "1.0.8.8.3.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ4(I)")//
            { data = "1.0.8.8.4.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ5(I)")//
            { data = "1.0.8.8.5.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ6(I)")//
            { data = "1.0.8.8.6.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ7(I)")//
            { data = "1.0.8.8.7.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ8(I)")//
            { data = "1.0.8.8.8.255"; }
            ///

            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ1(E)")//
            { data = "1.0.8.8.1.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ2(E)")//
            { data = "1.0.8.8.2.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ3(E)")//
            { data = "1.0.8.8.3.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ4(E)")//
            { data = "1.0.8.8.4.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ5(E)")//
            { data = "1.0.8.8.5.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ6(E)")//
            { data = "1.0.8.8.6.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ7(E)")//
            { data = "1.0.8.8.7.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ8(E)")//
            { data = "1.0.8.8.8.255"; }

            if (obiscode == "0100090700FF")
            { data = "Apparent Power(KVA)"; }
            if (obiscode == "Cumulative Energy KVARH LAG(I)")//
            { data = "1.0.5.8.0.255"; }
            if (obiscode == "Cumulative Energy KVARH LEAD(I)")//
            { data = "1.0.6.8.0.255"; }
            if (obiscode == "Cumulative Energy KVARH LAG(E)")//
            { data = "1.0.7.8.0.255"; }
            if (obiscode == "Cumulative Energy KVARH LEAD(E)")//
            { data = "1.0.8.8.0.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ1")//
            { data = "1.0.5.8.1.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ2")//
            { data = "1.0.5.8.2.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ3")//
            { data = "1.0.5.8.3.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ4")//
            { data = "1.0.5.8.4.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ5")//
            { data = "1.0.5.8.5.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ6")//
            { data = "1.0.5.8.6.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ7")//
            { data = "1.0.5.8.7.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ8")//
            { data = "1.0.5.8.8.255"; }
            //if (obiscode == "01000D0700FF")
            //{ data = "INSTANT 3-PHASE PF"; }
            if (obiscode == "01000E0700FF")
            { data = "INSTANT FREQUENCY"; }
            if (obiscode == "Current Ir")///
            { data = "1.0.31.7.0.255"; }
            if (obiscode == "Voltage Vr")
            { data = "1.0.32.7.255"; }
            if (obiscode == "01001F1B00FF")
            { data = "Avg CURRENT(Ir)"; }
            if (obiscode == "0100201B00FF")
            { data = "Avg VOLTAGE(Vr)"; }
            if (obiscode == "System Power Factor(R-phase)")///
            { data = "1.0.33.7.0.255"; }
            if (obiscode == "Current Iy")
            { data = "1.0.51.7.0.255"; }
            if (obiscode == "Voltage Vy")
            { data = "1.0.52.7.0.255"; }
            if (obiscode == "0100331B00FF")
            { data = "Avg CURRENT(Iy)"; }
            if (obiscode == "0100341B00FF")
            { data = "Avg VOLTAGE(Vy)"; }
            if (obiscode == "System Power Factor(Y-phase)")
            { data = "1.0.53.7.0.255"; }
            if (obiscode == "Current Ib")
            { data = "1.0.71.7.0.255"; }
            if (obiscode == "Voltage Vb")//
            { data = "1.0.72.7.0.255"; }
            if (obiscode == "0100471B00FF")
            { data = "Avg CURRENT(Ib)"; }
            if (obiscode == "0100481B00FF")
            { data = "Avg VOLTAGE(Vb) "; }
            if (obiscode == "System Power Factor(B-phase)")///
            { data = "1.0.73.7.0.255"; }
            ///
            if (obiscode == "Average PF(I)")///
            { data = "1.0.13.0.0.255"; }
            if (obiscode == "Average PF(E)")///
            { data = "1.0.13.0.128.255"; }
            //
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
            if (obiscode == "00000D0000FF")
            { data = "TOD Active"; }
            if (obiscode == "0000280001FF")
            { data = "ASSOCIATION"; }
            if (obiscode == "0000600102FF")
            { data = "DEVICE ID"; }
            if (obiscode == "0000290000FF")
            { data = "SAP ASSIGNMENT"; }
            if (obiscode == "Real Time Clock (Date and Time)")//
            { data = "0.0.1.0.0.255"; }
            if (obiscode == "01000C0700FF")
            { data = "Voltage"; }
            if (obiscode == "01000C1B00FF")
            { data = "Average Voltage"; }


            if (obiscode == "01000B0700FF")
            { data = "Phase Current"; }
            if (obiscode == "Neutral Current")///
            { data = "1.0.91.7.0.255"; }
            if (obiscode == "Signed Power Factor")///
            { data = "1.0.13.7.0.255"; }
            if (obiscode == "Frequency")//
            { data = "1.0.14.7.0.255"; }
            if (obiscode == "Apparent power (kVA)")//
            { data = "1.0.9.7.0.255"; }
            ///
            if (obiscode == "R-Ph Apparent Power")//
            { data = "1.0.29.7.0.255"; }
            if (obiscode == "Y-Ph Apparent Power")//
            { data = "1.0.49.7.0.255"; }
            if (obiscode == "B-Ph Apparent Power")//
            { data = "1.0.69.7.0.255"; }
            ////R-Ph Reactive Power
            if (obiscode == "R-Ph Active Power")//
            { data = "1.0.21.7.0.255"; }
            if (obiscode == "Y-Ph Active Power")//
            { data = "1.0.41.7.0.255"; }
            if (obiscode == "B-Ph Active Power")//
            { data = "1.0.61.7.0.255"; }
            //
            if (obiscode == "R-Ph Reactive Power")//
            { data = "1.0.23.7.0.255"; }
            if (obiscode == "Y-Ph Reactive Power")//
            { data = "1.0.43.7.0.255"; }
            if (obiscode == "B-Ph Reactive Power")//
            { data = "1.0.63.7.0.255"; }
            ///Signed Reactive Power-kVAr
            if (obiscode == "Signed Reactive Power-kVAr(+Lag,-Lead)")//
            { data = "1.0.3.7.0.255"; }
            if (obiscode == "Billing Date")//
            { data = "0.0.0.1.2.255"; }
            if (obiscode == "Power Failures Count")//
            { data = "0.0.96.7.0.255"; }
            if (obiscode == "Signed Active Power(+I,-E)")///
            { data = "1.0.1.7.0.255"; }
            if (obiscode == "Cumulative Energy kWh(I)")
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ1(I)")
            { data = "1.0.1.8.1.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ2(I)")
            { data = "1.0.1.8.2.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ3(I)")
            { data = "1.0.1.8.3.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ4(I)")
            { data = "1.0.1.8.4.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ5(I)")
            { data = "1.0.1.8.5.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ6(I)")
            { data = "1.0.1.8.6.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ7(I)")
            { data = "1.0.1.8.7.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ8(I)")
            { data = "1.0.1.8.8.255"; }
            if (obiscode == "Cumulative Energy kVAh(I)")
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ1(I)")
            { data = "1.0.9.8.1.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ2(I)")
            { data = "1.0.9.8.2.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ3(I)")
            { data = "1.0.9.8.3.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ4(I)")
            { data = "1.0.9.8.4.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ5(I)")
            { data = "1.0.9.8.5.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ6(I)")
            { data = "1.0.9.8.6.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ7(I)")
            { data = "1.0.9.8.7.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ8(I)")
            { data = "1.0.9.8.8.255"; }
            if (obiscode == "Maximum Demand - kW(I)")
            { data = "1.0.1.6.0.255"; }
            if (obiscode == "MD kW -Date & Time(I)")
            { data = "1.0.1.6.0.255"; }
            if (obiscode == "Maximum Demand kW-TZ1(I)")
            { data = "1.0.1.6.1.255"; }
            if (obiscode == "MD TZ1kW -Date & Time(I)")
            { data = "1.0.1.6.1.255"; }
            if (obiscode == "Maximum Demand kW-TZ2(I)")
            { data = "1.0.1.6.2.255"; }
            if (obiscode == "MD TZ2kW -Date & Time(I)")
            { data = "1.0.1.6.2.255"; }
            if (obiscode == "Maximum Demand kW-TZ3(I)")
            { data = "1.0.1.6.3.255"; }
            if (obiscode == "MD TZ3kW -Date & Time(I)")
            { data = "1.0.1.6.3.255"; }
            if (obiscode == "Maximum Demand kW-TZ4(I)")
            { data = "1.0.1.6.4.255"; }
            if (obiscode == "MD TZ4kW -Date & Time(I)")
            { data = "1.0.1.6.4.255"; }
            if (obiscode == "Maximum Demand kW-TZ5(I)")
            { data = "1.0.1.6.5.255"; }
            if (obiscode == "MD TZ5kW -Date & Time(I)")
            { data = "1.0.1.6.5.255"; }
            if (obiscode == "Maximum Demand kW-TZ6(I)")
            { data = "1.0.1.6.6.255"; }
            if (obiscode == "MD TZ6kW -Date & Time(I)")
            { data = "1.0.1.6.6.255"; }
            if (obiscode == "Maximum Demand kW-TZ7(I)")
            { data = "1.0.1.6.7.255"; }
            if (obiscode == "MD TZ7kW -Date & Time(I)")
            { data = "1.0.1.6.7.255"; }
            if (obiscode == "Maximum Demand kW-TZ8(I)")
            { data = "1.0.1.6.8.255"; }
            if (obiscode == "MD TZ8kW -Date & Time(I)")
            { data = "1.0.1.6.8.255"; }
            if (obiscode == "Maximum Demand -  kVA(I)")
            { data = "1.0.9.6.0.255"; }
            if (obiscode == "MD kVA  -Date & Time(I)")
            { data = "1.0.9.6.0.255"; }

            if (obiscode == "Maximum Demand kVA-TZ1(I)")
            { data = "1.0.9.6.1.255"; }
            if (obiscode == "MD TZ1kVA  -Date & Time(I)")
            { data = "1.0.9.6.1.255"; }
            if (obiscode == "Maximum Demand kVA-TZ2(I)")
            { data = "1.0.9.6.2.255"; }
            if (obiscode == "MD TZ2kVA  -Date & Time(I)")
            { data = "1.0.9.6.2.255"; }
            if (obiscode == "Maximum Demand kVA-TZ3(I)")
            { data = "1.0.9.6.3.255"; }
            if (obiscode == "MD TZ3kVA  -Date & Time(I)")
            { data = "1.0.9.6.3.255"; }
            if (obiscode == "Maximum Demand kVA-TZ4(I)")
            { data = "1.0.9.6.4.255"; }
            if (obiscode == "MD TZ4kVA  -Date & Time(I)")
            { data = "1.0.9.6.4.255"; }
            if (obiscode == "Maximum Demand kVA-TZ5(I)")
            { data = "1.0.9.6.5.255"; }
            if (obiscode == "MD TZ5kVA  -Date & Time(I)")
            { data = "1.0.9.6.5.255"; }
            if (obiscode == "Maximum Demand kVA-TZ6(I)")
            { data = "1.0.9.6.6.255"; }
            if (obiscode == "MD TZ6kVA  -Date & Time(I)")
            { data = "1.0.9.6.6.255"; }
            if (obiscode == "Maximum Demand kVA-TZ7(I)")
            { data = "1.0.9.6.7.255"; }
            if (obiscode == "MD TZ7kVA  -Date & Time(I)")
            { data = "1.0.9.6.7.255"; }
            if (obiscode == "Maximum Demand kVA-TZ8(I)")
            { data = "1.0.9.6.8.255"; }
            if (obiscode == "MD TZ8kVA  -Date & Time(I)")
            { data = "1.0.9.6.8.255"; }
            ////export//
            if (obiscode == "Cumulative Energy kWh(E)")
            { data = "1.0.2.8.0.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ1(E)")
            { data = "1.0.2.8.1.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ2(E)")
            { data = "1.0.2.8.2.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ3(E)")
            { data = "1.0.2.8.3.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ4(E)")
            { data = "1.0.2.8.4.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ5(E)")
            { data = "1.0.2.8.5.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ6(E)")
            { data = "1.0.2.8.6.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ7(E)")
            { data = "1.0.2.8.7.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ8(E)")
            { data = "1.0.2.8.8.255"; }
            if (obiscode == "Cumulative Energy kVAh(E)")
            { data = "1.0.10.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ1(E)")
            { data = "1.0.10.8.1.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ2(E)")
            { data = "1.0.10.8.2.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ3(E)")
            { data = "1.0.10.8.3.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ4(E)")
            { data = "1.0.10.8.4.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ5(E)")
            { data = "1.0.10.8.5.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ6(E)")
            { data = "1.0.10.8.6.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ7(E)")
            { data = "1.0.10.8.7.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ8(E)")
            { data = "1.0.10.8.8.255"; }
            if (obiscode == "Maximum Demand - kW(E)")
            { data = "1.0.2.6.0.255"; }
            if (obiscode == "MD kW -Date & Time(E)")
            { data = "1.0.2.6.0.255"; }
            if (obiscode == "Maximum Demand kW-TZ1(E)")
            { data = "1.0.2.6.1.255"; }
            if (obiscode == "MD TZ1kW -Date & Time(E)")
            { data = "1.0.2.6.1.255"; }
            if (obiscode == "Maximum Demand kW-TZ2(E)")
            { data = "1.0.2.6.2.255"; }
            if (obiscode == "MD TZ2kW -Date & Time(E)")
            { data = "1.0.2.6.2.255"; }
            if (obiscode == "Maximum Demand kW-TZ3(E)")
            { data = "1.0.2.6.3.255"; }
            if (obiscode == "MD TZ3kW -Date & Time(E)")
            { data = "1.0.2.6.3.255"; }
            if (obiscode == "Maximum Demand kW-TZ4(E)")
            { data = "1.0.2.6.4.255"; }
            if (obiscode == "MD TZ4kW -Date & Time(E)")
            { data = "1.0.2.6.4.255"; }
            if (obiscode == "Maximum Demand kW-TZ5(E)")
            { data = "1.0.2.6.5.255"; }
            if (obiscode == "MD TZ5kW -Date & Time(E)")
            { data = "1.0.2.6.5.255"; }
            if (obiscode == "Maximum Demand kW-TZ6(E)")
            { data = "1.0.2.6.6.255"; }
            if (obiscode == "MD TZ6kW -Date & Time(E)")
            { data = "1.0.2.6.6.255"; }
            if (obiscode == "Maximum Demand kW-TZ7(E)")
            { data = "1.0.2.6.7.255"; }
            if (obiscode == "MD TZ7kW -Date & Time(E)")
            { data = "1.0.2.6.7.255"; }
            if (obiscode == "Maximum Demand kW-TZ8(E)")
            { data = "1.0.2.6.8.255"; }
            if (obiscode == "MD TZ8kW -Date & Time(E)")
            { data = "1.0.2.6.8.255"; }
            if (obiscode == "Maximum Demand -  kVA(E)")
            { data = "1.0.10.6.0.255"; }
            if (obiscode == "MD kVA  -Date & Time(E)")
            { data = "1.0.10.6.0.255"; }

            if (obiscode == "Maximum Demand kVA-TZ1(E)")
            { data = "1.0.10.6.1.255"; }
            if (obiscode == "MD TZ1kVA  -Date & Time(E)")
            { data = "1.0.10.6.1.255"; }
            if (obiscode == "Maximum Demand kVA-TZ2(E)")
            { data = "1.0.10.6.2.255"; }
            if (obiscode == "MD TZ2kVA  -Date & Time(E)")
            { data = "1.0.10.6.2.255"; }
            if (obiscode == "Maximum Demand kVA-TZ3(E)")
            { data = "1.0.10.6.3.255"; }
            if (obiscode == "MD TZ3kVA  -Date & Time(E)")
            { data = "1.0.10.6.3.255"; }
            if (obiscode == "Maximum Demand kVA-TZ4(E)")
            { data = "1.0.10.6.4.255"; }
            if (obiscode == "MD TZ4kVA  -Date & Time(E)")
            { data = "1.0.10.6.4.255"; }
            if (obiscode == "Maximum Demand kVA-TZ5(E)")
            { data = "1.0.10.6.5.255"; }
            if (obiscode == "MD TZ5kVA  -Date & Time(E)")
            { data = "1.0.10.6.5.255"; }
            if (obiscode == "Maximum Demand kVA-TZ6(E)")
            { data = "1.0.10.6.6.255"; }
            if (obiscode == "MD TZ6kVA  -Date & Time(E)")
            { data = "1.0.10.6.6.255"; }
            if (obiscode == "Maximum Demand kVA-TZ7(E)")
            { data = "1.0.10.6.7.255"; }
            if (obiscode == "MD TZ7kVA  -Date & Time(E)")
            { data = "1.0.10.6.7.255"; }
            if (obiscode == "Maximum Demand kVA-TZ8(E)")
            { data = "1.0.10.6.8.255"; }
            if (obiscode == "MD TZ8kVA  -Date & Time(E)")
            { data = "1.0.10.6.8.255"; }
            ////
            if (obiscode == "Rising Demand - kW(I)")
            { data = "1.0.20.6.0.255"; }
            if (obiscode == "Rising Demand kW Time(I)")
            { data = "1.0.20.6.0.255"; }
            if (obiscode == "Rising Demand - kW(E)")
            { data = "1.0.21.6.0.255"; }
            if (obiscode == "Rising Demand kW Time(E)")
            { data = "1.0.21.6.0.255"; }
            //
            if (obiscode == "Rising Demand - kva(I)")
            { data = "1.0.30.6.0.255"; }
            if (obiscode == "Rising Demand kva Time(I)")
            { data = "1.0.30.6.0.255"; }
            if (obiscode == "Rising Demand - kva(E)")
            { data = "1.0.31.6.0.255"; }
            if (obiscode == "Rising Demand kva Time(E)")
            { data = "1.0.31.6.0.255"; }
            //Cumulative Kw MD(I)
            if (obiscode == "Cumulative Kw MD(I)")
            { data = "1.0.40.6.0.255"; }
            if (obiscode == "Cumulative Kw MD(E)")
            { data = "1.0.41.6.0.255"; }
            if (obiscode == "Cumulative Kva MD(I)")
            { data = "1.0.50.6.0.255"; }
            if (obiscode == "Cumulative Kva MD(E)")
            { data = "1.0.51.6.0.255"; }
            if (obiscode == "Cumulative Net kWh")
            { data = "1.0.16.8.0.255"; }
            if (obiscode == "Cumulative Net kVAH")
            { data = "1.0.20.6.10.255"; }
            if (obiscode == "00005E5B0EFF")
            { data = "POH"; }
            // if (obiscode == "Tamper Count")
            // { data = "0.0.254.251.0.255"; }//
            if (obiscode == "Cumulative Tamper Count")
            { data = "0.0.94.91.0.255"; }//
            if (obiscode == "00005E5BFBFF")
            { data = "Monthly Tamper Count"; }
            if (obiscode == "Cumulative Billing Count")///
            { data = "0.0.0.1.0.255"; }
            if (obiscode == "Cumulative Programming Count")///
            { data = "0.0.96.2.0.255"; }
            if (obiscode == "0100011D00FF")
            { data = "Block Kwh"; }
            if (obiscode == "0100091D00FF")
            { data = "Block Kvah"; }
            if (obiscode == "Average Power Factor for Billing Period")//
            { data = "1.0.13.0.0.255"; }
            if (obiscode == "Average PF for Billing Period Export")//
            { data = "1.0.13.0.128.255"; }
            if (obiscode == "01005E5B0EFF")
            { data = "Active ccurrent"; }
            if (obiscode == "Total power on Duration(Min)")//
            { data = "0.0.94.91.13.255"; }
            if (obiscode == "00000F0000FF")
            { data = "Billday"; }
            if (obiscode == "POH(RPh)")//
            { data = "0.0.94.91.252.255"; }
            if (obiscode == "POH(YPh)")//
            { data = "0.0.94.91.253.255"; }
            if (obiscode == "POH(BPh)")//
            { data = "0.0.94.91.254.255"; }
            if (obiscode == "MinVolatge")//
            { data = "1.0.12.254.0.255"; }
            if (obiscode == "Reset Billing Period")//
            { data = "0.0.96.7.128.255"; }
            if (obiscode == "Reset Mode")//
            { data = "0.128.173.128.128.255"; }
            if (obiscode == "Average Current")//
            { data = "1.0.11.27.0.255"; }
            if (obiscode == "Average Current")//
            { data = "1.0.11.27.0.255"; }
            if (obiscode == "Phase Current")//
            { data = "1.0.11.7.0.255"; }
            if (obiscode == "Voltage")//
            { data = "1.0.12.7.0.255"; }
            if (obiscode == "Billing Power off Duration(Min)")//
            { data = "1.0.1.41.1.255"; }

            
            
        }
        private void treeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {

        }

        private void deleteToolStripMenuItem_Click(object sender, EventArgs e)
        {
            con.Close();
            if (treeView1.SelectedNode.Text.ToString()!="All Meter"&&treeView1.SelectedNode.Index!=-1)
            {
                string[] listall = new string[0];
                //   string nm = listBox1
                //foreach (object obj in treeView1.SelectedNode.Text)
                //{
                    Array.Resize(ref listall, listall.Length + 1);
                    listall[listall.Length - 1] = treeView1.SelectedNode.Text.ToString();
               // }
                for (int t = 0; t < listall.Length; t++)
                {
                    string delete = listall[t].ToString();
                    //  string delete = listBox1.SelectedItem.ToString();
                    string mtr = "";
                    string rtc = "";
                    if (delete.Length < 7)
                    {
                        mtr = delete.Substring(0, 6);
                        rtc = delete.Substring(7, 14);
                    }
                    else
                    {
                        string[] hh = new string[0];
                        string[] ar = new string[1] { " " };

                        hh = delete.Split(' ', '\r');

                        mtr = hh[0];
                        if (hh.Length > 2)
                        {
                            if (hh[2] == "")
                            {
                                rtc = hh[1] + "  " + hh[3];
                            }
                            else
                            {
                                rtc = hh[1] + " " + hh[2];
                            }
                        }
                        else
                        {
                            if (hh[1] == "")
                            {
                              
                            }
                        }
                    }

                    if (con.State == ConnectionState.Closed)
                        con.Open();
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + rtc + "'";
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string checkindbill11 = (cmd.ExecuteScalar().ToString());
                    query = "Select [Real Time Clock (Date and Time)] from GeneralTbl where [Index] = " + checkindbill11 + "";
                    OleDbCommand cmd1 = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd1.ExecuteScalar().ToString());
                   
                    DataTable dss = new DataTable();
                    if (checkindbill1 == rtc)
                    {
                        string[] tablesArray = new string[] { "CMRIID", "Instantaneousprofile", "LoadSuervay", "Power_Tmp_Log", "GeneralTbl", "Temper_statusSort", "Billing_Profile", "Day_Load_Profile", "TODzones", "Active_calender", "passive_calender", "Active_Season", "passive_Season", "Active_Week", "passive_Week", "Active_TODzones", "passive_TODzones", "Programable_parameter", "CMRIID", "transction_tamper", "consumer_report" };
                        for (int i = 0; i < tablesArray.Length; i++)
                        {
                            if (tablesArray[i] == "consumer_report")
                            {
                                string sql = "SELECT * FROM GeneralTbl WHERE [MeterserialNo] = '" + mtr + "'";
                                //  sql = "SELECT * FROM consumer_report WHERE [Index] = " + (listBox3.SelectedIndex + 1).ToString() + "";
                                //    sql = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + (listBox3.SelectedItem).ToString() + "'";
                                OleDbDataAdapter da1 = new OleDbDataAdapter(sql, con);
                                da1.Fill(dss);
                                if (dss.Rows.Count == 0)
                                {
                                    string qry = "Delete * from " + tablesArray[i] + " where [MeterserialNo] = '" + mtr + "'";
                                    /// string query = "DROP table " + tablesArray[i];
                                    cmd = new OleDbCommand(qry, con);
                                    cmd.ExecuteScalar();
                                }
                            }
                            else
                            {
                                string qry = "Delete * from " + tablesArray[i] + " where [Index] = " + checkindbill11 + "";
                                /// string query = "DROP table " + tablesArray[i];
                                cmd = new OleDbCommand(qry, con);
                                cmd.ExecuteScalar();
                            }
                        }
                    }
                    con = new OleDbConnection(ConnectionString);
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    TreeNode tNode;
                    treeView1.Nodes[0].Nodes.Clear();

                    for (int y = 0; y < dt.Rows.Count; y++)
                    {

                        string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();
                         treeView1.Nodes[0].Nodes.Add(mtrno);


                    }
                }
            }
            con.Close();
        }
        string TempFolder = "";
        string path = "";
        Int32 srindex;
        Int32 ph = 1;
        OleDbDataReader dr;
        OleDbDataAdapter da;
        string gg = "";
        string mtrtype;
        OleDbDataReader dr1;
        private void printReportToolStripMenuItem_Click(object sender, EventArgs e)
        {
            con.Close();
            string login = "";
            string passWd = "aewsiddhant";
            string [] Node = new string[0];
            try
            {
                progressBar1.Value = 0;
                string connectionString = null;
                string sql = null;
                con = new OleDbConnection(ConnectionString);
                con.Close();
                con.Open();

                foreach (TreeNode tn in treeView2.Nodes[0].Nodes)
                {
                    string a = tn.ToString();
                    a = a.Remove(0, 10);
                    Array.Resize(ref Node, Node.Length + 1);
                    Node[Node.Length - 1] = a;
                }

                if (treeView1.SelectedNode.Text != "All Meter" && treeView1.SelectedNode.Index >= 0)
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };
                    string mtr = "";
                    string g = treeView1.SelectedNode.Text.ToString();
                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    gg = hh[1] + " " + hh[2];

                    string gg1 = hh[1] + hh[2];
                    string DATE = hh[1].Replace("/", "");
                    string TIME = hh[2].Replace(":", "");
                    gg1 = gg1.Replace("/", "");
                    gg1 = gg1.Replace(":", "");

                    string meterserialno = treeView1.SelectedNode.Text.ToString();
                    string Index = treeView1.SelectedNode.Index.ToString();
                    srindex = (Convert.ToInt32(Index) + 1);
                    sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + srindex + "";
                    OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                    DataSet ds1 = new DataSet();
                    dscmd.Fill(ds1, "GeneralTbl");

                    //  con.Close();
                    //string select_table11 = "SELECT History FROM TOD2 where Index LIKE'" + ph + "'";
                    //cmd = new OleDbCommand(select_table11, con);
                    //string ConsumerLocation1 = (String)cmd.ExecuteScalar();

                    SaveFileDialog _SD = new SaveFileDialog();


                    //if (ConsumerLocation1 == null)
                    //{
                    //    _SD.InitialDirectory = @"C:\";
                    //    _SD.FileName = @"C:\";
                    //}
                    //else
                    //{
                    //    _SD.InitialDirectory = ConsumerLocation1;
                    //    _SD.FileName = ConsumerLocation1;
                    //}
                    //if (_SD.ShowDialog() == DialogResult.OK)
                    //{
                    //    path = _SD.FileName;
                    //}

                    //if (ConsumerLocation1 == null)
                    //{
                    //    _SD.InitialDirectory = @"C:\";
                    //    _SD.FileName = @"C:\";
                    //}
                    //else
                    //{
                  //  _SD.InitialDirectory = ConsumerLocation1;
                 //   _SD.FileName = ConsumerLocation1;
                    //}
                    //if (_SD.ShowDialog() == DialogResult.OK)
                    //{
                    //    path = _SD.FileName;
                    //}

                 //   AEWBCS\\TANGEDCO_V1.0.1
                    string foldername1 = "DLSMRP";
                    string allpath = mtr + "_" + DATE + "_" + TIME;
                    if (!Directory.Exists(@"C:\AEWBCS\TANGEDCO_V1.0.1\" + foldername1))
                    {
                        Directory.CreateDirectory(@"C:\AEWBCS\TANGEDCO_V1.0.1\" + foldername1);
                    }
                    string abz = (@"C:\AEWBCS\\TANGEDCO_V1.0.1\\DLSMRP\\" + allpath);
                    if (Directory.Exists(@"C:\AEWBCS\TANGEDCO_V1.0.1\DLSMRP\"))
                    {
                        Directory.CreateDirectory(@"C:\AEWBCS\TANGEDCO_V1.0.1\DLSMRP\" + allpath);
                        path = @"C:\AEWBCS\TANGEDCO_V1.0.1\DLSMRP\" + allpath;
                    }

                    TempFolder = path;
                    //String del = "Delete from TOD2";

                    //cmd = new OleDbCommand(del, con);
                    //dr = cmd.ExecuteReader();
                    //dr.Close();

                    //sql = "Insert into TOD2([Index]) values (" + ph + ")";
                    //cmd = new OleDbCommand(sql, con);
                    //cmd.ExecuteScalar();
                    //sql = "UPDATE TOD2 SET [History] =('" + TempFolder + "')  WHERE [Index]=(" + ph + ")";
                    //cmd = new OleDbCommand(sql, con);
                    //cmd.ExecuteScalar();
                    //if (Directory.Exists(TempFolder))
                    //{
                    //    string[] FileList = Directory.GetFiles(TempFolder);
                    //    foreach (string fnam in FileList)
                    //        File.Delete(fnam);
                    //    Directory.Delete(TempFolder);
                    //}
                    //Directory.CreateDirectory(TempFolder);

                    if (progressBar1.Value >= 90)
                        progressBar1.Value = 10;
                    progressBar1.Value = progressBar1.Value + 10;
                    string query11 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    cmd = new OleDbCommand(query11, con);
                    string checkindbill11 = (cmd.ExecuteScalar().ToString());

                    //  string checkindbill1 = "1"; Logical Device name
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
                    else if (chechmtrtype.Contains("1P-2W"))
                    {
                        mtrtype = "1phase";
                    }
                    else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                    {
                        mtrtype = "3phase";
                    }
                    ExportOptions CrExportOptions;
                    DiskFileDestinationOptions CrDiskFileDestinationOptions = new DiskFileDestinationOptions();
                    PdfRtfWordFormatOptions CrFormatTypeOptions = new PdfRtfWordFormatOptions();

                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                 // for (int i = 0; i < treeView2.Nodes[0].Nodes.Count; i++)
                    for (int i = 0; i < Node.Length; i++)
                    {
                        string name = treeView2.Nodes[0].Text;
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                         progressBar1.Value = progressBar1.Value + 10;

                        //  if (treeView2.Nodes[0].Nodes.ToString() == "Name Plate Details")
                        if (Node[i] == "Instantaneous Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();

                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                string sql1 = "SELECT * FROM Install  WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");

                                if (ds.Tables["Billing1"].Rows.Count >= 1 )//&& ds.Tables[1].Rows[0][1].ToString() != "")
                                {
                                        Instdata_for_all cryRpt = new Instdata_for_all();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Instantaneous Profile.pdf";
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
                            catch
                            {
                            }
                        }

                        // else if (Node[i] == "Block Load Profile" || Node[i] == "Block Load Profile(Demand)")
                        //else if (treeView2.Nodes[i].ToString() == "Block Load Profile")
                        if (Node[i] == "Load Profile")
                         {
                             try
                             {
                                 foreach (TreeNode tn in LoadProfile.Nodes)
                                 {
                                         string a = "";
                                         a = tn.Text.ToString();
                                         DataSet ds = new DataSet();

                                         sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                         OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                         da.Fill(ds, "GeneralTbl");

                                         string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                                         da = new OleDbDataAdapter(sql1, con);
                                         da.Fill(ds, "Billing1");
                                         if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                                         {

                                    if (Boarrdd == "TANGEDCO-1ph" && mtrtype == "1phase" && a == "Block Load Profile")
                                    {
                                    LoadSurvey cryRpt = new LoadSurvey();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                 else if (mtrtype == "1phase" && a == "Load Surevy Derived Report")
                                 {
                                     LoadSurvey_ip cryRpt = new LoadSurvey_ip();
                                     cryRpt.SetDataSource(ds);
                                     cryRpt.SetDatabaseLogon(login, passWd);
                                     crystalReportViewer1.ReportSource = cryRpt;
                                     crystalReportViewer1.Refresh();
                                     CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile(Demand).pdf";
                                     CrExportOptions = cryRpt.ExportOptions;
                                     {
                                         CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                         CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                         CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                         CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                     }
                                     cryRpt.Export();
                                 }
                                 else if (Boarrdd == "TANGEDCO-1ph" && mtrtype == "1phase" && a == "Load Surevy Energy Report")
                                 {
                                     LoadSurveyEnergy cryRpt = new LoadSurveyEnergy();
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
                                 }

                                 else if (Boarrdd == "TANGEDCO-1ph" && mtrtype == "1phase" && a == "Load Surevy VI Report")
                                 {
                                     LoadSurveyVIReport cryRpt = new LoadSurveyVIReport();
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
                                 }
                              
                                // }
                                 //else if (mtrtype == "1phase" && a == "Block Load Profile(Demand)")
                                 //{
                                 //    LoadSurvey_ip cryRpt = new LoadSurvey_ip();
                                 //    cryRpt.SetDataSource(ds);
                                 //    cryRpt.SetDatabaseLogon(login, passWd);
                                 //    crystalReportViewer1.ReportSource = cryRpt;
                                 //    crystalReportViewer1.Refresh();
                                 //    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile(Demand).pdf";
                                 //    CrExportOptions = cryRpt.ExportOptions;
                                 //    {
                                 //        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                 //        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                 //        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                 //        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                 //    }
                                 //    cryRpt.Export();
                                 //}


                                        // }
                                        else
                                        {
                                            if (mtrtype == "3phase")
                                            {
                                                phaseLoadSurvey cryRpt = new phaseLoadSurvey();
                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile.pdf";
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
                             }
                             catch
                             {
                             }
                         }
                         else if (Node[i] == "Day Load Profile")// || Node[i] == "Daily Load Profile(Consumption)")
                         {
                             try
                             {
                                 DataSet ds = new DataSet();

                                 sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                 OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                 da.Fill(ds, "GeneralTbl");

                                 string sql11 = "SELECT * FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + "   order by LS_Index asc";
                                 da = new OleDbDataAdapter(sql11, con);
                                 da.Fill(ds, "dyl_rtc");


                                 string sqll1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                                 da = new OleDbDataAdapter(sqll1, con);
                                 da.Fill(ds, "Billingda");

                                 foreach (TreeNode tn in Dailyloadprofile.Nodes)
                                 {
                                     string a = "";
                                     a = tn.Text.ToString();
                                    // DataSet ds = new DataSet();
                                     //sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                     //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                     //da.Fill(ds, "GeneralTbl");

                                     //string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                                     //da = new OleDbDataAdapter(sql1, con);
                                     //da.Fill(ds, "Billing1");

                                     //string sssql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                     //da = new OleDbDataAdapter(sssql1, con);
                                     //da.Fill(ds, "inst_pro");
                                     //string earth = ds.Tables["inst_pro"].Rows[0][68].ToString();
                                     //string Reverse = ds.Tables["inst_pro"].Rows[0][69].ToString();
                                     //string Neutral_Loss = ds.Tables["inst_pro"].Rows[0][70].ToString();
                                     //   if ( earth != "" && Reverse != "" && Neutral_Loss != "")

                                     if (ds.Tables["Billingda"].Rows.Count >= 1 && a == "Daily Load Profile(Consumption)")
                                     {
                                         Dayload_Ukpcl cryRpt = new Dayload_Ukpcl();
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
                                     }
                                     else if (ds.Tables["Billingda"].Rows.Count >= 1 && a == "Daily Load Derived Report")
                                     {
                                         // Dayload objRpt = new Dayload();
                                         //  TamilNaduDayload objRpt = new TamilNaduDayload();
                                         DerivedDayload_Ukpcl cryRpt = new DerivedDayload_Ukpcl();
                                         cryRpt.SetDataSource(ds);
                                         cryRpt.SetDatabaseLogon(login, passWd);
                                         crystalReportViewer1.ReportSource = cryRpt;
                                         crystalReportViewer1.Refresh();

                                         CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Derived.pdf";
                                         CrExportOptions = cryRpt.ExportOptions;
                                         {
                                             CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                             CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                             CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                             CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                         }
                                         cryRpt.Export();
                                     }

                                     // if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                                     else if (ds.Tables["dyl_rtc"].Rows.Count >= 1 && a == "Daily Load Profile")
                                     {
                                        TamilNaduDayload cryRpt = new TamilNaduDayload();
                                         //DyLoad cryRpt = new DyLoad();
                                         cryRpt.SetDataSource(ds);
                                         cryRpt.SetDatabaseLogon(login, passWd);
                                         crystalReportViewer1.ReportSource = cryRpt;
                                         crystalReportViewer1.Refresh();

                                         CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Profile.pdf";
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
                             //    }
                             catch
                             {
                             }
                         }

                         else if (Node[i] == "Billing Profile")
                         {
                             //DataSet ds = new DataSet();

                             //sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                             //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                             //da.Fill(ds, "GeneralTbl");
                             //string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                             //da = new OleDbDataAdapter(sql1, con);
                             //da.Fill(ds, "Billing1");
                             DataSet ds = new DataSet();
                             sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                             OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                             da.Fill(ds, "GeneralTbl");

                             string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                             da = new OleDbDataAdapter(sql1, con);
                             da.Fill(ds, "Billing1");

                          
                         
                             //string mtamper = ds.Tables["Billing1"].Rows[0]["Tamper Count"].ToString();
                             //string ALF = ds.Tables["Billing1"].Rows[0]["Average Load Factor"].ToString();
                           
                             sql1 = "SELECT * FROM MDBilling_Profile WHERE [Index] = " + checkindbill1 + " ";
                             da = new OleDbDataAdapter(sql1, con);
                             da.Fill(ds, "MdBilling");

                             //string kwhexport = "";
                             //string kvahexport = "";

                             //string sq = "SELECT [Average Load Factor] FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + "";
                             //da = new OleDbDataAdapter(sq, con);
                             //da.Fill(ds, "BillALF");
                             //string ALF = ds.Tables["BillALF"].Rows[0][0].ToString();



                             if (mtrtype == "1phase" && ds.Tables["MdBilling"].Rows.Count >= 1 && Boarrdd == "TANGEDCO-1ph" )
                             {

                                // mdbillINST_For_All objRpt = new mdbillINST_For_All();
                                 mdbillINST_For_All cryRpt = new mdbillINST_For_All();
                                 cryRpt.SetDataSource(ds);
                                 cryRpt.SetDatabaseLogon(login, passWd);
                                 crystalReportViewer1.ReportSource = cryRpt;
                                 crystalReportViewer1.Refresh();
                                 CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\MDBilling Profile.pdf";
                                 CrExportOptions = cryRpt.ExportOptions;
                                 {
                                     CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                     CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                     CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                     CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                 }
                                 cryRpt.Export();
                             }

                             if (ds.Tables["Billing1"].Rows.Count >= 1)
                             {
                                 if (mtrtype == "1phase")
                                 {
                                     //string sql2 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                                     //da = new OleDbDataAdapter(sql1, con);
                                     //da.Fill(ds, "Billing1");
                                     //string mnthlytamper = ds.Tables["Billing1"].Rows[0][65].ToString();
                                   //  if (mnthlytamper == "" && ds.Tables[0].Rows[0][2].ToString() != "")
                                  //   if (mtrtype == "1phase" && ALF == "" && mtamper == "" && kwhexport == "" && kvahexport == "")

                                     //if (mtrtype == "3phase")
                                     //{
                                     //    phaseBilling cryRpt = new phaseBilling();
                                     //    cryRpt.SetDataSource(ds);
                                     //    cryRpt.SetDatabaseLogon(login, passWd);
                                     //    crystalReportViewer1.ReportSource = cryRpt;
                                     //    crystalReportViewer1.Refresh();
                                     //    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile.pdf";
                                     //    CrExportOptions = cryRpt.ExportOptions;
                                     //    {
                                     //        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                     //        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                     //        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                     //        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                     //    }
                                     //    cryRpt.Export();
                                     //}
                                     if (mtrtype == "1phase" && Boarrdd == "TANGEDCO-1ph")   // ADDED BY DEEPAK//&& ALF != ""
                                     {
                                         Copy_of_INST_For_All cryRpt = new Copy_of_INST_For_All();
                                         cryRpt.SetDataSource(ds);
                                         cryRpt.SetDatabaseLogon(login, passWd);
                                         crystalReportViewer1.ReportSource = cryRpt;
                                         crystalReportViewer1.Refresh();
                                         CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile.pdf";
                                         CrExportOptions = cryRpt.ExportOptions;
                                         {
                                             CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                             CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                             CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                             CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                         }
                                         cryRpt.Export();
                                     }

                                  //   else if (mtrtype == "1phase" && ALF != "" && mtamper == "" && kwhexport == "" && kvahexport == "")
                                     //else if (mtrtype == "1phase" && ALF != "" && Boarrdd == "WBCL-1Ph")
                                     //{
                                     //    Billing_Avgload cryRpt = new Billing_Avgload();
                                     //    cryRpt.SetDataSource(ds);
                                     //    cryRpt.SetDatabaseLogon(login, passWd);
                                     //    crystalReportViewer1.ReportSource = cryRpt;
                                     //    crystalReportViewer1.Refresh();
                                     //    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile.pdf";
                                     //    CrExportOptions = cryRpt.ExportOptions;
                                     //    {
                                     //        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                     //        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                     //        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                     //        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                     //    }
                                     //    cryRpt.Export();
                                     //}

                                 //    else if (mtrtype == "1phase" && mtamper != "" && Boarrdd == "MPPKVVCL-1Ph")
                                 //    {
                                 //        Billingwithtampercnt cryRpt = new Billingwithtampercnt();
                                 //        cryRpt.SetDataSource(ds);
                                 //        cryRpt.SetDatabaseLogon(login, passWd);
                                 //        crystalReportViewer1.ReportSource = cryRpt;
                                 //        crystalReportViewer1.Refresh();
                                 //        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile.pdf";
                                 //        CrExportOptions = cryRpt.ExportOptions;
                                 //        {
                                 //            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                 //            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                 //            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                 //            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                 //        }
                                 //        cryRpt.Export();
                                 //    }
                                 }
                                 else
                                 {
                                     phaseBilling cryRpt = new phaseBilling();
                                     cryRpt.SetDataSource(ds);
                                     cryRpt.SetDatabaseLogon(login, passWd);
                                     crystalReportViewer1.ReportSource = cryRpt;
                                     crystalReportViewer1.Refresh();
                                     CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile.pdf";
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

                         else if (Node[i] == "TOD")
                         {
                             try
                             {
                                 DataSet ds = new DataSet();
                               
                                 sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                 OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                 da.Fill(ds, "GeneralTbl");
                               
                                 string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                                 // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                                 da = new OleDbDataAdapter(sql1, con);
                                 da.Fill(ds, "Billing");
                                 sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
                                 // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                                 da = new OleDbDataAdapter(sql1, con);
                                 da.Fill(ds, "Billing1");
                                 //   LoadSurvey objRpt = new LoadSurvey();
                                 sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                                 // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                                 da = new OleDbDataAdapter(sql1, con);
                                 da.Fill(ds, "Billing");

                               
                                 string t1kwmd = ds.Tables["Billing"].Rows[0]["Maximum Demand - TZ1kW"].ToString();

                                 string t1kvamd = ds.Tables["Billing"].Rows[0]["Maximum Demand -  TZ1kVA"].ToString();   
                                 // comment and edit by deepak

                                 string t1kvah = ds.Tables["Billing"].Rows[0]["Cumulative Energy TZ1kVAh"].ToString();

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
                             catch
                             {
                             }

                         }

                        if (Node[i] == "Name Plate Details")
                        {
                            try
                            {
                                DataSet ds = new DataSet();

                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                string a = ds.Tables["GeneralTbl"].Rows[0][3].ToString();


                                sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "Cmri");

                                if (ds.Tables["GeneralTbl"].Rows.Count >= 1)
                                {
                                    if (ds.Tables["Cmri"].Rows[0]["Cmriid"].ToString() != "---")
                                    {
                                        NamePlatedetails cryRpt = new NamePlatedetails();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Name Plate Details.pdf";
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
                                        Copy_of_NamePlatedetails cryRpt = new Copy_of_NamePlatedetails();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Name Plate Details.pdf";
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
                            catch
                            {
                            }

                        }


                        if (Node[i] == "Tamper_Summary")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");

                                sql = "SELECT * FROM Temper_Summary WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "Temper_Summary");

                                if (ds.Tables["GeneralTbl"].Rows.Count >= 1)
                                {
                                    if (ds.Tables["Temper_Summary"].Rows.Count >= 1)
                                    {
                                        TAMPER_Summary cryRpt = new TAMPER_Summary();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Tamper Summary.pdf";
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
                            catch
                            {
                            }

                        }

                        else if (Node[i] == "Programmable Parameter")
                        // else if (treeView2.Nodes[i].ToString() == "Programmable Parameter")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");

                                string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                query1 = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";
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
                            catch
                            {
                            }
                        }
                            //TOD_Tarrif

                    //    else if (treeView2.Nodes[i].ToString() == "Instantaneous Profile")

                       // else if (treeView2.Nodes[i].ToString() == "Daily Load Profile")
                       
                        
                      //  else if (treeView2.Nodes[i].ToString() == "Power Failure")
                      
                        if (Node[i] == "Tampers")
                        {
                            string[] nod_new = new string[0];
                          //  foreach (TreeNode tn in treeView2.Nodes[0].Nodes)
                            foreach (TreeNode childtamp in TamperProfiles.Nodes)
                            {
                                //foreach (TreeNode child in tn.Nodes)
                               // {
                                    string a= "";
                                    a = childtamp.Text.ToString();
                                    if (a == "Voltage Tamper Profile")
                                    {
                                        try
                                        {
                                            DataSet ds = new DataSet();
                                           
                                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                            da.Fill(ds, "GeneralTbl");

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
                                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage_Tamper.pdf";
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
                                                    Single_Voltage_Phase_Tamp cryRpt = new Single_Voltage_Phase_Tamp();
                                                    cryRpt.SetDataSource(ds);
                                                    cryRpt.SetDatabaseLogon(login, passWd);
                                                    crystalReportViewer1.ReportSource = cryRpt;
                                                    crystalReportViewer1.Refresh();
                                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage_Tamper.pdf";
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
                                        catch
                                        {
                                        }
                                    }
                                    else if (a == "Current Tamper Profile")
                                    {

                                        try
                                        {
                                            DataSet ds = new DataSet();

                                            query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                                            cmd = new OleDbCommand(query, con);
                                            checkindbill1 = (cmd.ExecuteScalar().ToString());
                                            query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                                            cmd1 = new OleDbCommand(query1, con);
                                            chechmtrtype = (cmd1.ExecuteScalar().ToString());
                                            if (chechmtrtype.Contains("3P-4W"))
                                            {
                                                mtrtype = "3phase";
                                            }
                                            else
                                            {
                                                mtrtype = "1phase";
                                            }
                                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                            da.Fill(ds, "GeneralTbl");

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
                                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current_Tamper.pdf";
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

                                                    singlephaseCurrent_Phase_Tamp cryRpt = new singlephaseCurrent_Phase_Tamp();
                                                    cryRpt.SetDataSource(ds);
                                                    cryRpt.SetDatabaseLogon(login, passWd);
                                                    crystalReportViewer1.ReportSource = cryRpt;
                                                    crystalReportViewer1.Refresh();
                                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current_Tamper.pdf";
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
                                        catch
                                        {
                                        }
                                    }
                            
                         else if (a == "Power Failure")
                        {
                            try
                            {
                                DataSet ds = new DataSet();

                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");

                                string sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                                {
                                    //   LoadSurvey objRpt = new LoadSurvey();
                                    Power_Fail cryRpt = new Power_Fail();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Power_Failure.pdf";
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
                            catch
                            {
                            }
                        }
                                    else if (a  == "Transaction Event")
                                    {
                                        try
                                        {
                                            DataSet ds = new DataSet();

                                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                            da.Fill(ds, "GeneralTbl");

                                            string sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                                            da = new OleDbDataAdapter(sql1, con);
                                            da.Fill(ds, "Billing1");

                                            if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                                            {
                                                transaction_event cryRpt = new transaction_event();
                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Transcation_Event.pdf";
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
                                        catch
                                        {
                                        }
                                    }
                                    

                                    else if (a == "Other Tamper Profile")
                                    {
                                        try
                                        {
                                        DataSet ds = new DataSet();

                                        sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                        da.Fill(ds, "GeneralTbl");

                                        string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + "";
                                        da = new OleDbDataAdapter(sql1, con);
                                        da.Fill(ds, "Billing1");

                                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                                        {
                                            if (mtrtype == "1phase")
                                            {
                                                Tamp cryRpt = new Tamp();
                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Other Tamper Profile.pdf";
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
                                                Phase_Tamp cryRpt = new Phase_Tamp();
                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Other Tamper Profile.pdf";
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
                                        catch
                                        {
                                        }
                                }
                               

                                    else if (a == "Non Roll Over Profile Report")
                                    {
                                        try
                                        {
                                            DataSet ds = new DataSet();

                                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                            da.Fill(ds, "GeneralTbl");

                                            string sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                                            da = new OleDbDataAdapter(sql1, con);
                                            da.Fill(ds, "Billing1");
                                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                                            {
                                                if (mtrtype == "3phase")
                                                {
                                                    NONROLLOVER_TAMPER_Profile cryRpt = new NONROLLOVER_TAMPER_Profile();
                                                    cryRpt.SetDataSource(ds);
                                                    cryRpt.SetDatabaseLogon(login, passWd);
                                                    crystalReportViewer1.ReportSource = cryRpt;
                                                    crystalReportViewer1.Refresh();
                                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Non Roll Over_Tamper_Event.pdf";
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
                                                    Single_Phase_NONROLLOVER_TAMPER_Profile cryRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                                                    cryRpt.SetDataSource(ds);
                                                    cryRpt.SetDatabaseLogon(login, passWd);
                                                    crystalReportViewer1.ReportSource = cryRpt;
                                                    crystalReportViewer1.Refresh();
                                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Non Roll Over_Tamper_Event.pdf";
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
                                        catch
                                        {
                                        }
                                    }
                               // }
                            }
                        }

                            ////if (Node[i] == "Voltage Tamper Profile")
                            ////{
                            ////    try
                            ////    {
                            ////        DataSet ds = new DataSet();
                            ////        g = listBox1.SelectedItem.ToString();
                            ////        query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                            ////        con.Open();
                            ////        cmd = new OleDbCommand(query, con);
                            ////        checkindbill1 = (cmd.ExecuteScalar().ToString());
                            ////        query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                            ////        cmd1 = new OleDbCommand(query1, con);
                            ////        chechmtrtype = (cmd1.ExecuteScalar().ToString());
                            ////        if (chechmtrtype.Contains("3P-4W"))
                            ////        {
                            ////            mtrtype = "3phase";
                            ////        }
                            ////        else
                            ////        {
                            ////            mtrtype = "1phase";
                            ////        }
                            ////        sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            ////        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            ////        da.Fill(ds, "GeneralTbl");
                            ////        string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            ////        OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            ////        da1.Fill(ds, "GeneralTbl1");
                            ////        if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            ////        {
                            ////            string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                            ////            cmd1 = new OleDbCommand(Test, con);
                            ////            dr1 = cmd1.ExecuteReader();
                            ////        }
                            ////        string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            ////        da = new OleDbDataAdapter(sql1, con);
                            ////        da.Fill(ds, "Billing1");
                            ////        if (ds.Tables["Billing1"].Rows.Count >= 1)
                            ////        {
                            ////            if (mtrtype == "3phase")
                            ////            {
                            ////                Voltage_Phase_Tamp cryRpt = new Voltage_Phase_Tamp();
                            ////                cryRpt.SetDataSource(ds);
                            ////                cryRpt.SetDatabaseLogon(login, passWd);
                            ////                crystalReportViewer1.ReportSource = cryRpt;
                            ////                crystalReportViewer1.Refresh();
                            ////                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage_Tamper.pdf";
                            ////                CrExportOptions = cryRpt.ExportOptions;
                            ////                {
                            ////                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                            ////                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                            ////                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                            ////                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                            ////                }
                            ////                cryRpt.Export();
                            ////            }
                            ////            else
                            ////            {
                            ////                Single_Voltage_Phase_Tamp cryRpt = new Single_Voltage_Phase_Tamp();
                            ////                cryRpt.SetDataSource(ds);
                            ////                cryRpt.SetDatabaseLogon(login, passWd);
                            ////                crystalReportViewer1.ReportSource = cryRpt;
                            ////                crystalReportViewer1.Refresh();
                            ////                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage_Tamper.pdf";
                            ////                CrExportOptions = cryRpt.ExportOptions;
                            ////                {
                            ////                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                            ////                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                            ////                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                            ////                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                            ////               }
                            ////                cryRpt.Export();
                            ////            }

                            ////        }
                            ////    }
                            ////    catch
                            ////    {
                            ////    }
                            ////}
                            ////else if (Node[i] == "Tampers")
                            ////{
                             
                            ////}
                            ////else if (Node[i] == "Current Tamper Profile")
                            ////{

                            ////    try
                            ////    {
                            ////        DataSet ds = new DataSet();

                            ////        query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                            ////        cmd = new OleDbCommand(query, con);
                            ////        checkindbill1 = (cmd.ExecuteScalar().ToString());
                            ////        query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                            ////        cmd1 = new OleDbCommand(query1, con);
                            ////        chechmtrtype = (cmd1.ExecuteScalar().ToString());
                            ////        if (chechmtrtype.Contains("3P-4W"))
                            ////        {
                            ////            mtrtype = "3phase";
                            ////        }
                            ////        else
                            ////        {
                            ////            mtrtype = "1phase";
                            ////        }
                            ////        sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            ////        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            ////        da.Fill(ds, "GeneralTbl");
                            ////        string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            ////        OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            ////        da1.Fill(ds, "GeneralTbl1");
                            ////        if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            ////        {
                            ////            string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                            ////             c.Open();
                            ////            cmd1 = new OleDbCommand(Test, con);
                            ////            dr1 = cmd1.ExecuteReader();
                            ////        }
                            ////        string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            ////        da = new OleDbDataAdapter(sql1, con);
                            ////        da.Fill(ds, "Billing1");
                            ////        if (ds.Tables["Billing1"].Rows.Count >= 1)
                            ////        {
                            ////            if (mtrtype == "3phase")
                            ////            {
                            ////                Current_Phase_Tamp cryRpt = new Current_Phase_Tamp();
                            ////                cryRpt.SetDataSource(ds);
                            ////                cryRpt.SetDatabaseLogon(login, passWd);
                            ////                crystalReportViewer1.ReportSource = cryRpt;
                            ////                crystalReportViewer1.Refresh();
                            ////                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current_Tamper.pdf";
                            ////                CrExportOptions = cryRpt.ExportOptions;
                            ////                {
                            ////                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                            ////                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                            ////                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                            ////                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                            ////                }
                            ////                cryRpt.Export();
                            ////            }
                            ////            else
                            ////            {

                            ////                singlephaseCurrent_Phase_Tamp cryRpt = new singlephaseCurrent_Phase_Tamp();
                            ////                cryRpt.SetDataSource(ds);
                            ////                cryRpt.SetDatabaseLogon(login, passWd);
                            ////                crystalReportViewer1.ReportSource = cryRpt;
                            ////                crystalReportViewer1.Refresh();
                            ////                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current_Tamper.pdf";
                            ////                CrExportOptions = cryRpt.ExportOptions;
                            ////                {
                            ////                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                            ////                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                            ////                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                            ////                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                            ////                }
                            ////                cryRpt.Export();
                            ////            }
                            ////        }
                            ////    }
                            ////    catch
                            ////    {
                            ////    }
                            ////}


                            ////else if (Node[i] == "Non Roll Over Profile Report")
                            ////{
                            ////    try
                            ////    {
                            ////        DataSet ds = new DataSet();

                            ////        g = listBox1.SelectedItem.ToString();

                            ////        query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                            ////        cmd = new OleDbCommand(query, con);
                            ////        checkindbill1 = (cmd.ExecuteScalar().ToString());
                            ////        //  string checkindbill1 = "1";
                            ////        query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                            ////        //   con.Open();
                            ////        cmd1 = new OleDbCommand(query1, con);
                            ////        chechmtrtype = (cmd1.ExecuteScalar().ToString());
                            ////        if (chechmtrtype.Contains("3P-4W"))
                            ////        {
                            ////            mtrtype = "3phase";
                            ////        }
                            ////        else
                            ////        {
                            ////            mtrtype = "1phase";
                            ////        }
                            ////        sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            ////        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            ////        da.Fill(ds, "GeneralTbl");
                            ////        string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                            ////        OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                            ////        da1.Fill(ds, "GeneralTbl1");
                            ////        if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                            ////        {
                            ////            string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                            ////            cmd1 = new OleDbCommand(Test, con);
                            ////            dr1 = cmd1.ExecuteReader();
                            ////        }
                            ////        string sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            ////        da = new OleDbDataAdapter(sql1, con);
                            ////        da.Fill(ds, "Billing1");
                            ////        if (ds.Tables["Billing1"].Rows.Count >= 1)
                            ////        {
                            ////            if (mtrtype == "3phase")
                            ////            {
                            ////                  phaseTamper objRpt = new phaseTamper();
                            ////                 Tamper objRpt = new Tamper();
                            ////                NONROLLOVER_TAMPER_Profile cryRpt = new NONROLLOVER_TAMPER_Profile();
                            ////                cryRpt.SetDataSource(ds);
                            ////                cryRpt.SetDatabaseLogon(login, passWd);
                            ////                crystalReportViewer1.ReportSource = cryRpt;
                            ////                crystalReportViewer1.Refresh();
                            ////                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Non Roll Over_Tamper_Event.pdf";
                            ////                CrExportOptions = cryRpt.ExportOptions;
                            ////                {
                            ////                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                            ////                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                            ////                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                            ////                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                            ////                }
                            ////                cryRpt.Export();
                            ////            }
                            ////            else
                            ////            {
                            ////                Single_Phase_NONROLLOVER_TAMPER_Profile cryRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                            ////                cryRpt.SetDataSource(ds);
                            ////                cryRpt.SetDatabaseLogon(login, passWd);
                            ////                crystalReportViewer1.ReportSource = cryRpt;
                            ////                crystalReportViewer1.Refresh();
                            ////                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Non Roll Over_Tamper_Event.pdf";
                            ////                CrExportOptions = cryRpt.ExportOptions;
                            ////                {
                            ////                    CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                            ////                    CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                            ////                    CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                            ////                    CrExportOptions.FormatOptions = CrFormatTypeOptions;
                            ////                }
                            ////                cryRpt.Export();
                            ////            }
                            ////        }
                            ////    }
                            ////    catch
                            ////    {
                            ////    }
                            ////}





                            ////else if (treeView2.Nodes[i].ToString() == "Tamper Profile")
                            ////else if (Node[i] == "Other Tamper Profile")
                            ////{
                            ////    DataSet ds = new DataSet();
                            ////        string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                            ////    ///    con.Open();
                            ////      cmd = new OleDbCommand(query, con);
                            ////        string checkindbill1 = (cmd.ExecuteScalar().ToString());
                            ////    sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            ////    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            ////    da.Fill(ds, "GeneralTbl");
                            ////    string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                            ////    da = new OleDbDataAdapter(sql1, con);
                            ////    da.Fill(ds, "Billing1");
                            ////    string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + "";
                            ////    da = new OleDbDataAdapter(sql1, con);
                            ////    da.Fill(ds, "Billing1");
                            ////       LoadSurvey objRpt = new LoadSurvey();
                            ////    if (ds.Tables["Billing1"].Rows.Count >= 1)
                            ////    {
                            ////        if (mtrtype == "1phase")
                            ////        {
                            ////            Tamp cryRpt = new Tamp();
                            ////            cryRpt.SetDataSource(ds);
                            ////            cryRpt.SetDatabaseLogon(login, passWd);
                            ////            crystalReportViewer1.ReportSource = cryRpt;
                            ////            crystalReportViewer1.Refresh();
                            ////            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Other Tamper Profile.pdf";
                            ////            CrExportOptions = cryRpt.ExportOptions;
                            ////            {
                            ////                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                            ////                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                            ////                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                            ////                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                            ////            }
                            ////            cryRpt.Export();
                            ////        }
                            ////        else
                            ////        {
                            ////            Phase_Tamp cryRpt = new Phase_Tamp();
                            ////            cryRpt.SetDataSource(ds);
                            ////            cryRpt.SetDatabaseLogon(login, passWd);
                            ////            crystalReportViewer1.ReportSource = cryRpt;
                            ////            crystalReportViewer1.Refresh();
                            ////            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Other Tamper Profile.pdf";
                            ////            CrExportOptions = cryRpt.ExportOptions;
                            ////            {
                            ////                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                            ////                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                            ////                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                            ////                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                            ////            }
                            ////            cryRpt.Export();
                            ////        }
                            ////    }
                            ////}

                        // else if (treeView2.Nodes[i].ToString() == "Billing Profile")
                            
                            
                            //else if (treeView2.Nodes[i].ToString() == "Self Diagnostic")
                            else if (Node[i] == "Self Diagnostic")
                            {
                                try
                                {
                                    DataSet ds = new DataSet();

                                    sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                    da.Fill(ds, "GeneralTbl");

                                    string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                                    da = new OleDbDataAdapter(sql1, con);
                                    da.Fill(ds, "Billing1");
                                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                    {
                                        Status1 cryRpt = new Status1();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
              
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\selfDiagnostic.pdf";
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
                                catch
                                {
                                }
                            }
                           //else if (treeView2.Nodes[i].ToString() == "Transaction Event")

                            // string[] nod_new1 = new string[0];
                        if (Node[i] == "Activity Calender")
                        {
                            foreach (TreeNode child_act_cal in newNode2.Nodes)
                            {

                                    string a = "";
                                    a = child_act_cal.Text.ToString();
                                    if (a == "Active TOD Zone")
                                    {
                                       try
                                        {
                                            DataSet ds = new DataSet();
                                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                            da.Fill(ds, "GeneralTbl");

                                            // string sql1 = "SELECT * FROM Active_TODzones WHERE [Index] = " + checkindbill1 + "";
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
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Active_TOD.pdf";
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
                                                MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                                con.Close();
                                            }
                                        }
                                        catch
                                        {
                                        }
                                    }

                           // else if (Node[i] == "Passive TOD Zone")
                                    else if (a == "Passive TOD Zone")
                                    {
                                        try
                                        {
                                            DataSet ds = new DataSet();
                                            query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                            // con.Open();
                                            cmd = new OleDbCommand(query, con);
                                            checkindbill1 = (cmd.ExecuteScalar().ToString());
                                            //  string checkindbill1 = "1";
                                            query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                                            //   con.Open();
                                            cmd1 = new OleDbCommand(query1, con);
                                            chechmtrtype = (cmd1.ExecuteScalar().ToString());
                                            if (chechmtrtype.Contains("3P-4W"))
                                            {
                                                mtrtype = "3phase";
                                            }
                                            else
                                            {
                                                mtrtype = "1phase";
                                            }
                                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                            da.Fill(ds, "GeneralTbl");

                                            string sql1 = "SELECT * FROM passive_TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                                            da = new OleDbDataAdapter(sql1, con);
                                            da.Fill(ds, "Billing1");
                                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                                            {
                                                Passive_TOD_timming cryRpt = new Passive_TOD_timming();
                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Passive_TOD.pdf";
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
                                                MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                                con.Close();
                                            }
                                        }
                                        catch
                                        {
                                        }

                                    }


                                //   else if (Node[i] == "Active Season")

                                    else if (a == "Active Season")
                                    {
                                        try
                                        {
                                            DataSet ds = new DataSet();

                                            query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                                            cmd1 = new OleDbCommand(query1, con);
                                            chechmtrtype = (cmd1.ExecuteScalar().ToString());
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
                                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                            da.Fill(ds, "GeneralTbl");

                                            string sql1 = "SELECT * FROM Active_Season WHERE [Index] = " + checkindbill1 + "";
                                            da = new OleDbDataAdapter(sql1, con);
                                            da.Fill(ds, "Billing1");
                                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                                            {
                                                Activeseaon cryRpt = new Activeseaon();
                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Active_Season.pdf";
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
                                                MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                                con.Close();
                                            }
                                        }
                                        catch
                                        {
                                        }
                                    }

                                     //else if (Node[i] == "Passive Season")
                                    else if (a == "Passive Season")
                                    {
                                        try
                                        {
                                            DataSet ds = new DataSet();
                                            query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                                            //   con.Open();
                                            cmd1 = new OleDbCommand(query1, con);
                                            chechmtrtype = (cmd1.ExecuteScalar().ToString());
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
                                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                            da.Fill(ds, "GeneralTbl");

                                            string sql1 = "SELECT * FROM passive_Season WHERE [Index] = " + checkindbill1 + "";
                                            da = new OleDbDataAdapter(sql1, con);
                                            da.Fill(ds, "Billing1");
                                            if (ds.Tables["Billing1"].Rows.Count >= 1)
                                            {
                                                //   LoadSurvey objRpt = new LoadSurvey();
                                                passiveseaon cryRpt = new passiveseaon();
                                                cryRpt.SetDataSource(ds);
                                                cryRpt.SetDatabaseLogon(login, passWd);
                                                crystalReportViewer1.ReportSource = cryRpt;
                                                crystalReportViewer1.Refresh();
                                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Passive_Season.pdf";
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
                                                MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                                con.Close();
                                            }
                                        }
                                        catch
                                        {
                                        }

                                    }
                                //}
                            }
                        }




              // else if (treeView2.Nodes[i].ToString() == "POH Profile")
                        else if (Node[i] == "POH Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();

                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");

                                string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                //   LoadSurvey objRpt = new LoadSurvey();
                               // if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables["Billing1"].Rows[0][64].ToString() != "") //COMMENT AND EDIT BY DEEPak
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables["Billing1"].Rows[0]["POH"].ToString() != "") // for mp board/3p only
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
                            catch
                            {
                            }
                        }

                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;

                    }
                    if (progressBar1.Value <= 90)
                        progressBar1.Value = 100;
                    //  progressBar2.Value = progressBar2.Value + 10;
                    MessageBox.Show("PDF generated and saved successfully.\r\n\r\nFile Location:\r\n" + path, "PDF Generation Successful", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //  GeneratePdfWorker.RunWorkerAsync();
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

        private void easreAllDataToolStripMenuItem_Click(object sender, EventArgs e)
        {
           


            con.Close();
           
            con = new OleDbConnection(ConnectionString);
           
            con.Open();
            DialogResult dialogresult = MessageBox.Show("Do you want to continue to Erase All Data", "Attention !!!", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation);
            if (dialogresult == DialogResult.Yes)
            {
            

                string dbQuery = "DELETE * FROM NamePlate_Details";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

           

                dbQuery = "DELETE * FROM Billing_Profile_sec";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

            
                dbQuery = "DELETE * FROM Up_Voltage_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();


                dbQuery = "DELETE * FROM Install";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Up_Current_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Current_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Voltage_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Voltage_Temper_statusSort_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Current_Temper_statusSort_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM NonRollOver_tamp";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM TODzones_Up";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM CMRIID";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Instantaneousprofile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM LoadSuervay";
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
                dbQuery = "DELETE * FROM Up_Power_Tmp_Log";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Billing_Profile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Day_Load_Profile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM TODzones";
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

                dbQuery = "DELETE * FROM consumer_report";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM UploadTxtfile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Power_Tmp_Log";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Up_Power_Tmp_Log";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Day_Load_Profile_up";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Voltage_tamp";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Billing_Profile_up";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

               
                dbQuery = "DELETE * FROM Billing_profile2";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Bimode1";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM BiMode1Auto";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Bimode2";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM BiMode2push";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Unimode1";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM UniMode1Auto";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();


                dbQuery = "DELETE * FROM Unimode1";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Unimode2";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM UniMode2push";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                MessageBox.Show("Erasing Data Successfull...");
     
           }
            con = new OleDbConnection(ConnectionString);
            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            TreeNode tNode;

            treeView1.Nodes[0].Nodes.Clear();
            treeView2.Nodes[0].Nodes.Clear();
            for (int y = 0; y < dt.Rows.Count; y++)
            {

                string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();
                treeView1.Nodes[0].Nodes.Add(mtrno);


            }
            con.Close();

        }

        private void treeView2_AfterSelect(object sender, TreeViewEventArgs e)
        {

        }

        private void treeView2_MouseClick(object sender, MouseEventArgs e)
        {
           
        //    con.Close();
        
        //    string login = "";
        //    string mtr = "";
        //    string gg = "";
        //    string passWd = "";
        //    OleDbDataReader dr1;
        //    try
        //    {
        //        if (treeView2.SelectedNode.Text != "" &&treeView1.SelectedNode.Text!=null)
        //        {
        //            if (treeView2.SelectedNode.Text == "Name Plate Details")
        //            // if (comboBox1.SelectedItem.ToString() == "Name Plate Details" || comboBox1.Text == "Name Plate Details")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];
        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1"; Logical Device name
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else 
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    NamePlatedetails objRpt = new NamePlatedetails();
        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    int wt = crystalReportViewer1.ToolPanelWidth;
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            //  else if (comboBox1.SelectedIndex == 1)
        //            else if (treeView2.SelectedNode.Text == "Instantaneous Profile")
        //            {
        //                DataSet ds = new DataSet();
        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {
        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);
        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }


        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                string kwhexport = ds.Tables["Billing1"].Rows[0][61].ToString();
        //                string kvahexport = ds.Tables["Billing1"].Rows[0][62].ToString();
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    if (mtrtype == "3phase")
        //                    {
        //                        phaseINST objRpt = new phaseINST();
        //                        //PhaseInstant objRpt = new PhaseInstant();

        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        // crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (kwhexport == "" && kvahexport == "")
        //                    {
        //                        INST objRpt = new INST();

        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (kwhexport != "" && kvahexport != "")
        //                    {
        //                        INST_SM objRpt = new INST_SM();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Daily Load Profile")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    Dayload objRpt = new Dayload();

        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    //crystalReportViewer1.Zoom(75);
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();
        //                }
        //                else
        //                {
        //                    //Dayload objRpt = new Dayload();
        //                    Copy_of_Dayload objRpt = new Copy_of_Dayload();

        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    //crystalReportViewer1.Zoom(75);
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();

        //                    //MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    //con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Block Load Profile")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    if (mtrtype == "3phase")
        //                    {
        //                        phaseLoadSurvey objRpt = new phaseLoadSurvey();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        // crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else
        //                    {
        //                        LoadSurvey objRpt = new LoadSurvey();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Power Failure")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    //   LoadSurvey objRpt = new LoadSurvey();
        //                    //  Power_off objRpt = new Power_off();
        //                    Power_Fail objRpt = new Power_Fail();
        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    //crystalReportViewer1.Zoom(75);
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Tamper Profile")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }




        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                //string sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    // 3phaseTamper
        //                    if (mtrtype == "3phase")
        //                    {
        //                        //  phaseTamper objRpt = new phaseTamper();
        //                        // Tamper objRpt = new Tamper();
        //                        Phase_Tamp objRpt = new Phase_Tamp();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        // crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else
        //                    {
        //                        string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
        //                        da = new OleDbDataAdapter(sql15, con);
        //                        da.Fill(ds, "Billing15");
        //                        // Tamper objRpt = new Tamper();
        //                        Tamp objRpt = new Tamp();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }  ///"POH Profile"
        //            else if (treeView2.SelectedNode.Text == "POH Profile")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                cmd1 = new OleDbCommand(query1, con);
        //                string metr = (cmd1.ExecuteScalar().ToString());
        //                query1 = "Select [MeterDetail] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                cmd1 = new OleDbCommand(query1, con);
        //                string makemetr = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    // Allied
        //                    if (mtrtype == "3phase" && makemetr.Contains("Allied"))
        //                    {
        //                        Transaction1 objRpt = new Transaction1();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (mtrtype == "3phase" && makemetr.Contains("GENUS"))
        //                    {
        //                        GenusTransaction1 objRpt = new GenusTransaction1();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (mtrtype == "3phase" && makemetr.Contains("HPL"))
        //                    {
        //                        HPLTransaction1 objRpt = new HPLTransaction1();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (mtrtype == "3phase" && makemetr.Contains("LARSEN AND TOUBRO LIMITED"))
        //                    {
        //                        LNTTransaction1 objRpt = new LNTTransaction1();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (mtrtype == "3phase" && makemetr.Contains("AVON"))
        //                    {
        //                        AvonTransaction1 objRpt = new AvonTransaction1();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else
        //                    {
        //                        // LoadSurvey objRpt = new LoadSurvey();
        //                        otherTransaction1 objRpt = new otherTransaction1();
        //                        //Billing objRpt = new Billing();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        // crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Billing Profile")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO consumer_report " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }

        //                string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                //
        //                //string sql12 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by  [BILLING PERIOD] DESC";
        //                //da = new OleDbDataAdapter(sql12, con);
        //                //da.Fill(ds, "Billing12");
        //                //int Rnum;
        //                //int Cnum;
        //                //for (Rnum = 0; Rnum <= ds.Tables["Billing12"].Rows.Count; Rnum++)
        //                //{
        //                //   // DataRow dr = dt.NewRow();
        //                //    for (Cnum = 1; Cnum <= ds.Tables["Billing12"].Rows.Count; Cnum++)
        //                //    {



        //                //    }


        //                //}
        //                //string sql3 = "INSERT INTO Billing_Profile_up SELECT * FROM Billing_Profile";
        //                //cmd1 = new OleDbCommand(sql3, con);
        //                //cmd1.ExecuteNonQuery();
        //                string mtamper = ds.Tables["Billing1"].Rows[0][65].ToString();
        //                string kwhexport = ds.Tables["Billing1"].Rows[0][73].ToString();
        //                string kvahexport = ds.Tables["Billing1"].Rows[0][74].ToString();
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    if (mtrtype == "3phase")
        //                    {
        //                        crystalReportViewer1.Refresh();
        //                        phaseBilling objRpt = new phaseBilling();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        //crystalReportViewer1.Zoom(75);
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    if (mtrtype == "1phase" && mtamper == "" && kwhexport == "" && kvahexport == "")
        //                    {
        //                        //   LoadSurvey objRpt = new LoadSurvey();
        //                        Billing objRpt = new Billing();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (mtrtype == "1phase" && mtamper == "" && kwhexport != "" && kvahexport != "")
        //                    {
        //                        //   LoadSurvey objRpt = new LoadSurvey();
        //                        Billing_SM objRpt = new Billing_SM();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (mtrtype == "1phase" && mtamper != "" && kwhexport != "" && kvahexport != "")
        //                    {
        //                        /////
        //                        Billingwithtampercnt objRpt = new Billingwithtampercnt();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (mtrtype == "1phase" && mtamper != "" && kwhexport == "" && kvahexport == "")
        //                    {
        //                        Billingwithtampercnt objRpt = new Billingwithtampercnt();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "TOD")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
        //                // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing");

        //                string t1kwmd = ds.Tables["Billing"].Rows[0][31].ToString();
        //                string t1kvamd = ds.Tables["Billing"].Rows[0][49].ToString();
        //                string t1kvah = ds.Tables["Billing"].Rows[0][19].ToString();

        //                sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
        //                // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                string noofzone = ds.Tables["Billing1"].Rows[0][0].ToString();
        //                Int32 nz = Int32.Parse(noofzone);
        //                if (nz > 8)
        //                {
        //                    noofzone = "8";
        //                }
        //                //string[] timingarray = new string[0];
        //                //    for(int ii=1;ii<9;ii++)
        //                //    {
        //                //        if(ds.Tables["Billing1"].Rows[0][ii].ToString()!="")
        //                //        {
        //                //Array.Resize(ref timingarray, timingarray.Length + 1);
        //                //timingarray[timingarray.Length - 1] = ds.Tables["Billing1"].Rows[0][ii].ToString();
        //                //    }
        //                //        noofzone = timingarray.Length.ToString();
        //                //    }
        //                if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "8" || noofzone == "7"))
        //                {
        //                    //   LoadSurvey objRpt = new LoadSurvey();
        //                    if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
        //                    {
        //                        TOD11 objRpt = new TOD11();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (t1kvamd == "" && t1kwmd == "")
        //                    {
        //                        TOD8zonewithoutMD objRpt = new TOD8zonewithoutMD();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();

        //                    }
        //                    else if (t1kvamd == "" && t1kvah == "")
        //                    {
        //                        TOD8zonewithoutkvah objRpt = new TOD8zonewithoutkvah();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }

        //                else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "2" || noofzone == "1"))
        //                {
        //                    if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
        //                    {
        //                        TOD2zone objRpt = new TOD2zone();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }

        //                    else if (t1kvamd == "" && t1kwmd == "")
        //                    {
        //                        TOD2zonewithoutMD objRpt = new TOD2zonewithoutMD();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (t1kvamd == "" && t1kvah == "")
        //                    {
        //                        TOD2zonewithoutkvah objRpt = new TOD2zonewithoutkvah();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }

        //                else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "4" || noofzone == "3"))
        //                {
        //                    if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
        //                    {
        //                        TOD4zone objRpt = new TOD4zone();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (t1kvamd == "" && t1kwmd == "")
        //                    {
        //                        TOD4zonewithoutMD objRpt = new TOD4zonewithoutMD();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (t1kvamd == "" && t1kvah == "")
        //                    {
        //                        TOD4zonewithoutkvah objRpt = new TOD4zonewithoutkvah();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }

        //                else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "6" || noofzone == "5"))
        //                {
        //                    if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
        //                    {
        //                        TOD6zone objRpt = new TOD6zone();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (t1kvamd == "" && t1kwmd == "")
        //                    {
        //                        TOD6zonewithoutMD objRpt = new TOD6zonewithoutMD();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else if (t1kvamd == "" && t1kvah == "")
        //                    {
        //                        TOD6zonewithoutkvah objRpt = new TOD6zonewithoutkvah();
        //                        // todd objRpt = new todd();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }


        //                }

        //                //else if (ds.Tables["Billing"].Rows.Count >= 1 && noofzone == "8")
        //                //{
        //                //    TOD8zone objRpt = new TOD8zone();
        //                //    // todd objRpt = new todd();
        //                //    objRpt.SetDataSource(ds);
        //                //    objRpt.SetDatabaseLogon(login, passWd);
        //                //    crystalReportViewer1.ReportSource = objRpt;
        //                //    crystalReportViewer1.Refresh();
        //                //    con.Close();
        //                //}
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }


        //            }
        //            else if (treeView2.SelectedNode.Text == "Programmable Parameter")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }




        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
        //                //da = new OleDbDataAdapter(sql1, con);
        //                //da.Fill(ds, "Billing1");
        //                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                query1 = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                cmd1 = new OleDbCommand(query1, con);
        //                string pseq = (cmd1.ExecuteScalar().ToString());
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    //   LoadSurvey objRpt = new LoadSurvey();
        //                    if (mtrtype == "3phase" && pseq != "")
        //                    {
        //                        Programable_Parameter objRpt = new Programable_Parameter();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                    else
        //                    {
        //                        Programable_Parameter_withoutPSeq objRpt = new Programable_Parameter_withoutPSeq();
        //                        objRpt.SetDataSource(ds);
        //                        objRpt.SetDatabaseLogon(login, passWd);
        //                        crystalReportViewer1.ReportSource = objRpt;
        //                        crystalReportViewer1.Refresh();
        //                        con.Close();
        //                    }
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Self Diagnostic")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    // LoadSurvey objRpt = new LoadSurvey();
        //                    Status1 objRpt = new Status1();
        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Transaction Event")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    //   LoadSurvey objRpt = new LoadSurvey();
        //                    //   transcationtamp objRpt = new transcationtamp();
        //                    //  Tranction_tamp objRpt = new Tranction_tamp();
        //                    transaction_event objRpt = new transaction_event();
        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Active TOD Zone")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Active_TODzones WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    //   LoadSurvey objRpt = new LoadSurvey();
        //                    //Active_TOD1 objRpt = new Active_TOD1();

        //                    //objRpt.SetDataSource(ds);
        //                    //objRpt.SetDatabaseLogon(login, passWd);
        //                    //crystalReportViewer1.ReportSource = objRpt;
        //                    //crystalReportViewer1.Refresh();
        //                    //con.Close();
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Passive TOD Zone")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM passive_TODzones WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    //   LoadSurvey objRpt = new LoadSurvey();
        //                    Passive_TOD objRpt = new Passive_TOD();
        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Active Season")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM Active_Season WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    //   LoadSurvey objRpt = new LoadSurvey();
        //                    Activeseaon objRpt = new Activeseaon();
        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            else if (treeView2.SelectedNode.Text == "Passive Season")
        //            {
        //                DataSet ds = new DataSet();

        //                string g = treeView1.SelectedNode.Text.ToString();
        //                if (g.Length < 7)
        //                {


        //                    mtr = g.Substring(0, 6);
        //                    gg = g.Substring(7, 14);

        //                }
        //                else
        //                {
        //                    string[] hh = new string[0];
        //                    string[] ar = new string[1] { " " };

        //                    hh = g.Split(' ', '\r');

        //                    mtr = hh[0];

        //                    if (hh[2] == "")
        //                    {
        //                        gg = hh[1] + "  " + hh[3];
        //                    }
        //                    else
        //                    {
        //                        gg = hh[1] + " " + hh[2];
        //                    }
        //                }

        //                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
        //                con.Open();
        //                OleDbCommand cmd = new OleDbCommand(query, con);
        //                string checkindbill1 = (cmd.ExecuteScalar().ToString());
        //                //  string checkindbill1 = "1";
        //                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
        //                //   con.Open();
        //                OleDbCommand cmd1 = new OleDbCommand(query1, con);
        //                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
        //                if (chechmtrtype.Contains("3P-4W"))
        //                {
        //                    mtrtype = "3phase";
        //                }
        //                else
        //                {
        //                    mtrtype = "1phase";
        //                }
        //                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
        //                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
        //                da.Fill(ds, "GeneralTbl");
        //                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
        //                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
        //                da1.Fill(ds, "GeneralTbl1");
        //                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
        //                {
        //                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
        //                    // c.Open();
        //                    cmd1 = new OleDbCommand(Test, con);
        //                    dr1 = cmd1.ExecuteReader();
        //                }
        //                string sql1 = "SELECT * FROM passive_Season WHERE [Index] = " + checkindbill1 + "";
        //                da = new OleDbDataAdapter(sql1, con);
        //                da.Fill(ds, "Billing1");
        //                if (ds.Tables["Billing1"].Rows.Count >= 1)
        //                {
        //                    //   LoadSurvey objRpt = new LoadSurvey();
        //                    passiveseaon objRpt = new passiveseaon();
        //                    objRpt.SetDataSource(ds);
        //                    objRpt.SetDatabaseLogon(login, passWd);
        //                    crystalReportViewer1.ReportSource = objRpt;
        //                    crystalReportViewer1.Refresh();
        //                    con.Close();
        //                }
        //                else
        //                {
        //                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
        //                    con.Close();
        //                }
        //            }
        //            con.Close();
        //        }
        //        con.Close();
        //    }
        //    catch (Exception o)
        //    {
        //      //  MessageBox.Show("Error");
        //    }
        //}
    }
        string date;
        int multip = 0;
        string kvah;
        string kwh;
        private void treeView2_DoubleClick(object sender, EventArgs e)
        {
            if (con.State == ConnectionState.Open)
            con.Close();
            DataSet ds = new DataSet();
            string checkindbill1="";
            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";
            OleDbDataReader dr1;
            OleDbCommand cmd1;

           try
           {
            if (treeView2.SelectedNode.Text != "" && treeView1.SelectedNode.Text != null)
            {
                string g1 = treeView1.SelectedNode.Text.ToString();
                if (g1.Length < 7)
                {
                    mtr = g1.Substring(0, 6);
                    gg = g1.Substring(7, 14);
                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g1.Split(' ', '\r');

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
                if (con.State == ConnectionState.Closed)
                    con.Open();

                string sq11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter dadp1 = new OleDbDataAdapter(sq11, con);
                dadp1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO consumer_report " + "([ConsumerName],[ConsumerId],[MeterserialNo],[Location]) VALUES('" + "N/A" + "','" + "N/A" + "','" + mtr + "','" + "N/A" + "')";
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }

                else if (ds.Tables["GeneralTbl1"].Rows.Count == 1)
                {
                    if (ds.Tables["GeneralTbl1"].Rows[0]["ConsumerName"].ToString() == "")
                    {
                        string cn = "N/A";
                        string query12 = "UPDATE consumer_report SET [ConsumerName]=('" + cn + "') WHERE [MeterserialNo]=('" + mtr + "')";
                        cmd1 = new OleDbCommand(query12, con);
                        dr1 = cmd1.ExecuteReader();
                    }

                    if (ds.Tables["GeneralTbl1"].Rows[0]["ConsumerId"].ToString() == "")
                    {
                        string cn = "N/A";
                        string query12 = "UPDATE consumer_report SET [ConsumerId]=('" + cn + "') WHERE [MeterserialNo]=('" + mtr + "')";
                        cmd1 = new OleDbCommand(query12, con);
                        dr1 = cmd1.ExecuteReader();
                    }
                    if (ds.Tables["GeneralTbl1"].Rows[0]["Location"].ToString() == "")
                    {
                        string cn = "N/A";
                        string query12 = "UPDATE consumer_report SET [Location]=('" + cn + "') WHERE [MeterserialNo]=('" + mtr + "')";
                        cmd1 = new OleDbCommand(query12, con);
                        dr1 = cmd1.ExecuteReader();
                    }
                }
                //////////////////////////////////////MeterType/////
                /////////////////////////////////////////////////////////

                string query111 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                if (con.State == ConnectionState.Closed)
                    con.Open();
                OleDbCommand cmdw = new OleDbCommand(query111, con);
                checkindbill1 = (cmdw.ExecuteScalar().ToString());
                string query11 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                OleDbCommand cmd1w = new OleDbCommand(query11, con);
                string chechmtrtypee = (cmd1w.ExecuteScalar().ToString());
                if (chechmtrtypee.Contains("3P-4W Whole Current Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtypee.Contains("1P-2W"))
                {
                    mtrtype = "1phase";
                }
                else if (chechmtrtypee.Contains("3P-4W LT CT Meter"))
                {
                    mtrtype = "3phase";
                }
                else if (chechmtrtypee.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
            }
           }
            catch
            {
            }
/////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
            try
            {
               if (treeView2.SelectedNode.Text != "" && treeView1.SelectedNode.Text != null)
               {

                    if (treeView2.SelectedNode.Text == "Name Plate Details")
                    {
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");
                        string a = ds.Tables["GeneralTbl"].Rows[0][3].ToString();

                       
                        sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "Cmri");
                      //  if (ds.Tables["Billing1"].Rows.Count >= 1)

                        if (ds.Tables["GeneralTbl"].Rows.Count >= 1)
                        {
                            if (ds.Tables["Cmri"].Rows[0]["Cmriid"].ToString() != "---")
                            {
                                NamePlatedetails objRpt = new NamePlatedetails();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                int wt = crystalReportViewer1.ToolPanelWidth;
                                crystalReportViewer1.Refresh();
                            }
                            else
                            {
                                Copy_of_NamePlatedetails objRpt = new Copy_of_NamePlatedetails();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                int wt = crystalReportViewer1.ToolPanelWidth;
                                crystalReportViewer1.Refresh();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }

                //   else if (treeView2.SelectedNode.Text == "Billing Profile")
                //    {
                 
                //     if (con.State == ConnectionState.Closed)
                //       con.Open();
                //       ds = new DataSet();
                //       string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                //       OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                //       da.Fill(ds, "GeneralTbl");

                // sql = "SELECT * FROM Billing_Profile_upp WHERE [Index] = " + checkindbill1 + "";
                //da = new OleDbDataAdapter(sql, con);
                //da.Fill(ds, "Billing");

                //if (ds.Tables["Billing"].Rows.Count >= 1) //&& ds.Tables[1].Rows[0][1].ToString() != "")
                //{
                //                ExportBilling objRpt = new ExportBilling();
                //                //BillingforTamilNadu objRpt = new BillingforTamilNadu();
                //                objRpt.SetDataSource(ds);
                //                objRpt.SetDatabaseLogon(login, passWd);
                //                crystalReportViewer1.ReportSource = objRpt;
                //                int wt = crystalReportViewer1.ToolPanelWidth;
                //                crystalReportViewer1.Refresh();
                //}
           
                //else
                //{
                //     MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                //}

                //}
                
                   else if (treeView2.SelectedNode.Text == "Instantaneous Profile")
                    {
                        ds = new DataSet();
                        
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Install WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "insttt");
                        //string kwhexport = ds.Tables["Billing1"].Rows[0][61].ToString();
                        //string kvahexport = ds.Tables["Billing1"].Rows[0][62].ToString();
                        if (ds.Tables["insttt"].Rows.Count >= 1)
                           {
                                Instdata_for_all objRpt = new Instdata_for_all();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Tamper_Summary")
                    {
                        ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Temper_Summary WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Temper_Summary");
                      
                        //string kwhexport = ds.Tables["Billing1"].Rows[0][61].ToString();
                        //string kvahexport = ds.Tables["Billing1"].Rows[0][62].ToString();
                        if (ds.Tables["Temper_Summary"].Rows.Count >= 1)
                        {
                            TAMPER_Summary objRpt = new TAMPER_Summary();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Daily Load Profile" || treeView2.SelectedNode.Text == "Daily Load Profile(Consumption)"||treeView2.SelectedNode.Text == "Daily Load Derived Report")
                    {
                        ds = new DataSet();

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
                            if ( treeView2.SelectedNode.Text  == "Daily Load Profile(Consumption)")
                            {
                                Dayload_Ukpcl objRpt = new Dayload_Ukpcl();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }

                            else if (treeView2.SelectedNode.Text == "Daily Load Profile")
                            {
                               // Dayload objRpt = new Dayload();
                                TamilNaduDayload objRpt = new TamilNaduDayload();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (treeView2.SelectedNode.Text == "Daily Load Derived Report")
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

                    else if (treeView2.SelectedNode.Text == "Derived Report")
                    {
                        ds = new DataSet();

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
                            if (treeView2.SelectedNode.Text == "Daily Load Profile(Consumption)")
                            {
                                Dayload_Ukpcl objRpt = new Dayload_Ukpcl();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }

                            else if (treeView2.SelectedNode.Text == "Derived Report")
                            {
                                // Dayload objRpt = new Dayload();
                              //  TamilNaduDayload objRpt = new TamilNaduDayload();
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

                    else if (treeView2.SelectedNode.Text == "Block Load Profile" || treeView2.SelectedNode.Text == "Block Load Profile(Demand)" || treeView2.SelectedNode.Text == "Load Surevy Energy Report"|| treeView2.SelectedNode.Text == "Load Surevy VI Report")
                    {
                        ds = new DataSet();
 
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");

                        if (ds.Tables["Billing1"].Rows.Count >= 1 && treeView2.SelectedNode.Text == "Block Load Profile" || treeView2.SelectedNode.Text == "Load Surevy Energy Report" || treeView2.SelectedNode.Text == "Load Surevy VI Report")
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
                                 //string sq = "SELECT [Average Current] FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                                //da = new OleDbDataAdapter(sq, con);
                               //da.Fill(ds, "Bill");
                              //string b = ds.Tables["Bill"].Rows[0][0].ToString();
                             // if (b == "" && Boarrdd != "WBCL-1Ph")   //ADDED BY DEEPAK
                                if (Boarrdd == "TANGEDCO-1ph" && treeView2.SelectedNode.Text == "Block Load Profile")   //ADDED BY DEEPAK
                                {
                                    LoadSurvey objRpt = new LoadSurvey();
                                    objRpt.SetDataSource(ds);
                                    objRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = objRpt;
                                    crystalReportViewer1.Refresh();
                                }
                                else if (Boarrdd == "TANGEDCO-1ph" && treeView2.SelectedNode.Text == "Load Surevy Energy Report") // ADDED BY DEEPAK
                                {
                                    LoadSurveyEnergy objRpt = new LoadSurveyEnergy();
                                    objRpt.SetDataSource(ds);
                                    objRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = objRpt;
                                    crystalReportViewer1.Refresh();
                                }
                                else if (Boarrdd == "TANGEDCO-1ph" && treeView2.SelectedNode.Text == "Load Surevy VI Report") // ADDED BY DEEPAK
                                {
                                    LoadSurveyVIReport objRpt = new LoadSurveyVIReport();
                                    objRpt.SetDataSource(ds);
                                    objRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = objRpt;
                                    crystalReportViewer1.Refresh();
                                }
                            }
                        }
                        else if (ds.Tables["Billing1"].Rows.Count >= 1 && treeView2.SelectedNode.Text == "Block Load Profile(Demand)")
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
                                LoadSurvey_ip objRpt = new LoadSurvey_ip();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");

                        }
                    }
                    else if ( treeView2.SelectedNode.Text == "Load Surevy Derived Report")
                    {
                       ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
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
                            }
                            else
                            {
                               // LoadSurvey objRpt = new LoadSurvey();
                                LoadSurvey_ip objRpt = new LoadSurvey_ip();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Power Failure")
                    {
                     ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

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
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                        
                            //Non Roll Over Profile Report
                    else if (treeView2.SelectedNode.Text == "NONROLLOVER TAMPER Profile")
                    {
                         ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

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
                            }
                            else
                            {
                                Single_Phase_NONROLLOVER_TAMPER_Profile objRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Current Tamper Profile")
                    {
                        ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // 3phaseTamper
                            if (mtrtype == "3phase")
                            {
                                Current_Phase_Tamp objRpt = new Current_Phase_Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else
                            {
                                singlephaseCurrent_Phase_Tamp objRpt = new singlephaseCurrent_Phase_Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Other Tamper Profile")
                    {
                       ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // 3phaseTamper
                            if (mtrtype == "3phase")
                            {
                                Phase_Tamp objRpt = new Phase_Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                // crystalReportViewer1.Zoom(75);
                                crystalReportViewer1.Refresh();
                               // con.Close();
                            }
                            else
                            {

                                Tamp objRpt = new Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                //crystalReportViewer1.Zoom(75);
                                crystalReportViewer1.Refresh();
                              //  con.Close();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    } 
                    else if (treeView2.SelectedNode.Text == "Voltage Tamper Profile")
                    {
                       ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // 3phaseTamper
                            if (mtrtype == "3phase")
                            {
                                Voltage_Phase_Tamp objRpt = new Voltage_Phase_Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else
                            {
                                string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                                da = new OleDbDataAdapter(sql15, con);
                                da.Fill(ds, "Billing15");
                                // Tamper objRpt = new Tamper();
                             //   Tamp objRpt = new Tamp();
                                Single_Voltage_Phase_Tamp objRpt = new Single_Voltage_Phase_Tamp();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }

                    }  
                        ///"POH Profile"
                    else if (treeView2.SelectedNode.Text == "POH Profile")
                    {
                        ds = new DataSet();

                        string query1 = "Select [MeterDetail] from GeneralTbl where [Index] = " + checkindbill1 + "";
                        cmd1 = new OleDbCommand(query1, con);
                        string makemetr = (cmd1.ExecuteScalar().ToString());

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                     //   if (ds.Tables["Billing1"].Rows.Count >= 1) 
                        if (ds.Tables["Billing1"].Rows.Count >= 1 && Boarrdd =="MPPKVVCL-3Ph")  //ADDED BY DEEPAK
                        {
                            // Allied
                            if (mtrtype == "3phase" && makemetr.Contains("Allied"))
                            {
                                Transaction1 objRpt = new Transaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (mtrtype == "3phase" && makemetr.Contains("GENUS"))
                            {
                                GenusTransaction1 objRpt = new GenusTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (mtrtype == "3phase" && makemetr.Contains("HPL"))
                            {
                                HPLTransaction1 objRpt = new HPLTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (mtrtype == "3phase" && makemetr.Contains("LARSEN AND TOUBRO LIMITED"))
                            {
                                LNTTransaction1 objRpt = new LNTTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (mtrtype == "3phase" && makemetr.Contains("AVON"))
                            {
                                AvonTransaction1 objRpt = new AvonTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else
                            {
                                otherTransaction1 objRpt = new otherTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Billing Profile" || treeView2.SelectedNode.Text == "MD Billing Profile")
                    {
                        ds = new DataSet();
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");

                        sql1 = "SELECT * FROM MDBilling_Profile WHERE [Index] = " + checkindbill1 + " ";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "MdBilling");
                       // string mtamper = ds.Tables["Billing1"].Rows[0][65].ToString();           // edit by deepak
                        //string mtamper = ds.Tables["Billing1"].Rows[0]["Tamper Count"].ToString();
                        //string ALF     = ds.Tables["Billing1"].Rows[0]["Average Load Factor"].ToString();
                        
                        //string kwhexport = "";    
                        //string kvahexport = "";

                        //string sq = "SELECT [Average Load Factor] FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sq, con);
                        //da.Fill(ds, "BillALF");
                        //string ALF = ds.Tables["BillALF"].Rows[0][0].ToString();



                        if (mtrtype == "1phase" && ds.Tables["MdBilling"].Rows.Count >= 1 && Boarrdd == "TANGEDCO-1ph" && treeView2.SelectedNode.Text == "MD Billing Profile")
                        {
               
                                mdbillINST_For_All objRpt = new mdbillINST_For_All();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                        }

                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        { 
                            if (mtrtype == "3phase")
                            {
                                phaseBilling objRpt = new phaseBilling();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (mtrtype == "1phase")
                            {
                         //   if (mtrtype == "1phase" && Boarrdd != "WBCL" && ALF== "" && mtamper == "" && kwhexport == "" && kvahexport == "") 
                            //    if (mtrtype == "1phase" && Boarrdd != "WBCL-1Ph") // ADDED BY DEEPAK//&& ALF == "" && mtamper == ""
                            //{

                            //    BillingNewforTN objRpt = new BillingNewforTN();
                            //    objRpt.SetDataSource(ds);
                            //    objRpt.SetDatabaseLogon(login, passWd);
                            //    crystalReportViewer1.ReportSource = objRpt;
                            //    crystalReportViewer1.Refresh();
                            //}
                         //   if (mtrtype == "1phase" && mtamper == "" && kwhexport == "" && kvahexport == "")
                                if (mtrtype == "1phase" && Boarrdd == "TANGEDCO-1ph" && treeView2.SelectedNode.Text == "Billing Profile")   // ADDED BY DEEPAK//&& ALF != ""
                            {
                               // Billing_Avgload objRpt = new Billing_Avgload();
                                Copy_of_INST_For_All objRpt = new Copy_of_INST_For_All();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }

                            //else if (mtrtype == "1phase" && Boarrdd == "MPPKVVCL-1Ph" && mtamper != "" && kwhexport != "" && kvahexport != "") 
                           else if (mtrtype == "1phase" && Boarrdd == "MPPKVVCL-1Ph")  //ADDED BY DEEPAK// && mtamper != ""
                            {
                                Billingwithtampercnt objRpt = new Billingwithtampercnt();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            //else if (mtrtype == "1phase" && mtamper != "" && kwhexport == "" && kvahexport == "")    //comment by deepak
                            //{
                            //    Billingwithtampercnt objRpt = new Billingwithtampercnt();
                            //    objRpt.SetDataSource(ds);
                            //    objRpt.SetDatabaseLogon(login, passWd);
                            //    crystalReportViewer1.ReportSource = objRpt;
                            //    crystalReportViewer1.Refresh();
                            //}
                        }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "TOD")
                    {
                         ds = new DataSet();
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                        // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing");

                       // string t1kwmd = ds.Tables["Billing"].Rows[0][31].ToString();
                        string t1kwmd = ds.Tables["Billing"].Rows[0]["Maximum Demand - TZ1kW"].ToString();
                        
                      //  string t1kvamd = ds.Tables["Billing"].Rows[0][49].ToString();
                        string t1kvamd = ds.Tables["Billing"].Rows[0]["Maximum Demand -  TZ1kVA"].ToString();      // comment and edit by deepak

                       // string t1kvah = ds.Tables["Billing"].Rows[0][19].ToString();
                        string t1kvah = ds.Tables["Billing"].Rows[0]["Cumulative Energy TZ1kVAh"].ToString();

                        sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
                        // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        string noofzone = ds.Tables["Billing1"].Rows[0][0].ToString();
                        Int32 nz = Int32.Parse(noofzone);
                        if (nz > 8)
                        {
                            noofzone = "8";
                        }
                        //string[] timingarray = new string[0];
                        //    for(int ii=1;ii<9;ii++)
                        //    {
                        //        if(ds.Tables["Billing1"].Rows[0][ii].ToString()!="")
                        //        {
                        //Array.Resize(ref timingarray, timingarray.Length + 1);
                        //timingarray[timingarray.Length - 1] = ds.Tables["Billing1"].Rows[0][ii].ToString();
                        //    }
                        //        noofzone = timingarray.Length.ToString();
                        //    }
                        if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "8" || noofzone == "7"))
                        {
                            if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                            {
                                TOD11 objRpt = new TOD11();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (t1kvamd == "" && t1kwmd == "")
                            {
                                TOD8zonewithoutMD objRpt = new TOD8zonewithoutMD();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (t1kvamd == "" && t1kvah == "")
                            {
                                TOD8zonewithoutkvah objRpt = new TOD8zonewithoutkvah();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }

                        else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "2" || noofzone == "1"))
                        {
                            if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                            {
                                TOD2zone objRpt = new TOD2zone();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }

                            else if (t1kvamd == "" && t1kwmd == "")
                            {
                                TOD2zonewithoutMD objRpt = new TOD2zonewithoutMD();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (t1kvamd == "" && t1kvah == "")
                            {
                                TOD2zonewithoutkvah objRpt = new TOD2zonewithoutkvah();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }

                        else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "4" || noofzone == "3"))
                        {
                            if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                            {
                                TOD4zone objRpt = new TOD4zone();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (t1kvamd == "" && t1kwmd == "")
                            {
                                TOD4zonewithoutMD objRpt = new TOD4zonewithoutMD();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (t1kvamd == "" && t1kvah == "")
                            {
                                TOD4zonewithoutkvah objRpt = new TOD4zonewithoutkvah();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }

                        else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "6" || noofzone == "5"))
                        {
                            if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                            {
                                TOD6zone objRpt = new TOD6zone();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (t1kvamd == "" && t1kwmd == "")
                            {
                                TOD6zonewithoutMD objRpt = new TOD6zonewithoutMD();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else if (t1kvamd == "" && t1kvah == "")
                            {
                                TOD6zonewithoutkvah objRpt = new TOD6zonewithoutkvah();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }

                        //else if (ds.Tables["Billing"].Rows.Count >= 1 && noofzone == "8")
                        //{
                        //    TOD8zone objRpt = new TOD8zone();
                        //    // todd objRpt = new todd();
                        //    objRpt.SetDataSource(ds);
                        //    objRpt.SetDatabaseLogon(login, passWd);
                        //    crystalReportViewer1.ReportSource = objRpt;
                        //    crystalReportViewer1.Refresh();
                        //    con.Close();
                        //}
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }


                    }
                    else if (treeView2.SelectedNode.Text == "Programmable Parameter")
                    {
                         ds = new DataSet();

                     
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        string query1 = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";
                        //   con.Open();
                        cmd1 = new OleDbCommand(query1, con);
                        string pseq = (cmd1.ExecuteScalar().ToString());
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            if (mtrtype == "3phase" && pseq != "")
                            {
                                Programable_Parameter objRpt = new Programable_Parameter();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                            else
                            {
                                Programable_Parameter_withoutPSeq objRpt = new Programable_Parameter_withoutPSeq();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Self Diagnostic")
                    {
                         ds = new DataSet();


                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");
                        string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            Status1 objRpt = new Status1();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Transaction Event")
                    {
                         ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            transaction_event objRpt = new transaction_event();
                           // Tranction_tamp objRpt = new Tranction_tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                  
                    else if (treeView2.SelectedNode.Text == "TOD_Tarrif")
                    {
                        ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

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
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Active TOD Zone")
                    {
                        ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM TODzones   _Up WHERE [Index] = " + checkindbill1 + "";
                     //   TODzones_Up
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            TOD_timming objRpt = new TOD_timming();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Passive TOD Zone")
                    {
                        ds = new DataSet();

                       
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM passive_TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                       // string sql1 = "SELECT * FROM passive_TODzones WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            Passive_TOD_timming objRpt = new Passive_TOD_timming();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Active Season")
                    {
                       ds = new DataSet();

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");
                        string sql1 = "SELECT * FROM Active_Season WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //   LoadSurvey objRpt = new LoadSurvey();
                            Activeseaon objRpt = new Activeseaon();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                       //     con.Close();
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                          //  con.Close();
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Passive Season")
                    {
                         ds = new DataSet();
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM passive_Season WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");

                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //   LoadSurvey objRpt = new LoadSurvey();
                            passiveseaon objRpt = new passiveseaon();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            crystalReportViewer1.Refresh();
                          //  con.Close();
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                           // con.Close();
                        }
                    }
                    con.Close();
                }
                con.Close();
                
            }
            catch (Exception o)
            {
              
            }
            if (treeView2.Nodes[0].Nodes.Count > 1)
            {
              // MDIParent1.
            }
        }

        ColumnHeader header = new ColumnHeader();
        string startdt, finaldt;
        string[] mtraray = new string[0];
        private void button2_Click(object sender, EventArgs e)
        {
            listView1.Visible = true;
            treeView1.Nodes.Clear();
            if (comboBox1.SelectedItem.ToString() == "CMRI_ID")
            {
          
                listView1.Visible = true;

                if (listView1.Columns.Count != 1)
                {
                    header.Text = "CMRI_ID_SERIAL Number";

                    
                    listView1.Columns.Add("CMRI_ID_SERIAL Number", 300);
                }
                //treeView2.Nodes.Clear();
                treeView1.Nodes.Clear();
               // listBox1.Items.Clear();
                listView1.Items.Clear();

                //dateTimePicker1.Visible = false;
                //button3.Visible = true;

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "SELECT distinct Cmriid  FROM CMRIID ";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);


                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    // string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][0].ToString();
                    //  string mrr = mr + " " + r;
                    Array.Resize(ref mtraray, mtraray.Length + 1);
                    mtraray[mtraray.Length - 1] = r;

                    // mtraray[mtraray.Length - 1] = mrr;
                }
                Array.Sort(mtraray);
                listView1.BackColor = Color.Gray;
                for (int i = 0; i < mtraray.Length; i++)
                {
                    //  listBox1.Items.Add(mtraray[i]);
                   
                    listView1.Items.Add(mtraray[i]);
                }
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    //listView1.

                }
                con.Close();
            }

            else if (comboBox1.SelectedItem.ToString() == "ConsumerID")
            {
                label1.Visible = true;
                textBox1.Visible = true;
                label1.Text = "ConsumerID";
            }
            else if (comboBox2.SelectedItem.ToString() == "MeterRTC")
            {
                //label1.Visible = true;
                //label1.Text = "Select RTC";
                //textBox1.Visible = false;
                //dateTimePicker1.Visible = true;
                //button3.Visible = true;
                //button4.Visible = true;
                //comboBox3.Visible = false;
            }
            else if (comboBox1.SelectedItem.ToString() == "MeterSrNo")
            {


                //listBox1.Items.Clear();
                listView1.Items.Clear();
                label1.Visible = true;
                textBox1.Visible = true;
               // label3.Text = "Enter Meter SR No";
               // dateTimePicker1.Visible = false;
               // button3.Visible = true;
               // comboBox2.Visible = true;

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sr = textBox1.Text; ;
                string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + sr + "'";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);
                //string gg="SELECT * FROM base.columns WHERE TABLE_NAME=GeneralTbl AND TABLE_SCHEMA=PUBLIC";
                //OleDbDataAdapter dscmd1 = new OleDbDataAdapter(gg, con);
                //DataTable ds1 = new DataTable();
                //dscmd1.Fill(ds1);
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][1].ToString();
                    if (mr != "" && r != "")
                    {
                        string mrr = mr + " " + r;
                        Array.Resize(ref mtraray, mtraray.Length + 1);

                        mtraray[mtraray.Length - 1] = mrr;
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    //listBox1.Items.Add(mtraray[i]);
                     listView1.Items.Add(mtraray[i]);
               
                }
                textBox1.Clear();
                textBox1.Clear();
                textBox1.Visible = true;
                comboBox2.Text = "";
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    treeView1.Nodes.Clear(); 
                   // listBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                            //listBox1.Items.Add(cmmtr);
                            treeView1.Nodes.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        //if (listBox1.Items.Count > 0)
                        //    listBox1.SelectedIndex = 0;

                        if (treeView1.Nodes.Count > 0)
                        {
                            // listBox1.SelectedIndex = 0;
                        }
                    }
                    textBox1.Clear();
                    textBox1.Visible = false;
                    label1.Visible = false;
                }
                con.Close();
            }
            else if (comboBox2.SelectedItem.ToString() == "MeterRTC")
            {
                label1.Visible = true;
                label1.Text = "Select RTC";
                textBox1.Visible = false;
                dateTimePicker1.Visible = true;
                button3.Visible = true;
               // button4.Visible = true;
              //  comboBox3.Visible = false;
            }
        }

        private void comboBox1_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            listView1.Visible = true;
            comboBox2.Items.Clear();
            treeView1.Nodes[0].Nodes.Clear();
            treeView2.Nodes[0].Nodes.Clear();
           // treeView1.Nodes.Clear();
            if (comboBox1.SelectedItem.ToString() == "CMRI_ID")
            {
                textBox1.Visible = false;
                dateTimePicker1.Visible = false;
                listView1.Visible = true;
                label1.Visible = false;
                comboBox2.Visible = false;

          
            }

            else if (comboBox1.SelectedItem.ToString() == "Make")
            {
                label1.Visible = true;
                textBox1.Visible = false;
                label1.Text = "Make";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                listView1.Visible = false;
                button2.Visible = true;
                comboBox2.Visible = true;
                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "SELECT distinct MeterDetail  FROM GeneralTbl ";
                //string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);

                mtraray = new string[0];

                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    // string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][0].ToString();
                    //  string mrr = mr + " " + r;
                    if (r != "")
                    {
                        Array.Resize(ref mtraray, mtraray.Length + 1);
                        mtraray[mtraray.Length - 1] = r;
                    }

                    // mtraray[mtraray.Length - 1] = mrr;
                }
                Array.Sort(mtraray);
                //   listView1.BackColor = Color.Gray;
                for (int i = 0; i < mtraray.Length; i++)
                {
                    //  listBox1.Items.Add(mtraray[i]);
                    comboBox2.Items.Add(mtraray[i]);
                }
            }

            else if (comboBox1.SelectedItem.ToString() == "Location")
            {
                label1.Visible = true;
                listView1.Visible = false;
                textBox1.Visible = true;
                comboBox2.Visible = false;
                label1.Text = "Location";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                button2.Visible = true;
                // comboBox3.Visible = false;
            }
            else if (comboBox1.SelectedItem.ToString() == "ConsumerID")
            {
                label1.Visible = true;
                listView1.Visible = false;
                textBox1.Visible = true;
                label1.Text = "ConsumerID";
                dateTimePicker1.Visible = false;
            }
            else if (comboBox1.SelectedItem.ToString() == "MeterRTC")
            {
                label1.Visible = true;
                label1.Text = "Select RTC";
                listView1.Visible = false;
                textBox1.Visible = false;
                comboBox2.Visible = false;
                dateTimePicker1.Visible = true;
                //button3.Visible = true;
                //button4.Visible = true;
                //comboBox3.Visible = false;
            }
            else if (comboBox1.SelectedItem.ToString() == "MeterSrNo")
            {
                label1.Visible = true;
                label1.Text = "Enter Meter Serial No.";
                listView1.Visible = false;
                textBox1.Visible = true;
                dateTimePicker1.Visible = false;

                ////listBox1.Items.Clear();
                //listView1.Items.Clear();
                //label1.Visible = true;
                //textBox1.Visible = true;
                //// label3.Text = "Enter Meter SR No";
                //// dateTimePicker1.Visible = false;
                //// button3.Visible = true;
                //// comboBox2.Visible = true;

                //con = new OleDbConnection(ConnectionString);
                //con.Open();
                //string sr = textBox1.Text; ;
                //string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + sr + "'";
                ////  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                //OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                //DataTable ds = new DataTable();
                //dscmd.Fill(ds);
                ////string gg="SELECT * FROM base.columns WHERE TABLE_NAME=GeneralTbl AND TABLE_SCHEMA=PUBLIC";
                ////OleDbDataAdapter dscmd1 = new OleDbDataAdapter(gg, con);
                ////DataTable ds1 = new DataTable();
                ////dscmd1.Fill(ds1);
                //for (int i = 0; i < ds.Rows.Count; i++)
                //{
                //    string mr = ds.Rows[i][0].ToString();
                //    string r = ds.Rows[i][1].ToString();
                //    if (mr != "" && r != "")
                //    {
                //        string mrr = mr + " " + r;
                //        Array.Resize(ref mtraray, mtraray.Length + 1);

                //        mtraray[mtraray.Length - 1] = mrr;
                //    }
                //}
                //Array.Sort(mtraray);
                //for (int i = 0; i < mtraray.Length; i++)
                //{
                //    //listBox1.Items.Add(mtraray[i]);
                //    listView1.Items.Add(mtraray[i]);

                //}
                //textBox1.Clear();
                //textBox1.Clear();
                //textBox1.Visible = true;
                //comboBox2.Text = "";
                //mtraray = new string[0];
                //if (ds.Rows.Count == 0)
                //{
                //    MessageBox.Show("No Records to Display");
                //    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                //    DataTable dt = new DataTable();
                //    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                //    da.Fill(dt);
                //    treeView1.Nodes.Clear();
                //    // listBox1.Items.Clear();
                //    for (int i = 0; i < dt.Rows.Count; i++)
                //    {
                //        mtrrtc = dt.Rows[i][0].ToString();
                //        mtrrtc1 = dt.Rows[i][1].ToString();
                //        if (mtrrtc != "" && mtrrtc1 != "")
                //        {
                //            cmmtr = mtrrtc + " " + mtrrtc1;
                //            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                //            //listBox1.Items.Add(cmmtr);
                //            treeView1.Nodes.Add(cmmtr);
                //            listView1.BackColor = Color.Gray;
                //        }
                //        //  listView1.Items.Add(cmmtr);
                //        //  listBox3.Items.Add(dt.Rows[i][0]);
                //        //if (listBox1.Items.Count > 0)
                //        //    listBox1.SelectedIndex = 0;

                //        if (treeView1.Nodes.Count > 0)
                //        {
                //            // listBox1.SelectedIndex = 0;
                //        }
                //    }
                //    textBox1.Clear();
                //    textBox1.Visible = false;
                //    label1.Visible = false;
                //}
                //con.Close();
            }
            else if (comboBox1.SelectedItem.ToString() == "MeterRTC")
            {
                label1.Visible = true;
                label1.Text = "Select RTC";
                textBox1.Visible = false;
                dateTimePicker1.Visible = true;
                button3.Visible = true;
                // button4.Visible = true;
                //  comboBox3.Visible = false;
            }
        }

        private void listView1_SelectedIndexChanged(object sender, EventArgs e)
        {

           // treeView1.Nodes.Clear();
           // int nodecount2 = treeView2.Nodes.Count;
            if (treeView1.Nodes.Count >= 1)
            {
                treeView1.Nodes[0].Nodes.Clear();
            }
            string cmriid = listView1.FocusedItem.Text.ToString();
            string sql = "SELECT * FROM CMRIID where Cmriid = '" + cmriid + "'";
            //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
            OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
            DataTable ds = new DataTable();
            dscmd.Fill(ds);
            //TreeNode newNode = new TreeNode("All Meter");
            //treeView1.Nodes.Add(newNode);
            for (int i = 0; i < ds.Rows.Count; i++)
            {
                string mr = ds.Rows[i][4].ToString();
                string query = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [Index] = " + mr + "";
                dscmd = new OleDbDataAdapter(query, con);
                DataTable ds1 = new DataTable();
                dscmd.Fill(ds1);

                for (int i1 = 0; i1 < ds1.Rows.Count; i1++)
                {
                    mtrrtc = ds1.Rows[i1][0].ToString();
                    mtrrtc1 = ds1.Rows[i1][1].ToString();
                    if (mtrrtc != "" && mtrrtc1 != "")
                    {
                        cmmtr = mtrrtc + " " + mtrrtc1;
                        //  cmmtr = mtrrtc + "  " + mtrrtc1;
                      //  listBox1.Items.Add(cmmtr);
                        treeView1.Nodes[0].Nodes.Add(cmmtr);
                    }
                    //  listView1.Items.Add(cmmtr);
                    //  listBox3.Items.Add(dt.Rows[i][0]);
                    if (treeView1.Nodes.Count > 0)
                    {
                       // listBox1.SelectedIndex = 0;
                    }
                }
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            //int nodecount= treeView2.Nodes.Count;
            if(treeView2.Nodes.Count>=1)
            {
                treeView2.Nodes[0].Nodes.Clear();
            }
              
            if (comboBox1.SelectedIndex != -1 && comboBox1.SelectedItem == "CMRI_ID")
            {
                if (listView1.Columns.Count != 1)
                {
                    header.Text = "CMRI_ID_SERIAL Number";
                    listView1.Columns.Add("CMRI_ID_SERIAL Number", 300);
                }
                //treeView2.Nodes.Clear();
               // int nodecount1 = treeView1.Nodes.Count;
                if (treeView1.Nodes.Count >= 1)
                {
                    treeView1.Nodes[0].Nodes.Clear();
                }
                // listBox1.Items.Clear();
                listView1.Items.Clear();

                //dateTimePicker1.Visible = false;
                //button3.Visible = true;

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "SELECT distinct Cmriid  FROM CMRIID ";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);

                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    // string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][0].ToString();
                    //  string mrr = mr + " " + r;
                    Array.Resize(ref mtraray, mtraray.Length + 1);
                    mtraray[mtraray.Length - 1] = r;

                    // mtraray[mtraray.Length - 1] = mrr;
                }
                Array.Sort(mtraray);
                listView1.BackColor = Color.Gray;
                for (int i = 0; i < mtraray.Length; i++)
                {
                    //  listBox1.Items.Add(mtraray[i]);

                    listView1.Items.Add(mtraray[i]);
                }
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    //listView1.

                }
                con.Close();
            }
            if (comboBox1.SelectedIndex != -1 && comboBox1.SelectedItem == "MeterSrNo")
            {
            //    treeView1.Nodes.Clear();
            //listBox1.Items.Clear();
            listView1.Items.Clear();
            label1.Visible = true;
            textBox1.Visible = true;
          //  int nodecount = treeView2.Nodes.Count;
            if (treeView1.Nodes.Count >= 1)
            {
                treeView1.Nodes[0].Nodes.Clear();
            }
            // label3.Text = "Enter Meter SR No";
            // dateTimePicker1.Visible = false;
            // button3.Visible = true;
            // comboBox2.Visible = true;
            //TreeNode newNode = new TreeNode("All Meter");
            //treeView1.Nodes.Add(newNode);

            con = new OleDbConnection(ConnectionString);
            con.Open();
            string sr = textBox1.Text; ;
            string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + sr + "'";
            //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
            OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
            DataTable ds = new DataTable();
            dscmd.Fill(ds);
            //string gg="SELECT * FROM base.columns WHERE TABLE_NAME=GeneralTbl AND TABLE_SCHEMA=PUBLIC";
            //OleDbDataAdapter dscmd1 = new OleDbDataAdapter(gg, con);
            //DataTable ds1 = new DataTable();
            //dscmd1.Fill(ds1);
            for (int i = 0; i < ds.Rows.Count; i++)
            {
                string mr = ds.Rows[i][0].ToString();
                string r = ds.Rows[i][1].ToString();
                if (mr != "" && r != "")
                {
                    string mrr = mr + " " + r;
                    Array.Resize(ref mtraray, mtraray.Length + 1);

                    mtraray[mtraray.Length - 1] = mrr;
                }
            }
            Array.Sort(mtraray);
            for (int i = 0; i < mtraray.Length; i++)
            {
                //listBox1.Items.Add(mtraray[i]);
               // listView1.Items.Add(mtraray[i]);
                treeView1.Nodes[0].Nodes.Add(mtraray[i]);

            }
            textBox1.Clear();
            textBox1.Clear();
            textBox1.Visible = true;
            comboBox2.Text = "";
            mtraray = new string[0];
            if (ds.Rows.Count == 0)
            {
                MessageBox.Show("No Records to Display");
                string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                DataTable dt = new DataTable();
                OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                da.Fill(dt);
                treeView1.Nodes.Clear();
                // listBox1.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    mtrrtc = dt.Rows[i][0].ToString();
                    mtrrtc1 = dt.Rows[i][1].ToString();
                    if (mtrrtc != "" && mtrrtc1 != "")
                    {
                        cmmtr = mtrrtc + " " + mtrrtc1;
                        //  cmmtr = mtrrtc + "  " + mtrrtc1;
                        //listBox1.Items.Add(cmmtr);
                        treeView1.Nodes.Add(cmmtr);
                        listView1.BackColor = Color.Gray;
                    }
                    //  listView1.Items.Add(cmmtr);
                    //  listBox3.Items.Add(dt.Rows[i][0]);
                    //if (listBox1.Items.Count > 0)
                    //    listBox1.SelectedIndex = 0;

                    if (treeView1.Nodes.Count > 0)
                    {
                        // listBox1.SelectedIndex = 0;
                    }
                }
                textBox1.Clear();
                textBox1.Visible = false;
                label1.Visible = false;
            }
            con.Close();

        }
            else if (comboBox1.SelectedIndex != -1 && comboBox1.SelectedItem == "Make")
            {
                //listBox1.Items.Clear();
              //  treeView1.Nodes.Clear();
                //listView1.Items.Clear();
                //label3.Visible = true;
                //textBox1.Visible = true;
                //label3.Text = "Enter Meter SR No";
                //dateTimePicker1.Visible = false;
                button3.Visible = true;
                //TreeNode newNode = new TreeNode("All Meter");
                //treeView1.Nodes.Add(newNode);
                if (treeView1.Nodes.Count >= 1)
                {
                    treeView1.Nodes[0].Nodes.Clear();
                }
                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sr = textBox1.Text; ;
                string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterDetail = '" + comboBox2.SelectedItem.ToString() + "'";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);
                //string gg="SELECT * FROM base.columns WHERE TABLE_NAME=GeneralTbl AND TABLE_SCHEMA=PUBLIC";
                //OleDbDataAdapter dscmd1 = new OleDbDataAdapter(gg, con);
                //DataTable ds1 = new DataTable();
                //dscmd1.Fill(ds1);
                mtraray = new string[0];
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][1].ToString();
                    if (mr != "" && r != "")
                    {
                        string mrr = mr + " " + r;
                        Array.Resize(ref mtraray, mtraray.Length + 1);

                        mtraray[mtraray.Length - 1] = mrr;
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    //listBox1.Items.Add(mtraray[i]);
                    treeView1.Nodes[0].Nodes.Add(mtraray[i]);
                    //      listView1.Items.Add(mtraray[i]);
                }
                textBox1.Clear();
                textBox1.Clear();
                //    textBox1.Visible = true;
                comboBox2.Text = "";
                comboBox2.Text = "";
                comboBox2.Visible = false;
                label1.Visible = false;
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                   // listBox1.Items.Clear();
                    treeView1.Nodes.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                         //   listBox1.Items.Add(cmmtr);
                            treeView1.Nodes[0].Nodes.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (treeView1.Nodes.Count > 0)
                        {
                            // listBox1.SelectedIndex = 0;
                        }

                    }
                    con.Close();
                }
                textBox1.Clear();
                textBox1.Visible = false;
                label1.Visible = false;
                comboBox2.Visible = false;
                label1.Visible = false;
                comboBox2.Items.Clear();
                con.Close();
            }
                 
            else if (comboBox1.SelectedItem.ToString() == "Location")
            {
                //treeView1.Nodes.Clear();
                listView1.Items.Clear();
                label1.Visible = true;
                textBox1.Visible = true;
                label1.Text = "Enter Location";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                //TreeNode newNode = new TreeNode("All Meter");
                //treeView1.Nodes.Add(newNode);
                if (treeView1.Nodes.Count >= 1)
                {
                    treeView1.Nodes[0].Nodes.Clear();
                }
                DataTable ds = new DataTable();
                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "Select [MeterserialNo] from UploadTxtfile where [Location] = '" + textBox1.Text + "'";
                //cmd = new OleDbCommand(sql, con);
                //string sr = Convert.ToString(cmd.ExecuteScalar());
                OleDbDataAdapter dscmd1 = new OleDbDataAdapter(sql, con);
                DataTable ds1 = new DataTable();
                dscmd1.Fill(ds1);
                for (int i1 = 0; i1 < ds1.Rows.Count; i1++)
                {

                    sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + ds1.Rows[i1][0].ToString() + "'";
                    //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                    OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                    ds = new DataTable();
                    dscmd.Fill(ds);

                    for (int i = 0; i < ds.Rows.Count; i++)
                    {
                        string mr = ds.Rows[i][0].ToString();
                        string r = ds.Rows[i][1].ToString();
                        if (mr != "" && r != "")
                        {
                            string mrr = mr + " " + r;
                            Array.Resize(ref mtraray, mtraray.Length + 1);

                            mtraray[mtraray.Length - 1] = mrr;
                        }
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    // listBox1.Items.Add(mtraray[i]);
                    //treeView1.Nodes.Add(mtraray[i]);
                    treeView1.Nodes[0].Nodes.Add(mtraray[i]);
                    //      listView1.Items.Add(mtraray[i]);
                }
                textBox1.Clear();
                // textBox1.Visible = false;
                comboBox2.Text = "";
                //  label3.Visible = false;
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    treeView1.Nodes.Clear();
                    //listBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                            //  listBox1.Items.Add(cmmtr);
                            treeView1.Nodes[0].Nodes.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (treeView1.Nodes.Count > 0)
                        {
                            // listBox1.SelectedIndex = 0;
                        }

                    }
                    textBox1.Clear();
                    textBox1.Visible = false;
                    label1.Visible = false;
                }
                con.Close(); ;
            }

            if (comboBox1.SelectedIndex != -1 && comboBox1.SelectedItem == "ConsumerID")
            {
              //  treeView1.Nodes.Clear();
                listView1.Items.Clear();
                label1.Visible = true;
                textBox1.Visible = true;
                label1.Text = "Enter ConsumerID";
                //dateTimePicker1.Visible = false;
                button3.Visible = true;
                //TreeNode newNode = new TreeNode("All Meter");
                //treeView1.Nodes.Add(newNode);
                if (treeView1.Nodes.Count >= 1)
                {
                    treeView1.Nodes[0].Nodes.Clear();
                }

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "Select [MeterserialNo] from UploadTxtfile where [ConsumerID] = '" + textBox1.Text + "'";
                cmd = new OleDbCommand(sql, con);
                string sr = Convert.ToString(cmd.ExecuteScalar());
                //string sr = textBox1.Text; ;
                sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + sr + "'";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][1].ToString();
                    if (mr != "" && r != "")
                    {
                        string mrr = mr + " " + r;
                        Array.Resize(ref mtraray, mtraray.Length + 1);

                        mtraray[mtraray.Length - 1] = mrr;
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    //treeView1.Nodes.Add(mtraray[i]);
                    treeView1.Nodes[0].Nodes.Add(mtraray[i]);
                    //  listBox1.Items.Add(mtraray[i]);
                    //      listView1.Items.Add(mtraray[i]);
                }
                textBox1.Clear();
                textBox1.Visible = true;
                comboBox2.Text = "";
                label1.Visible = true;
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    treeView1.Nodes.Clear();
                    //listBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;

                            treeView1.Nodes[0].Nodes.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (treeView1.Nodes.Count > 0)
                        {
                            // listBox1.SelectedIndex = 0;
                        }

                    }
                    textBox1.Clear();
                    textBox1.Visible = false;
                    label1.Visible = false;
                }
                con.Close(); ;
            }
            else if (comboBox1.SelectedItem.ToString() == "MeterRTC")
            {


              //  listBox1.Items.Clear();
                //   listView1.Items.Clear();
               // listBox1.Items.Clear();
               // treeView1.Nodes.Clear();
                label1.Visible = true;
                label1.Text = "Select RTC";
                textBox1.Visible = false;
                dateTimePicker1.Visible = true;
                button3.Visible = true;
                //TreeNode newNode = new TreeNode("All Meter");
                //treeView1.Nodes.Add(newNode);
                if (treeView1.Nodes.Count >= 1)
                {
                    treeView1.Nodes[0].Nodes.Clear();
                }
                // groupBox6.Visible = false; 
                //  groupBox2.Visible = false; 
                con = new OleDbConnection(ConnectionString);
                con.Open();
                //  string sr = textBox1.Text;
                string time = dateTimePicker1.Value.ToString();
                time = time.Replace("-", "/");
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };

                hh = time.Split(' ', '\r');
                string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where Date = '" + hh[0] + "'";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);
                // con.Close();
                //string[] editedarray2 = new string[ds.Rows.Count];
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][1].ToString();
                    if (mr != "" && r != "")
                    {
                        string mrr = mr + " " + r;
                        Array.Resize(ref mtraray, mtraray.Length + 1);
                        //   mtraray[mtraray.Length - 1] = r;
                        mtraray[mtraray.Length - 1] = mrr;
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    treeView1.Nodes[0].Nodes.Add(mtraray[i]);
                    //listBox1.Items.Add(mtraray[i]);
                    //  listView1.Items.Add(mtraray[i]);
                }
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                   // listBox1.Items.Clear();
                    //treeView1.Nodes.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                            //listBox1.Items.Add(cmmtr);
                            treeView1.Nodes[0].Nodes.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (treeView1.Nodes.Count > 0)
                        {
                            // listBox1.SelectedIndex = 0;
                        }
                    }
                }
                label1.Visible = true;
                dateTimePicker1.Visible = true;
                con.Close();
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            string time = dateTimePicker1.Value.ToString();
            time = time.Replace("-", "/");
        }

        private void button2_Click_1(object sender, EventArgs e)
        {

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }
        int j;
        int Indx;
        private void recoverToolStripMenuItem_Click(object sender, EventArgs e)
        {
            String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            OpenFileDialog openFile = new OpenFileDialog();
            openFile.DefaultExt = "text";
            // openFile.Filter = "txt files (*.text)|All files (*.*)|*.text";
            //openFile.Filter = "txt files (*.txt)|*.txt|All files (*.*)|*.*";
            // openFile.Filter = "txt files (*.txt)|*.txt|All files (*.*)|*.*";
            openFile.Filter = "All Files|*.*";
            openFile.Multiselect = true;
           // openFile.InitialDirectory = Application.StartupPath;
            openFile.InitialDirectory = "C:\\AEWBCS\\TANGEDCO_V1.0.1";  
            openFile.ShowDialog();
            string FileName1 = openFile.FileName;
            string[] FileName = openFile.SafeFileNames;
            //  string pth = "C:\\AEWBCS\\DLMSBCSTextfile\\" + FileName[y];
            string[] lines1 = File.ReadAllLines("" + FileName1 + "");
            bool Inst = false;
            bool Bill = false;
            bool Gen = false;
            bool Ldsyy = false;
            bool dayy = false;
            bool tamp = false;
            bool volttamp = false;
            bool currenttamp = false;
            bool trantamp = false;
            bool powertamp = false;
            bool traiff = false;
            bool cmri = false;
            con = new OleDbConnection(ConnectionString);
            con.Open();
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


        
            IndexValue = "INSERT INTO TODzones ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
            IndexValue = "INSERT INTO Programable_parameter ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
            IndexValue = "INSERT INTO TransStatus ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
            string sql = "Delete from CMRIID where [Index] = " + Indx + "";
            cmd = new OleDbCommand(sql, con);
            cmd.ExecuteScalar();
            IndexValue = "INSERT INTO CMRIID ([Index]) VALUES(" + Indx + ")";
            cmd = new OleDbCommand(IndexValue, con);
            cmd.ExecuteScalar();
          int BillIndex = 0;
            
           
            //IndexValue = "INSERT INTO Day_Load_Profile ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
            //cmd = new OleDbCommand(IndexValue, con);
            //cmd.ExecuteScalar();
            for (int i = 0; i < lines1.Length; i++)
            {
                if (lines1[i].Contains("CMRI"))
                {
                    if (lines1[i].Contains("CMRI End"))
                    {
                        cmri = false;

                    }
                    else
                    {
                        cmri = true;
                        //string IndexValue1 = "Select Max(LS_Index) from LoadSuervay";

                        //OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        //DataTable tempdtt1 = new DataTable();
                        //tempdaa1.Fill(tempdtt1);
                        ////  int BillIndex;
                        //if (tempdtt1.Rows[0][0].ToString() != "")
                        //{
                        //    int[] localIndexArray = new int[tempdtt1.Rows.Count];
                        //    for (int b = 0; b < tempdtt1.Rows.Count; b++)
                        //        localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                        //    BillIndex = 1;
                        //    if (localIndexArray.Length > 0)
                        //    {
                        //        Array.Sort(localIndexArray);
                        //        BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                        //    }
                        //}
                        //else
                        //{
                        //    BillIndex = 1;
                        //}
                        //IndexValue = "INSERT INTO LoadSuervay ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                        //cmd = new OleDbCommand(IndexValue, con);
                        //cmd.ExecuteScalar();
                        i++;
                    }
                }
                if (lines1[i].Contains("Load Survey"))
                {
                    if (lines1[i].Contains("Load Survey End"))
                    {
                        Ldsyy = false;

                    }
                    else
                    {
                        Ldsyy = true;
                        string IndexValue1 = "Select Max(LS_Index) from LoadSuervay";

                        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt1 = new DataTable();
                        tempdaa1.Fill(tempdtt1);
                      //  int BillIndex;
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
                        IndexValue = "INSERT INTO LoadSuervay ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                        cmd = new OleDbCommand(IndexValue, con);
                        cmd.ExecuteScalar();
                        i++;
                    }
                }
                if (lines1[i].Contains("Traiff"))
                {
                    if (lines1[i].Contains("Traiff End"))
                    {
                        traiff = false;

                    }
                    else
                    {
                        traiff = true;
                        i++;
                    }
                }
                if (lines1[i].Contains("Instant"))
                {
                    if (lines1[i].Contains("Instant End"))
                    {
                        BillIndex = 0;
                        Inst = false;

                    }
                    else
                    {
                        Inst = true;
                        IndexValue = "INSERT INTO Instantaneousprofile ([Index]) VALUES(" + Indx + ")";
                        cmd = new OleDbCommand(IndexValue, con);
                        cmd.ExecuteScalar();
                        i++;
                    }
                }
                if (lines1[i].Contains("POWER TAMPER"))
                {
                    if (lines1[i].Contains("POWER TAMPER End"))
                    {
                        BillIndex = 0;
                        powertamp = false;

                    }
                    else
                    {
                        powertamp = true;
                        string IndexValue1 = "Select Max(Temp_Index) from Power_Tmp_Log";

                        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt1 = new DataTable();
                        tempdaa1.Fill(tempdtt1);
                      //  int BillIndex;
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
                        i++;
                    }
                }
                if (lines1[i].Contains("TRANSCATION TAMPER"))
                {
                    if (lines1[i].Contains("TRANSCATION TAMPER End"))
                    {
                        BillIndex = 0;
                        trantamp = false;

                    }
                    else
                    {
                        trantamp = true;
                        string IndexValue1 = "Select Max(Temper_index) from transction_tamper";

                        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt1 = new DataTable();
                        tempdaa1.Fill(tempdtt1);
                     //   int BillIndex;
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
                        IndexValue = "INSERT INTO transction_tamper ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                        cmd = new OleDbCommand(IndexValue, con);
                        cmd.ExecuteScalar();
                        i++;
                    }
                }
                if (lines1[i].Contains("Other TAMPER"))
                {
                    if (lines1[i].Contains("Other TAMPER End"))
                    {
                        BillIndex = 0;
                        tamp = false;

                    }
                    else
                    {
                        tamp = true;
                        string IndexValue1 = "Select Max(Temper_index) from Temper_statusSort";

                        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt1 = new DataTable();
                        tempdaa1.Fill(tempdtt1);
                      //  int BillIndex;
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
                        i++;
                    }
                }
                if (lines1[i].Contains("VOLTAGE TAMPER"))
                {
                    if (lines1[i].Contains("VOLTAGE TAMPER End"))
                    {
                        BillIndex = 0;
                        volttamp = false;

                    }
                    else
                    {
                        volttamp = true;
                        string IndexValue1 = "Select Max(Temper_index) from Voltage_Temper_statusSort";

                        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt1 = new DataTable();
                        tempdaa1.Fill(tempdtt1);
                      //  int BillIndex;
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
                        i++;
                    }
                }
                if (lines1[i].Contains("CURRENT TAMPER"))
                {
                    if (lines1[i].Contains("CURRENT TAMPER End"))
                    {
                        BillIndex = 0;
                        currenttamp = false;

                    }
                    else
                    {
                        currenttamp = true;
                        string IndexValue1 = "Select Max(Temper_index) from Current_Temper_statusSort";

                        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt1 = new DataTable();
                        tempdaa1.Fill(tempdtt1);
                      //  int BillIndex;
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
                        i++;
                    }
                }
                if (lines1[i].Contains("DayLoad"))
                {
                    if (lines1[i].Contains("DayLoad End"))
                    {
                        BillIndex = 0;
                        dayy = false;

                    }
                    else
                    {
                        dayy = true;
                        string IndexValue1 = "Select Max(LS_Index) from Day_Load_Profile";

                        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt1 = new DataTable();
                        tempdaa1.Fill(tempdtt1);
                      //  int BillIndex;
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
                        i++;
                    }
                }

                if (lines1[i].Contains("General"))
                {
                    if (lines1[i].Contains("General End"))
                    {
                        Gen = false;

                    }
                    else
                    {
                        Gen = true;
                        i++;

                    }
                }
                if (lines1[i].Contains("Billing Profile"))
                {
                    if (lines1[i].Contains("Billing Profile End"))
                    {
                        BillIndex = 0;
                        Bill = false;

                    }
                    else
                    {
                        Bill = true;
                        string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile";

                        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt1 = new DataTable();
                        tempdaa1.Fill(tempdtt1);
                      //  int BillIndex;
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
                        IndexValue = "INSERT INTO Billing_Profile ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                        cmd = new OleDbCommand(IndexValue, con);
                        cmd.ExecuteScalar();
                        i++;
                    }
                }


                if (Inst)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 0; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');
                        if (allinst1.Length > 1 && allinst1[1]!="")
                        {
                            string query = "UPDATE Instantaneousprofile SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                            cmd = new OleDbCommand(query, con);
                            cmd.ExecuteScalar();
                        }
                    }
                }
                if (traiff)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 1; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');
                        if (allinst1.Length > 1 && allinst1[1] != "")
                        {
                            string query = "UPDATE TODzones SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                            cmd = new OleDbCommand(query, con);
                            cmd.ExecuteScalar();
                        }
                    }
                }
                if (Gen)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 0; j < allinst.Length - 1; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');
                        if (allinst1.Length > 1 && allinst1[1] != "")
                        {
                            string query = "UPDATE GeneralTbl SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                            cmd = new OleDbCommand(query, con);
                            cmd.ExecuteScalar();
                        }
                    }
                }
                if (cmri)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 0; j < allinst.Length - 1; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');
                        if (allinst1.Length > 1 && allinst1[1] != "")
                        {
                            string query = "UPDATE CMRIID SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                            cmd = new OleDbCommand(query, con);
                            cmd.ExecuteScalar();
                        }
                    }
                }
                if (tamp)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 1; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');

                        if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1]!="")
                        {
                            IndexValue = "UPDATE  Temper_statusSort SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [Temper_index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }
                        else
                        {
                            BillIndex++;
                            IndexValue = "INSERT INTO Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }

                }
                if (volttamp)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 1; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');

                        if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "")
                        {
                            IndexValue = "UPDATE  Voltage_Temper_statusSort SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [Temper_index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }
                        else
                        {
                            BillIndex++;
                            IndexValue = "INSERT INTO Voltage_Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }

                }
                if (currenttamp)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 1; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');

                        if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "")
                        {
                            IndexValue = "UPDATE  Current_Temper_statusSort SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [Temper_index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }
                        else
                        {
                            BillIndex++;
                            IndexValue = "INSERT INTO Current_Temper_statusSort ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }

                }
                if (trantamp)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 1; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');

                        if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "")
                        {
                            IndexValue = "UPDATE  transction_tamper SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [Temper_index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }
                        else
                        {
                            BillIndex++;
                            IndexValue = "INSERT INTO transction_tamper ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }

                }
                if (powertamp)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 1; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');

                        if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "")
                        {
                            IndexValue = "UPDATE  Power_Tmp_Log SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [Temp_Index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }
                        else
                        {
                            BillIndex++;
                            IndexValue = "INSERT INTO Power_Tmp_Log ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }

                }
                if (dayy)
                {

                    string[] allinst = lines1[i].Split(',');
                    for (j = 0; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');
                        if (allinst1.Length > 1)
                        {
                            if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                            {
                                IndexValue = "UPDATE  Day_Load_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [LS_Index] = (" + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }
                            else
                            {
                                BillIndex++;
                                IndexValue = "INSERT INTO Day_Load_Profile ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }
                        }

                    }

                }
                if (Bill)
                {
                    string[] allinst = lines1[i].Split(',');
                    for (j = 0; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');
                        if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                        {
                            IndexValue = "UPDATE  Billing_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }
                        else
                        {
                            BillIndex++;
                            IndexValue = "INSERT INTO Billing_Profile ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }

                }

                if (Ldsyy)
                {
                    string[] allinst = lines1[i].Split(',');
                    for (j = 1; j < allinst.Length; j++)
                    {
                        string[] allinst1 = allinst[j].Split('#');
                        if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "")
                        {
                            IndexValue = "UPDATE  LoadSuervay SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [LS_Index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }
                        else
                        {
                            BillIndex++;
                            IndexValue = "INSERT INTO LoadSuervay ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }

                }

            }

            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            TreeNode tNode;


            for (int y = 0; y < dt.Rows.Count; y++)
            {

                string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();
                // tNode = treeView1.Nodes.Add(mtrno);
                // tNode = treeView1.TopNode
                treeView1.Nodes[0].Nodes.Add(mtrno);


            }



            con.Close();
        }

        private void contextMenuStrip1_Opening(object sender, CancelEventArgs e)
        {

        }

        private void treeView3_DoubleClick(object sender, EventArgs e)
        {
            if (treeView3.SelectedNode.Text != "" && treeView3.SelectedNode.Text != null)
            {
                if (treeView3.SelectedNode.Text == "Phaser Diagram")
                // if (comboBox1.SelectedItem.ToString() == "Name Plate Details" || comboBox1.Text == "Name Plate Details")
                {
                    string mtr = "";
                    string gg = "";
                    DataSet ds = new DataSet();

                    string g = treeView1.SelectedNode.Text.ToString();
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
                    query = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";

                    OleDbCommand cmd1 = new OleDbCommand(query, con);
                    string reversephase = (cmd1.ExecuteScalar().ToString());

                    string sql1 = "SELECT [VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[Active power],[REACTIVE POWER(Kvar)] FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                    //Phaser cP = new Phaser(reversephase, mtr, gg, ds.Tables["Billing1"].Rows[0][0].ToString(), ds.Tables["Billing1"].Rows[0][1].ToString(), ds.Tables["Billing1"].Rows[0][2].ToString(), ds.Tables["Billing1"].Rows[0][3].ToString(), ds.Tables["Billing1"].Rows[0][4].ToString(), ds.Tables["Billing1"].Rows[0][5].ToString(), ds.Tables["Billing1"].Rows[0][6].ToString(), ds.Tables["Billing1"].Rows[0][7].ToString(), ds.Tables["Billing1"].Rows[0][8].ToString(), ds.Tables["Billing1"].Rows[0][9].ToString(), ds.Tables["Billing1"].Rows[0][10].ToString(), reversephase);
                    //cP.Show();
                    //con.Close();

                }
            
            else if (treeView3.SelectedNode.Text == "Load Surevy Profile Graph")
                // if (comboBox1.SelectedItem.ToString() == "Name Plate Details" || comboBox1.Text == "Name Plate Details")
                {
                    string mtr = "";
                    string gg = "";
                    DataSet ds = new DataSet();

                    string g = treeView1.SelectedNode.Text.ToString();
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

                    LoadSurveyGraph cp = new LoadSurveyGraph(g);
                    cp.Show();
                    //Phaser cP = new Phaser(reversephase, mtr, gg, ds.Tables["Billing1"].Rows[0][0].ToString(), ds.Tables["Billing1"].Rows[0][1].ToString(), ds.Tables["Billing1"].Rows[0][2].ToString(), ds.Tables["Billing1"].Rows[0][3].ToString(), ds.Tables["Billing1"].Rows[0][4].ToString(), ds.Tables["Billing1"].Rows[0][5].ToString(), ds.Tables["Billing1"].Rows[0][6].ToString(), ds.Tables["Billing1"].Rows[0][7].ToString(), ds.Tables["Billing1"].Rows[0][8].ToString(), ds.Tables["Billing1"].Rows[0][9].ToString(), ds.Tables["Billing1"].Rows[0][10].ToString(), reversephase);
                    //cP.Show();
                    //con.Close();
            
                
            }
                else if (treeView3.SelectedNode.Text == "Daily Load Profile Graph")
                // if (comboBox1.SelectedItem.ToString() == "Name Plate Details" || comboBox1.Text == "Name Plate Details")
                {
                    string mtr = "";
                    string gg = "";
                    DataSet ds = new DataSet();

                    string g = treeView1.SelectedNode.Text.ToString();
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

                    DailyGraph cp = new DailyGraph(g);
                    cp.Show();
                    //Phaser cP = new Phaser(reversephase, mtr, gg, ds.Tables["Billing1"].Rows[0][0].ToString(), ds.Tables["Billing1"].Rows[0][1].ToString(), ds.Tables["Billing1"].Rows[0][2].ToString(), ds.Tables["Billing1"].Rows[0][3].ToString(), ds.Tables["Billing1"].Rows[0][4].ToString(), ds.Tables["Billing1"].Rows[0][5].ToString(), ds.Tables["Billing1"].Rows[0][6].ToString(), ds.Tables["Billing1"].Rows[0][7].ToString(), ds.Tables["Billing1"].Rows[0][8].ToString(), ds.Tables["Billing1"].Rows[0][9].ToString(), ds.Tables["Billing1"].Rows[0][10].ToString(), reversephase);
                    //cP.Show();
                    //con.Close();

                }
            }
        }

        private void treeView3_AfterSelect(object sender, TreeViewEventArgs e)
        {

        }

        private void treeView2_NodeMouseDoubleClick(object sender, TreeNodeMouseClickEventArgs e)
        {

        }

        private void treeView2_MouseDoubleClick(object sender, MouseEventArgs e)
        {

        }

        private void crystalReportViewer1_Load_1(object sender, EventArgs e)
        {

        }
        }
}

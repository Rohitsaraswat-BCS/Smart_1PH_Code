using CrystalDecisions.CrystalReports;
using CrystalDecisions.CrystalReports.Engine;
using CrystalDecisions.Shared;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.OleDb;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;


namespace dlsm
{
    public partial class REPORT_VIEW : Form
    {
        public REPORT_VIEW()
        {
            InitializeComponent();
            this.FormClosed += REPORT_VIEW_FormClosed;
        }

        private void REPORT_VIEW_FormClosed(object sender, FormClosedEventArgs e)
        {
            JetAccess.Close(con);
            con = null;
            JetAccess.ReleasePool();
        }

        string mtrrtc = "", mtrrtc1 = "", cmmtr = "";
        //  string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\SMARTBCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        string dbpath = @"C:\AEWBCS\SMARTBCS\1PH\" + Login_Page.bcsversion;
        OleDbConnection con;
        OleDbCommand cmd;
        protected internal static string mtrnoss;
        public void easre()
        {
            con = new OleDbConnection(ConnectionString);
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
            //cmd = new OleDbCommand(dbQuery, c);
            //cmd.ExecuteNonQuery();
            MessageBox.Show("Erasing Data Successfull.......");
            con.Close();
        }
        void EnsureTreeRoot(TreeView tv, string text)
        {
            if (tv.Nodes.Count == 0)
                tv.Nodes.Add(new TreeNode(text));
        }

        void EnsureReportTrees()
        {
            EnsureTreeRoot(treeView1, "All Meter");
            EnsureTreeRoot(treeView2, "Reports");
            EnsureTreeRoot(treeView3, "Charts");
        }
        private void REPORT_VIEW_Load(object sender, EventArgs e)
        {

            this.Text = "Report_View  " + Login_Page.bcsversion + "  _ " + Login_Page.boardname;
            comboBox1.SelectedIndex = 0;
            comboBox4.SelectedIndex = 1;
            pictureBox1.Visible = false;

            label3.Text = dlsm.Login_Page.bcsver + "  " + "Logged in @ AEW";
            label4.Text = DateTime.Now.ToString("dd-MM-yyyy(hh-mm)");
            this.Location = new Point(0, 0);
            this.Size = Screen.PrimaryScreen.WorkingArea.Size;

            try
            {
                con = JetAccess.EnsureOpen(ConnectionString, con);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not open the report database. Close other BCS windows and try again.\n\n" + ex.Message, "Report View", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string board = dlsm.MDIParent1.boardd;
            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl  WHERE [RSDevice] = '" + board + "' order by [Index]";

            //string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            TreeNode tNode;

            EnsureReportTrees();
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
        void ColorNode(TreeNodeCollection nodes, System.Drawing.Color Color)
        {
            foreach (TreeNode child in nodes)
            {
                child.ForeColor = Color;
                if (child.Nodes != null && child.Nodes.Count > 0)
                    ColorNode(child.Nodes, Color);
            }
        }

        public void ColorChild(TreeNode nodes, int indx)
        {
            ColorNode(nodes.Nodes, Color.Green);

        }
        TreeNode tNode;
        Int32 ki;
        TreeNode lastMeterNode; string mtrnoo;
        // Runs ExecuteScalar and, if Access rejects the SQL, logs the exact statement (ERROR_LOG\report_sql_error.txt)
        // and includes it in the exception text, so "No value given for one or more required parameters" can be traced.
        private object ExecScalarLogged(OleDbCommand c)
        {
            try
            {
                return c.ExecuteScalar();
            }
            catch (OleDbException ex)
            {
                string msg = "SQL FAILED: " + c.CommandText + "\r\n" + ex.Message;
                try
                {
                    Directory.CreateDirectory(@"C:\AEWBCS\SMARTBCS\1PH\ERROR_LOG");
                    File.AppendAllText(@"C:\AEWBCS\SMARTBCS\1PH\ERROR_LOG\report_sql_error.txt", DateTime.Now.ToString() + "  " + msg + "\r\n\r\n");
                }
                catch { }
                throw new Exception(msg, ex);
            }
        }

        private void treeView1_NodeMouseDoubleClick(object sender, TreeNodeMouseClickEventArgs e)
        {
            string version = dlsm.Login_Page.bcsver;
            pictureBox1.Visible = true;
            //if (ki != null)
            //{
            //    treeView1.Nodes[0].Nodes[ki].BackColor = Color.Linen;
            //}
            TreeNode clicked = e.Node ?? treeView1.SelectedNode;
            if (clicked == null)
                return;
            if (clicked.Parent == null || clicked.Text == "All Meter")
                return;

            try
            {
                if (lastMeterNode != null && lastMeterNode.TreeView != null)
                    lastMeterNode.BackColor = Color.Linen;
            }
            catch
            {
            }
            mtrnoo = treeView1.SelectedNode.Text.ToString();
            lastMeterNode = clicked;
            ki = clicked.Index;
            clicked.BackColor = Color.Yellow;

            EnsureTreeRoot(treeView2, "...Reports");
            EnsureTreeRoot(treeView3, "...Charts");
            treeView2.Nodes[0].Nodes.Clear();
            treeView3.Nodes[0].Nodes.Clear();
            progressBar1.Visible = false;
            RecoverProgressBar.Visible = false;
            // listView1.Visible = false;
            if (treeView1.SelectedNode != null)
            {
                ki = Convert.ToInt32(treeView1.SelectedNode.Index.ToString());

                treeView1.Nodes[0].Nodes[ki].BackColor = Color.Yellow;


                string g = (treeView1.SelectedNode.Text.ToString());
                mtrnoss = g;
                // string g = (treeView1.SelectedNode.Parent.FirstNode.Text.ToString());
                JetAccess.Close(con);
                con = null;
                string login = "";
                string mtr = "";
                string gg = "";
                string passWd = "aewsiddhant";
                DataSet ds = new DataSet();

                if (g.ToString() != "" && g.ToString() != "All Meter")
                {
                    // string g = listBox1.SelectedItem.ToString();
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

                    try
                    {
                        con = JetAccess.EnsureOpen(ConnectionString, con);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Could not open the report database. Close unused report windows and try again.\n\n" + ex.Message, "Report View", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    string select_table = "SELECT Location FROM consumer_report where [MeterserialNo] ='" + mtr + "'";
                    //  string select_table = "SELECT Location FROM consumer_report where MeterserialNo LIKE'" + serialno + "'";
                    OleDbCommand cmd = new OleDbCommand(select_table, con);
                    string ConsumerLocation = (String)ExecScalarLogged(cmd);
                    string repeat = (String)ExecScalarLogged(cmd);

                    if (ConsumerLocation == null)
                        //  ConsumerLocation = " BHOPAL";
                        ConsumerLocation = "NA";
                    string select_table1 = "SELECT ConsumerID FROM consumer_report where [MeterserialNo] = '" + mtr + "'";
                    // string select_table1 = "SELECT ConsumerID FROM consumer_report where MeterserialNo LIKE'" + serialno + "'";
                    cmd = new OleDbCommand(select_table1, con);
                    string ConsumerId = (String)ExecScalarLogged(cmd);
                    if (ConsumerId == null)
                        // ConsumerId = "BHOPAL";
                        ConsumerId = "NA";
                    select_table1 = "SELECT ConsumerName FROM consumer_report where [MeterserialNo]='" + mtr + "'";
                    // string select_table1 = "SELECT ConsumerID FROM consumer_report where MeterserialNo LIKE'" + serialno + "'";
                    cmd = new OleDbCommand(select_table1, con);
                    string Consumername = (String)ExecScalarLogged(cmd);
                    if (Consumername == null)
                        // ConsumerId = "BHOPAL";
                        Consumername = "NA";
                    if (repeat == null)
                    {
                        //string IValue1 = "INSERT INTO consumer_report  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
                        //cmd = new OleDbCommand(IValue1, con);
                        //cmd.ExecuteReader();
                        string select_table11 = "SELECT Location FROM UploadTxtfile where [MeterserialNo] ='" + mtr + "'";
                        cmd = new OleDbCommand(select_table11, con);
                        string ConsumerLocation1 = (String)ExecScalarLogged(cmd);
                        string repeat1 = (String)ExecScalarLogged(cmd);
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
                            // string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
                            cmd = new OleDbCommand(IValue, con);
                            cmd.ExecuteReader();
                            IValue = "UPDATE consumer_report SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "') ,[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo] ='" + mtr + "'";
                            // string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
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
                    string checkindbill1 = (ExecScalarLogged(cmd1).ToString());
                    version = dlsm.Login_Page.bcsver;
                    string query1y = "UPDATE GeneralTbl SET [BCSVersion]=('" + version + "') WHERE [Index]=(" + checkindbill1 + ")";
                    cmd = new OleDbCommand(query1y, con);
                    ExecScalarLogged(cmd);


                    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                    da.Fill(ds, "GeneralTbl");
                    sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql, con);
                    da.Fill(ds, "Cmri");


                    string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Instant");
                    if (ds.Tables["GeneralTbl"].Rows.Count >= 1 && ds.Tables[0].Rows[0][0].ToString() != "")
                    {
                        if (ds.Tables["Cmri"].Rows.Count >= 1 && ds.Tables["Cmri"].Rows[0][0].ToString() == "DIRECT-METER")
                        {
                            treeView2.Nodes[0].Nodes.Add("Name Plate Details");
                        }
                        else
                        {
                            // comboBox1.Items.Add("Name Plate Details");
                            treeView2.Nodes[0].Nodes.Add("Name Plate Details");
                        }
                    }
                    string minvolt;
                    sql1 = "SELECT MinVoltage FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");

                    string[] rcvArray111 = new string[53] { "Class1v0:DATA(0.0.42.0.0.255)", "Class1v0:DATA(0.0.96.1.0.255)", "Class1v0:DATA(0.0.96.1.1.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(1.0.0.2.0.255)", "Class1v0:DATA(0.0.94.91.9.255)", "Class1v0:DATA(1.0.0.4.2.255)", "Class1v0:DATA(1.0.0.4.3.255)", "Class1v0:DATA(0.0.94.91.11.255)", "Class1v0:DATA(0.0.94.91.12.255)", "Class1v0:DATA(0.0.96.1.4.255)", "Class1v0:DATA(1.0.0.8.0.255)", "Class1v0:DATA(1.0.0.8.4.255)", "Class1v0:DATA(0.0.96.7.0.255)", "Class1v0:DATA(0.0.94.91.0.255)", "Class1v0:DATA(0.0.0.1.0.255)", "Class1v0:DATA(0.0.0.1.1.255)", "Class1v0:DATA(0.0.96.2.0.255)", "Class1v0:DATA(0.0.96.11.0.255)", "Class1v0:DATA(0.0.96.11.1.255)", "Class1v0:DATA(0.0.96.11.2.255)", "Class1v0:DATA(0.0.96.11.3.255)", "Class1v0:DATA(0.0.96.11.4.255)", "Class1v0:DATA(0.0.96.11.5.255)", "Class1v0:DATA(1.0.96.5.0.255)", "Class1v0:DATA(1.0.96.5.1.255)", "Class1v0:DATA(1.0.96.5.2.255)", "Class1v0:DATA(1.0.0.8.5.255)", "Class1v0:DATA(1.0.96.5.21.255)", "Class8v0:Clock(0.0.1.0.0.255)(with Action)", "Class17v0:Association LN(0.0.41.0.0.255)(with Action)", "Class20v0:Active Calender(0.0.13.0.0.255)(with Action)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class23v1:DATA(0.0.22.0.0.255)", "Class22v0:Single action schedule(0.0.15.0.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.3.255)(with Action)", "Class7v1:Proflie generic(1.0.99.2.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.5.255)(with Action)", "Class7v1:Proflie generic(1.0.98.1.0.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.6.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.7.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.0.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.1.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.2.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.3.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.4.255)(with Action)", "Class7v1:Proflie generic(0.0.99.98.5.255)(with Action)", "Class7v1:Proflie generic(0.0.94.91.10.255)(with Action)", "Class7v1:Proflie generic(1.0.94.91.4.255)(with Action)", "Class7v1:Proflie generic(1.0.99.1.0.255)(with Action)" };


                    if (ds.Tables["Instant"].Rows.Count >= 1 && ds.Tables["Instant"].Rows[0][1].ToString() != "")
                    {

                        // comboBox1.Items.Add("Instantaneous Profile");
                        tNode = treeView2.Nodes[0].Nodes.Add("Instantaneous Profile");
                        if (ds.Tables["GeneralTbl"].Rows[0][7].ToString() == "3P-4W Whole Current Meter")
                        {
                            // button5.Visible = true;
                            treeView3.Nodes[0].Nodes.Add("Phaser Diagram");

                        }

                    }

                    ds = new DataSet();
                    sql1 = "SELECT * FROM MDBilling_Profile WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "mdBilling1");
                    if (ds.Tables["mdBilling1"].Rows.Count >= 1)
                    {
                        string sk = "Delete * From MDBilling_Profile_Up";
                        cmd = new OleDbCommand(sk, con);
                        cmd.ExecuteReader();

                        string[] arryy = new string[13] { "Present", "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12" };

                        int BillIndex1 = 1;
                        ////      if (tempdtt11.Rows[0][0].ToString() != "")
                        ////      {
                        ////          int[] localIndexArray = new int[tempdtt11.Rows.Count];
                        ////          for (int b = 0; b < tempdtt11.Rows.Count; b++)
                        ////              localIndexArray[b] = Convert.ToInt32(tempdtt11.Rows[b][0]);

                        ////          BillIndex1 = 1;
                        ////          if (localIndexArray.Length > 0)
                        ////          {
                        ////              Array.Sort(localIndexArray);
                        ////              BillIndex1 = localIndexArray[localIndexArray.Length - 1] + 1;
                        ////          }
                        ////      }
                        ////      else
                        ////      {
                        ////          BillIndex1 = 1;
                        ////      }


                        for (int Rnum1 = 0; Rnum1 < ds.Tables["mdBilling1"].Rows.Count; Rnum1++)
                        {
                            string IndexValue = "INSERT INTO MDBilling_Profile_up ([Temp_Index],[Index],[History]) VALUES(" + BillIndex1 + "," + ds.Tables["mdBilling1"].Rows[Rnum1]["Index"].ToString() + ",'" + arryy[Rnum1].ToString() + "')";
                            cmd = new OleDbCommand(IndexValue, con);
                            ExecScalarLogged(cmd);
                            IndexValue = "UPDATE  MDBilling_Profile_up SET [Billing Date]=('" + ds.Tables["mdBilling1"].Rows[Rnum1]["Billing Date"].ToString() + "'),[Cumulative Active Maximum Demand(I)]=('" + ds.Tables["mdBilling1"].Rows[Rnum1]["Cumulative Active Maximum Demand(I)"].ToString() + "'),[Cumulative Active Maximum Demand(E)]=('" + ds.Tables["mdBilling1"].Rows[Rnum1]["Cumulative Active Maximum Demand(E)"].ToString() + "'),[Cumulative Apparent Maximum Demand(I)]=('" + ds.Tables["mdBilling1"].Rows[Rnum1]["Cumulative Apparent Maximum Demand(I)"].ToString() + "'),[Cumulative Apparent Maximum Demand(E)]=('" + ds.Tables["mdBilling1"].Rows[Rnum1]["Cumulative Apparent Maximum Demand(E)"].ToString() + "') WHERE [Index]=(" + ds.Tables["mdBilling1"].Rows[Rnum1]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            ExecScalarLogged(cmd);
                            BillIndex1++;
                        }
                        ////      for (Rnumm = ds.Tables["mdBilling1"].Rows.Count - 1; Rnumm >= 0; Rnumm--)
                        ////      {
                        ////          string IndexValue = "INSERT INTO MDBilling_Profile_up ([Temp_Index],[Index],[History]) VALUES(" + BillIndex1 + "," + ds.Tables["mdBilling1"].Rows[Rnumm]["Index"].ToString() + ",'" + arryy[Rnumm].ToString() + "')";
                        ////          cmd = new OleDbCommand(IndexValue, con);
                        ////          cmd.ExecuteScalar();
                        ////          // DataRow dr = dt.NewRow();
                        ////          for (Cnum = 2; Cnum < ds.Tables["mdBilling1"].Columns.Count; Cnum++)
                        ////          {
                        ////              string name = ds.Tables["mdBilling1"].Columns[Cnum].ColumnName.ToString();
                        ////              if (name != "History" && name != "Timesec")
                        ////              {
                        ////                  IndexValue = "UPDATE  MDBilling_Profile_up SET [" + name + "]=('" + ds.Tables["mdBilling1"].Rows[Rnumm][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["mdBilling1"].Rows[Rnumm]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";
                        ////                  cmd = new OleDbCommand(IndexValue, con);
                        ////                  cmd.ExecuteScalar();

                        ////              }
                        ////          }

                        ////          BillIndex1++;
                        ////      }
                        if (ds.Tables["mdBilling1"].Rows.Count >= 1 && ds.Tables["mdBilling1"].Rows[0][0].ToString() != "")
                        {
                            tNode = treeView2.Nodes[0].Nodes.Add("MD Billing Profile");
                        }
                    }
                    string sl1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sl1, con);
                    da.Fill(ds, "Instant");

                    //inst//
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

                    for (int Cnum = 0; Cnum < ds.Tables["Instant"].Columns.Count; Cnum++)
                    {
                        string name = ds.Tables["Instant"].Columns[Cnum].ColumnName.ToString();


                        if (name != "History" && name != "Timesec" && name != "Index")
                        {
                            if (name != "" && ds.Tables["Instant"].Rows[Rnum][Cnum].ToString() != "")
                            {
                                string InValue = "INSERT INTO Install ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["Instant"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(InValue, con);
                                ExecScalarLogged(cmd);
                                string IndexValue = "UPDATE  Install SET [Parameter]=('" + name + "') WHERE [Index]=(" + ds.Tables["Instant"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";
                                // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                ObisCode(name);

                                IndexValue = "UPDATE  Install SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["Instant"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";
                                // string IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";    
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                ObisCodeunitinst(name);
                                string vl = ds.Tables["Instant"].Rows[Rnum][Cnum].ToString();
                                vl = vl + " " + data;
                                IndexValue = "UPDATE  Install SET [Current Bill]=('" + vl.ToString() + "') WHERE [Index]=(" + ds.Tables["Instant"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                //  IndexValue = "UPDATE  Install SET [Current Bill]=('" + ds.Tables["Instant"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Instant"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                Bi1++;
                            }

                        }

                    }

                    string str41 = "SELECT [Cumulative Billing Count] FROM Instantaneousprofile WHERE [Index]=(" + checkindbill1 + ")";
                    cmd = new OleDbCommand(str41, this.con);
                    string str87 = ExecScalarLogged(cmd).ToString();

                    ds = new DataSet();
                    string[] arry = new string[13] { "Present", "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12" };
                    ///sorting for time//
                    ///
                    if (comboBox4.SelectedIndex == 0)
                    {
                        sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";

                    }
                    else
                    {
                        sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";

                    }

                    da = new OleDbDataAdapter(sql1, con);

                    da.Fill(ds, "Billing12");

                    if (ds.Tables["Billing12"].Rows.Count >= 1)
                    {
                        // string hf = "Select Min(Temp_Index) FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                        // OleDbCommand cmd113 = new OleDbCommand(hf, con);
                        // Int32 bill12 = Int32.Parse((cmd113.ExecuteScalar().ToString()));
                        ////  Rnum;
                        // int Cnum;
                        // string dbQuery1 = "DELETE * FROM Billing_Profile_up";
                        // cmd = new OleDbCommand(dbQuery1, con);
                        // cmd.ExecuteNonQuery();
                        // string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile_up";
                        // //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                        // OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
                        // DataTable tempdtt11 = new DataTable();
                        // tempdaa11.Fill(tempdtt11);
                        // int BillIndex1;
                        // if (tempdtt11.Rows[0][0].ToString() != "")
                        // {
                        //     int[] localIndexArray = new int[tempdtt11.Rows.Count];
                        //     for (int b = 0; b < tempdtt11.Rows.Count; b++)
                        //         localIndexArray[b] = Convert.ToInt32(tempdtt11.Rows[b][0]);

                        //     BillIndex1 = 1;
                        //     if (localIndexArray.Length > 0)
                        //     {
                        //         Array.Sort(localIndexArray);
                        //         BillIndex1 = localIndexArray[localIndexArray.Length - 1] + 1;
                        //     }
                        // }
                        // else
                        // {
                        //     BillIndex1 = 1;
                        // }


                        // //for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                        // for (Rnum = ds.Tables["Billing12"].Rows.Count-1; Rnum >= 0; Rnum--)
                        // {
                        //     string IndexValue = "INSERT INTO Billing_Profile_up ([Temp_Index],[Index],[History]) VALUES(" + bill12 + "," + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ",'" + arry[Rnum].ToString() + "')";
                        //     cmd = new OleDbCommand(IndexValue, con);
                        //     cmd.ExecuteScalar();
                        //     // DataRow dr = dt.NewRow();
                        //     for (Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                        //     {
                        //         string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                        //         if (name != "History" && name != "Timesec")
                        //         {
                        //             IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
                        //             cmd = new OleDbCommand(IndexValue, con);
                        //             cmd.ExecuteScalar();

                        //         }
                        //     }

                        //     bill12++;
                        // }
                        //mode//

                        /////billcombine//
                        string dbQuery1 = "DELETE * FROM Billing_Profile2";
                        cmd = new OleDbCommand(dbQuery1, con);
                        cmd.ExecuteNonQuery();
                        Int32 Cnum = 0;
                        string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile2";

                        OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt11 = new DataTable();
                        tempdaa11.Fill(tempdtt11);
                        Int32 BillIndex1 = 0;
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
                        string query11y = "UPDATE GeneralTbl SET [ResetCount]=('" + ds.Tables["Billing12"].Rows.Count.ToString() + "') WHERE [Index]=(" + Indx + ")";
                        cmd = new OleDbCommand(query11y, con);
                        ExecScalarLogged(cmd);
                        for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                        {


                            for (Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                            {
                                string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                                if (name != "History" && Rnum == 0 && name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "" && name != "Timesec")
                                {
                                    string IndexValue = "INSERT INTO Billing_Profile2 ([Temp_Index],[Index]) VALUES(" + BillIndex1 + "," + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    ExecScalarLogged(cmd);
                                    hissss = "Current Bill";
                                }

                                if (name != "History" && name != "Timesec")
                                {
                                    if (name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "")
                                    {
                                        string IndexValue = "UPDATE  Billing_Profile2 SET [Parameter]=('" + name + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        ExecScalarLogged(cmd);
                                        ObisCode(name);
                                        IndexValue = "UPDATE  Billing_Profile2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        ExecScalarLogged(cmd);
                                        IndexValue = "UPDATE  Billing_Profile2 SET [" + hissss + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        ExecScalarLogged(cmd);
                                        if (hissss == "Bill1" && name == "Billing Date")
                                        {
                                            string que = "UPDATE GeneralTbl SET [Lastresettime]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(que, con);
                                            ExecScalarLogged(cmd);
                                        }
                                        if (hissss == "Current Bill" && name == "Cumulative Billing Count")
                                        {
                                            string vll = "--";
                                            // string sqll = "UPDATE  Billing_Profile SET [Cumulative Billing Count] =('" + vll + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                            IndexValue = "UPDATE  Billing_Profile2 SET [" + hissss + "]=('" + vll.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                            cmd = new OleDbCommand(IndexValue, con);
                                            ExecScalarLogged(cmd);

                                        }
                                        if (hissss == "Bill1" && name == "Cumulative Billing Count")
                                        {
                                            string vll = (str87);
                                            // string vll = "--";
                                            // string sqll = "UPDATE  Billing_Profile SET [Cumulative Billing Count] =('" + vll + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                            IndexValue = "UPDATE  Billing_Profile2 SET [" + hissss + "]=('" + vll.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                            cmd = new OleDbCommand(IndexValue, con);

                                            ExecScalarLogged(cmd);

                                        }
                                        else if ((hissss == "Bill2" || hissss == "Bill3" || hissss == "Bill4" || hissss == "Bill5" || hissss == "Bill6" || hissss == "Bill7" || hissss == "Bill8" || hissss == "Bill9" || hissss == "Bill10" || hissss == "Bill11" || hissss == "Bill12") && name == "Cumulative Billing Count")
                                        {
                                            // string vll = (Convert.ToInt32(str87) - 1).ToString();
                                            str87 = (Convert.ToInt32(str87) - 1).ToString();
                                            // string vll = "--";
                                            // string sqll = "UPDATE  Billing_Profile SET [Cumulative Billing Count] =('" + vll + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                            IndexValue = "UPDATE  Billing_Profile2 SET [" + hissss + "]=('" + str87.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                            cmd = new OleDbCommand(IndexValue, con);

                                            ExecScalarLogged(cmd);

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
                    if (ds.Tables["Billing12"].Rows.Count == 1)
                    {
                        string vl = "--";
                        string que = "UPDATE GeneralTbl SET [Lastresettime]=('" + vl + "') WHERE [Index]=(" + Indx + ")";
                        cmd = new OleDbCommand(que, con);
                        ExecScalarLogged(cmd);
                    }

                    if (ds.Tables["Billing12"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(RPh)"].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(YPh)"].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(BPh)"].ToString() != "")
                    {

                        tNode = treeView2.Nodes[0].Nodes.Add("Billing Profile");
                        //  programch = true;
                    }
                    else if (ds.Tables["Billing12"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                    {
                        // comboBox1.Items.Add("Billing Profile");
                        tNode = treeView2.Nodes[0].Nodes.Add("Billing Profile");
                    }
                    //  }
                    ///export 
                    ds = new DataSet();

                    sql1 = "SELECT * FROM Billing_Profile_Export WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                    //  sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);

                    da.Fill(ds, "Billing12");

                    if (ds.Tables["Billing12"].Rows.Count >= 1)
                    {

                        string dbQuery1 = "DELETE * FROM Billing_Profile2_Export";
                        cmd = new OleDbCommand(dbQuery1, con);
                        cmd.ExecuteNonQuery();
                        Int32 Cnum = 0;
                        string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile2_Export";

                        OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
                        DataTable tempdtt11 = new DataTable();
                        tempdaa11.Fill(tempdtt11);
                        Int32 BillIndex1 = 0;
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
                        string query11y = "UPDATE GeneralTbl SET [ResetCount]=('" + ds.Tables["Billing12"].Rows.Count.ToString() + "') WHERE [Index]=(" + Indx + ")";
                        cmd = new OleDbCommand(query11y, con);
                        ExecScalarLogged(cmd);
                        for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                        {


                            for (Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                            {
                                string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                                if (name != "History" && Rnum == 0 && name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "" && name != "Timesec")
                                {
                                    string IndexValue = "INSERT INTO Billing_Profile2_Export ([Temp_Index],[Index]) VALUES(" + BillIndex1 + "," + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    ExecScalarLogged(cmd);
                                    hissss = "Current Bill";
                                }

                                if (name != "History" && name != "Timesec")
                                {
                                    if (name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "")
                                    {
                                        string IndexValue = "UPDATE  Billing_Profile2_Export SET [Parameter]=('" + name + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        ExecScalarLogged(cmd);
                                        ObisCode(name);
                                        IndexValue = "UPDATE  Billing_Profile2_Export SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        ExecScalarLogged(cmd);
                                        IndexValue = "UPDATE  Billing_Profile2_Export SET [" + hissss + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        ExecScalarLogged(cmd);
                                        if (hissss == "Bill1" && name == "Billing Date")
                                        {
                                            string que = "UPDATE GeneralTbl SET [Lastresettime]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(que, con);
                                            ExecScalarLogged(cmd);
                                        }
                                        if (hissss == "Current Bill" && name == "Cumulative Billing Count")
                                        {
                                            string vll = "--";
                                            // string sqll = "UPDATE  Billing_Profile SET [Cumulative Billing Count] =('" + vll + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                            IndexValue = "UPDATE  Billing_Profile2_Export SET [" + hissss + "]=('" + vll.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";
                                            cmd = new OleDbCommand(IndexValue, con);
                                            ExecScalarLogged(cmd);

                                        }
                                        if (hissss == "Bill1" && name == "Cumulative Billing Count")
                                        {
                                            string vll = (str87);
                                            // string vll = "--";
                                            // string sqll = "UPDATE  Billing_Profile SET [Cumulative Billing Count] =('" + vll + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                            IndexValue = "UPDATE  Billing_Profile2_Export SET [" + hissss + "]=('" + vll.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                            cmd = new OleDbCommand(IndexValue, con);

                                            ExecScalarLogged(cmd);

                                        }
                                        else if ((hissss == "Bill2" || hissss == "Bill3" || hissss == "Bill4" || hissss == "Bill5" || hissss == "Bill6" || hissss == "Bill7" || hissss == "Bill8" || hissss == "Bill9" || hissss == "Bill10" || hissss == "Bill11" || hissss == "Bill12") && name == "Cumulative Billing Count")
                                        {
                                            // string vll = (Convert.ToInt32(str87) - 1).ToString();
                                            str87 = (Convert.ToInt32(str87) - 1).ToString();
                                            // string vll = "--";
                                            // string sqll = "UPDATE  Billing_Profile SET [Cumulative Billing Count] =('" + vll + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                            IndexValue = "UPDATE  Billing_Profile2_Export SET [" + hissss + "]=('" + str87.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + BillIndex1 + ")";

                                            cmd = new OleDbCommand(IndexValue, con);

                                            ExecScalarLogged(cmd);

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
                    if (ds.Tables["Billing12"].Rows.Count == 1)
                    {
                        string vl = "--";
                        string que = "UPDATE GeneralTbl SET [Lastresettime]=('" + vl + "') WHERE [Index]=(" + Indx + ")";
                        cmd = new OleDbCommand(que, con);
                        ExecScalarLogged(cmd);
                    }
                    if (Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "RND")
                    {
                        if (ds.Tables["Billing12"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(RPh)"].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(YPh)"].ToString() != "" && ds.Tables["Billing12"].Rows[0]["POH(BPh)"].ToString() != "")
                        {

                            tNode = treeView2.Nodes[0].Nodes.Add("Billing Profile Export");
                            //  programch = true;
                        }
                        else if (ds.Tables["Billing12"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                        {
                            // comboBox1.Items.Add("Billing Profile");
                            tNode = treeView2.Nodes[0].Nodes.Add("Billing Profile Export");
                        }
                    }

                    decimal[] arr_kwh = new decimal[0];
                    decimal[] arr_kwhexport = new decimal[0];
                    decimal[] arr_kvah = new decimal[0];
                    decimal[] arr_kvahexport = new decimal[0];
                    try
                    {
                        // Keep the same open connection (do not replace with a pooled raw connection).
                        con = JetAccess.EnsureOpen(ConnectionString, con);
                        sql1 = "";
                        ds = new DataSet();
                        if (comboBox4.SelectedIndex == 0)
                        {
                            sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing2");
                        }
                        else
                        {
                            // sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + " order by  [Timesec] ASC";
                            sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing2");
                        }


                        string dbQuery1 = "DELETE * FROM Day_Load_Profile_up";
                        cmd = new OleDbCommand(dbQuery1, con);
                        cmd.ExecuteNonQuery();

                        int BillIndex1 = 1;
                        string kwhh = "";
                        string kvahh = "";
                        string kwhhexport = "";
                        string kvahhexport = "";
                        string consumptionkvarhlagimport = "";
                        string consumptionkvarhleadimport = "";
                        string consumptionkvarhleadexport = "";
                        string consumptionkvarhlagexport = "";
                        string day = "";
                        string month = "";
                        string year = "";
                        Rnum = 0;
                        if (ds.Tables["Billing2"].Rows.Count >= 1)
                        {
                            string skk = "Delete * From Day_Load_Profile_up";
                            cmd = new OleDbCommand(skk, con);
                            cmd.ExecuteReader();
                            string nwcmdd = "";
                            if (comboBox4.SelectedIndex == 1)
                            {

                                //nwcmdd = "insert into [Day_Load_Profile_up] select [Day_Load_Profile].* from [Day_Load_Profile] WHERE [Index] = " + checkindbill1 + " order by  [Timesec] ASC";
                                nwcmdd = "insert into [Day_Load_Profile_up] select [Day_Load_Profile].* from [Day_Load_Profile] WHERE [Index] = " + checkindbill1 + "";
                            }
                            else if (comboBox4.SelectedIndex == 0)
                            {

                                nwcmdd = "insert into [Day_Load_Profile_up] select [Day_Load_Profile].* from [Day_Load_Profile] WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                            }
                            cmd = new OleDbCommand(nwcmdd, con);
                            cmd.ExecuteReader();
                            TreeNode node = new TreeNode();
                            tNode = this.treeView2.Nodes[0].Nodes.Add("Day Load Profile");
                            node = new TreeNode();
                            tNode.Nodes.Add("Daily Load Profile");

                            treeView3.Nodes[0].Nodes.Add("Daily Load Profile Graph");

                        }
                    }
                    catch (Exception o)
                    {
                    }
                    // LS_Index
                    ds = new DataSet();
                    if (comboBox4.SelectedIndex == 1)
                    {
                        sql1 = "SELECT * FROM LoadSuervay_Up  WHERE [Index] = " + checkindbill1 + " order by  [DATEONLY] ASC";
                       // sql1 = "SELECT * FROM LoadSuervay_Up  WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing3");
                    }
                    else
                    {
                        sql1 = "SELECT * FROM LoadSuervay_Up  WHERE [Index] = " + checkindbill1 + " order by  [DATEONLY] DESC";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing3");
                    }


                    //sql1 = "SELECT * FROM LoadSuervay_Up WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing3");
                    if (ds.Tables["Billing3"].Rows.Count > 1)
                    {
                        string skk = "Delete * From LoadSuervay";
                        cmd = new OleDbCommand(skk, con);
                        cmd.ExecuteReader();

                        skk = "Delete * From LoadSuervayMAXMIN_Up";
                        cmd = new OleDbCommand(skk, con);
                        cmd.ExecuteReader();
                        string nwcmdd = "";
                        if (comboBox4.SelectedIndex == 1)
                        {
                             nwcmdd = "insert into [LoadSuervay] select [LoadSuervay_Up].* from [LoadSuervay_Up] WHERE [Index] = " + checkindbill1 + " order by  [DATEONLY] ASC";
                           // nwcmdd = "insert into [LoadSuervay] select [LoadSuervay_Up].* from [LoadSuervay_Up] WHERE [Index] = " + checkindbill1 + "";
                        }
                        else if (comboBox4.SelectedIndex == 0)
                        {
                            nwcmdd = "insert into [LoadSuervay] select [LoadSuervay_Up].* from [LoadSuervay_Up] WHERE [Index] = " + checkindbill1 + " order by  [DATEONLY] DESC";

                        }

                        cmd = new OleDbCommand(nwcmdd, con);
                        cmd.ExecuteReader();

                    }
                    if (ds.Tables["Billing3"].Rows.Count >= 1 && ds.Tables["Billing3"].Rows[0]["Real Time Clock (Date and Time)"].ToString() != "")
                    {

                        TreeNode node = new TreeNode();
                        tNode = this.treeView2.Nodes[0].Nodes.Add("Load Profile");
                        node = new TreeNode();
                        tNode.Nodes.Add("Block Load Profile");
                        //if(Login_Page.username=="user")
                        //{
                        // tNode.Nodes.Add("Load Surevy Energy Report");
                        // tNode.Nodes.Add("Load Surevy VI Report");//
                        //}

                        treeView3.Nodes[0].Nodes.Add("Load Surevy Profile Graph");
                    }


                    ds = new DataSet();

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

                        if (comboBox4.SelectedIndex == 0)
                        {
                            ds = new DataSet();
                            dtt1 = new DataTable();
                            sql1 = "SELECT * FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " Order by [Event Sequence] ASC";
                            da = new OleDbDataAdapter(sql1, con);

                            da.Fill(dtt1);


                            ds1 = new DataSet();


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
                            int sr = 1;
                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                            {



                                IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + checkindbill1 + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);

                                sr++;
                                BillIndex++;
                            }
                        }

                        else
                        {
                            string[] y = new string[38] { "Overload", "PlugIn Communication Module Removal", "Configuration change to Pre-Paid Mode", "Configuration change to Post-Paid Mode", "Configuration change to Forwarded only Mode", "Configuration change to Import and Export Mode", "Phase-R Over Current", "Phase-Y Over Current", "Phase-B Over Current", "Voltage In Neutral", "Earth Loading", "Current Reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT Open", "Phase-Y CT Open", "Phase-B CT Open", "Current Unbalance", "CT ByPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage Unbalance", "Phase Sequence reversal", "Neutral Disturbance", "Single Wire Operation (Neutral Missing)", "Abnormal External Magnetic Influence", "Low PF", "Load disconnected", "Meter Cover Opening", "Two phase Input Tamper", "Switch Weld/Relay Malfunction", "Temperature Rise", "ESD", "Current Mismatch" };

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

                            int occutamp = 1;


                            while (yy < y.Length)
                            {
                                if (yy == 35)
                                {
                                }
                                ///

                                string sql11 = "SELECT * FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                                //  string sql11 = "SELECT * FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'";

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
                                //  if (dtt1.Rows.Count >= 1)
                                if (dtt1.Rows.Count != 0)
                                {
                                    for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                                    {

                                        string evnt = dtt1.Rows[ii]["Event Type"].ToString();

                                        if (dtt1.Rows[ii]["Event_Status"].ToString() == "Occurrence")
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

                                            }

                                            if (resrtc != "" && resrtc.Length == 19)
                                            {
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


                                                day = "";
                                                hourr = "";
                                                minytt = "";
                                                secc = "";
                                                occrtc = "";
                                                resrtc = "";
                                                TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                                du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                            }
                                            //  if (dtt1.Rows.Count != ii + 1)
                                            if (dtt1.Rows.Count > ii + 1)
                                            {
                                                ////
                                                IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                //   IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + evnt + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii]["VOLTAGE(Vr)"].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii]["VOLTAGE(Vy)"].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii]["VOLTAGE(Vb)"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy kVAh]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);

                                                sr++;
                                                BillIndex++;
                                            }
                                            else
                                            {
                                                //IndexValue = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occutamp + "," + checkindbill1.ToString() + ")";
                                                IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";

                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                //   IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + evnt + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(R-PHASE)"].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(Y-PHASE)"].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(B-PHASE)"].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii]["CURRENT(Ir)"].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii]["CURRENT(Iy)"].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii]["CURRENT(Ib)"].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii]["VOLTAGE(Vr)"].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii]["VOLTAGE(Vy)"].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii]["VOLTAGE(Vb)"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy kVAh]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occutamp + ")";


                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                sr++;
                                                BillIndex++;
                                                occutamp++;
                                                ///
                                            }
                                            voltgeout = evnt;
                                            du = "";

                                        }
                                        else if (dtt1.Rows[ii]["Event_Status"].ToString() == "Restoration")
                                        {
                                            bool correct = true;
                                            resrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                            ressec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                            if (occrtc != "")
                                            {
                                                if (occrtc != "" && occrtc.Length == 19)
                                                {

                                                    TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                                    if (result.ToString().Contains('-'))
                                                        correct = false;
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
                                                    if (result.ToString().Contains('-'))
                                                        correct = false;
                                                    du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                                    day = "";
                                                    hourr = "";
                                                    minytt = "";
                                                    secc = "";
                                                    occrtc = "";
                                                    resrtc = "";
                                                }
                                                if (!correct)
                                                {
                                                    IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    ExecScalarLogged(cmd);
                                                    IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                    //  IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(R-PHASE)"].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(Y-PHASE)"].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(B-PHASE)"].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii]["CURRENT(Ir)"].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii]["CURRENT(Iy)"].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii]["CURRENT(Ib)"].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii]["VOLTAGE(Vr)"].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii]["VOLTAGE(Vy)"].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii]["VOLTAGE(Vb)"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    ExecScalarLogged(cmd);
                                                    BillIndex++;
                                                    //}
                                                    du = "";
                                                    sr++;
                                                }
                                                else
                                                {
                                                    IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    ExecScalarLogged(cmd);
                                                    IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "'),[Duration]=('" + du.ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                    //  IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(R-PHASE)"].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(Y-PHASE)"].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(B-PHASE)"].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii]["CURRENT(Ir)"].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii]["CURRENT(Iy)"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["CURRENT(Ib)"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["VOLTAGE(Vr)"].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii]["VOLTAGE(Vy)"].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii]["VOLTAGE(Vb)"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    ExecScalarLogged(cmd);
                                                    BillIndex++;
                                                    //}
                                                    du = "";
                                                }
                                            }
                                            else
                                            {
                                                IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                //  IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(R-PHASE)"].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(Y-PHASE)"].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii]["SIGNED PF(B-PHASE)"].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii]["CURRENT(Ir)"].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii]["CURRENT(Iy)"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["CURRENT(Ib)"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["VOLTAGE(Vr)"].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii]["VOLTAGE(Vy)"].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii]["VOLTAGE(Vb)"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                BillIndex++;
                                                occutamp++;
                                                sr++;
                                                occrtc = "";
                                                resrtc = "";
                                            }
                                        }


                                    }

                                }
                                yy++;
                                dtt1 = new DataTable();
                                sql1 = "SELECT * FROM occurTemper_statusSort WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(dtt1);
                                for (Int32 i = 0; i < dtt1.Rows.Count; i++)
                                {
                                    IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[i]["Index"].ToString() + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    ExecScalarLogged(cmd);

                                    IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event_Code]=('" + dtt1.Rows[i]["Event_Code"].ToString() + "'),[Event Type]=('" + dtt1.Rows[i]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[i]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[i]["Event_Status"].ToString() + "'),[Duration]=('" + dtt1.Rows[i]["Duration"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[i]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[i]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[i]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[i]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[i]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[i]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[i]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[i]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[i]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[i]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[i]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[i]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[i]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[i]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[i]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[i]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[i]["Signed Power Factor"].ToString() + "') ,[Cumulative Tamper Count]=('" + dtt1.Rows[i]["Cumulative Tamper Count"].ToString() + "')WHERE [Index]=(" + dtt1.Rows[i]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                    cmd = new OleDbCommand(IndexValue, con);
                                    ExecScalarLogged(cmd);
                                    BillIndex++;
                                    sr++;
                                }
                            }
                            yy = 0;

                        }

                        tNode = treeView2.Nodes[0].Nodes.Add("Voltage Event Profile");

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
                        if (comboBox4.SelectedIndex == 0)
                        {
                            sql1 = "SELECT * FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] ASC";
                            da = new OleDbDataAdapter(sql1, con);

                            da.Fill(dtt1);
                            int sr = 1;
                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                            {

                                string IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                sr++;
                                BillIndex++;
                                // }

                            }
                        }
                        else
                        {
                            string[] y = new string[38] { "Overload", "PlugIn Communication Module Removal", "Configuration change to Pre-Paid Mode", "Configuration change to Post-Paid Mode", "Configuration change to Forwarded only Mode", "Configuration change to Import and Export Mode", "Phase-R Over Current", "Phase-Y Over Current", "Phase-B Over Current", "Voltage In Neutral", "Earth Loading", "Current Reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT Open", "Phase-Y CT Open", "Phase-B CT Open", "Current Unbalance", "CT ByPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage Unbalance", "Phase Sequence reversal", "Neutral Disturbance", "Single Wire Operation (Neutral Missing)", "Abnormal External Magnetic Influence", "Low PF", "Load disconnected", "Meter Cover Opening", "Two phase Input Tamper", "Switch Weld/Relay Malfunction", "Temperature Rise", "ESD", "Current Mismatch" };

                            int yy = 0;
                            int sr = 1;

                            //  int BillIndex;
                            Int32 occutamp = 1;

                            while (yy < y.Length)
                            {
                                if (yy == 35)
                                {
                                }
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
                                // string sql11 = "SELECT * FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'";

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
                                if (dtt1.Rows.Count != 0)
                                {
                                    for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                                    {

                                        if (dtt1.Rows[ii]["Event_Status"].ToString() == "Occurrence")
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
                                                IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                sr++;
                                                BillIndex++;
                                            }
                                            else
                                            {
                                                //string IndValue = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occutamp + "," + checkindbill1.ToString() + ")";
                                                string IndValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                cmd = new OleDbCommand(IndValue, con);
                                                ExecScalarLogged(cmd);
                                                //IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy kVAh]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occutamp + ")";
                                                IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                occutamp++;
                                                BillIndex++;
                                                sr++;
                                            }

                                            du = "";

                                        }
                                        else if (dtt1.Rows[ii]["Event_Status"].ToString() == "Restoration")
                                        {
                                            bool correct = true;
                                            resrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                            ressec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                            if (occrtc != "")
                                            {
                                                if (occrtc != "" && occrtc.Length == 19)
                                                {

                                                    TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                                    if (result.ToString().Contains('-'))
                                                        correct = false;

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
                                                    if (result.ToString().Contains('-'))
                                                        correct = false;
                                                    du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                                    day = "";
                                                    hourr = "";
                                                    minytt = "";
                                                    secc = "";
                                                    occrtc = "";
                                                    resrtc = "";
                                                }
                                                if (!correct)
                                                {
                                                    IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    ExecScalarLogged(cmd);
                                                    IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    ExecScalarLogged(cmd);
                                                    BillIndex++;
                                                    du = "";
                                                    sr++;
                                                }
                                                else
                                                {
                                                    IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    ExecScalarLogged(cmd);
                                                    IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "') ,[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "')WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                    //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                    cmd = new OleDbCommand(IndexValue, con);
                                                    ExecScalarLogged(cmd);
                                                    BillIndex++;
                                                    du = "";

                                                }
                                            }

                                            else
                                            {
                                                //IndexValue = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occutamp + "," + checkindbill1.ToString() + ")";
                                                IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);

                                                //IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy kVAh]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occutamp + ")";
                                                IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                occrtc = "";
                                                resrtc = "";
                                                occutamp++;
                                                BillIndex++;
                                                sr++;
                                            }
                                        }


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
                                ExecScalarLogged(cmd);
                                IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event_Code]=('" + dtt1.Rows[i]["Event_Code"].ToString() + "'),[Event Type]=('" + dtt1.Rows[i]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[i]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[i]["Event_Status"].ToString() + "'),[Duration]=('" + dtt1.Rows[i]["Duration"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[i]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[i]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[i]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[i]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[i]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[i]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[i]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[i]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[i]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[i]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[i]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[i]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[i]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[i]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[i]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[i]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[i]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[i]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[i]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                BillIndex++;
                                sr++;
                            }
                            yy = 0;
                        }

                        tNode = treeView2.Nodes[0].Nodes.Add("Current Event Profile");
                    }
                    ///
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");
                    if (comboBox4.SelectedIndex == 0)
                    {
                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                        {
                            string qry = "Select Min(Temp_Index) FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                            OleDbCommand c1 = new OleDbCommand(qry, con);
                            Int32 billday1 = Int32.Parse((ExecScalarLogged(c1).ToString()));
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


                                    string IndexValue = "INSERT INTO Power_Tmp_Log_Timespan ([Temp_Index],[Index],[Real Time Clock (Date and Time)],[Event Type],[Event_Status],[Event_Code],[Event Sequence],[Timesec]) VALUES(" + billday1 + "," + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ",'" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd]["Event Sequence"].ToString() + "','" + diffInSeconds + "')";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    ExecScalarLogged(cmd);
                                }
                                billday1++;
                            }


                            string dbQuery = "DELETE * FROM Up_Power_Tmp_Log";
                            cmd = new OleDbCommand(dbQuery, con);
                            cmd.ExecuteNonQuery();
                            string IndexValue1 = "Select Max(Temp_index) from Up_Power_Tmp_Log";
                            //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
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
                            DataSet ds1 = new DataSet();
                            dtt1 = new DataTable();

                            sql1 = "SELECT * FROM Power_Tmp_Log_Timespan WHERE [Index] = " + checkindbill1;
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(dtt1);
                            int sr = 1;
                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                            {
                                string IndexValue = "INSERT INTO Up_Power_Tmp_Log ([Temp_index],[Index]) VALUES(" + BillIndex + "," + checkindbill1 + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                BillIndex++;
                                sr++;

                            }
                            tNode = treeView2.Nodes[0].Nodes.Add("Power Failure");
                        }


                    }
                    else
                    {
                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                        {
                            string qry = "Select Min(Temp_Index) FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                            OleDbCommand c1 = new OleDbCommand(qry, con);
                            Int32 billday1 = Int32.Parse((ExecScalarLogged(c1).ToString()));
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


                                    string IndexValue = "INSERT INTO Power_Tmp_Log_Timespan ([Temp_Index],[Index],[Real Time Clock (Date and Time)],[Event Type],[Event_Status],[Event_Code],[Event Sequence],[Timesec]) VALUES(" + billday1 + "," + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ",'" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd]["Event Sequence"].ToString() + "','" + diffInSeconds + "')";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    ExecScalarLogged(cmd);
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
                            string sql11 = "SELECT * FROM Power_Tmp_Log_Timespan WHERE [Index] = " + checkindbill1 + "   order by [Event Sequence] ASC";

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
                                ExecScalarLogged(cmd);
                                if (dtt1.Rows[ii]["Event_Status"].ToString() == "Occurrence")
                                {
                                    occrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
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
                                    IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_Index] = (" + BillIndex + ")";
                                    //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    ExecScalarLogged(cmd);
                                    du = "";
                                    sr++;

                                    du = "";
                                }
                                else if (dtt1.Rows[ii]["Event_Status"].ToString() == "Restoration")
                                {
                                    if (ii == 0 && dtt1.Rows[0]["Event_Status"].ToString() == "Restoration")
                                    {
                                        du = "";
                                        IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        ExecScalarLogged(cmd);

                                        du = "";
                                    }
                                    else
                                    {
                                        resrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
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
                                        IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        ExecScalarLogged(cmd);

                                    }

                                    du = "";
                                }

                                BillIndex++;
                            }

                            tNode = treeView2.Nodes[0].Nodes.Add("Power Failure");

                        }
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
                    string skkk = "Delete * From transction_tampernew";
                    cmd = new OleDbCommand(skkk, con);
                    cmd.ExecuteReader();

                    string nwcmddd = "insert into [transction_tampernew] select [transction_tamper].* from [transction_tamper] WHERE [Index] = " + checkindbill1 + "";

                    cmd = new OleDbCommand(nwcmddd, con);
                    cmd.ExecuteReader();
                    // FIX: the download/recover leaves blank placeholder rows (no Real Time Clock) in transction_tamper.
                    // They were copied into the report table and printed as empty records, producing an extra empty page.
                    // Remove them from the report copy only (original transction_tamper is untouched).
                    cmd = new OleDbCommand("DELETE FROM [transction_tampernew] WHERE [Real Time Clock (Date and Time)] IS NULL OR Trim([Real Time Clock (Date and Time)]) = ''", con);
                    cmd.ExecuteNonQuery();
                    sql1 = "SELECT * FROM transction_tampernew WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing10");
                    if (ds.Tables["Billing10"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                    {


                        tNode = treeView2.Nodes[0].Nodes.Add("Transaction Event");
                    }


                    //int tempval = 1;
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

                        if (comboBox4.SelectedIndex == 0)
                        {

                            sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] ASC";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(dtt1);
                            int sr = 1;
                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                            {

                                string IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                sr++;
                                BillIndex++;


                            }

                        }
                        else
                        {
                            string[] y = new string[39] { "Microwave Tamper", "Overload", "PlugIn Communication Module Removal", "Configuration change to Pre-Paid Mode", "Configuration change to Post-Paid Mode", "Configuration change to Forwarded only Mode", "Configuration change to Import and Export Mode", "Phase-R Over Current", "Phase-Y Over Current", "Phase-B Over Current", "Voltage In Neutral", "Earth Loading", "Current Reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT Open", "Phase-Y CT Open", "Phase-B CT Open", "Current Unbalance", "CT ByPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage Unbalance", "Phase Sequence reversal", "Neutral Disturbance", "Single Wire Operation (Neutral Missing)", "Abnormal External Magnetic Influence", "Low PF", "Load disconnected", "Meter Cover Opening", "Two phase Input Tamper", "Switch Weld/Relay Malfunction", "Temperature Rise", "ESD", "Current Mismatch" };

                            int yy = 0;
                            int sr = 1;

                            dbQuery = "DELETE * FROM occurTemper_statusSort";
                            cmd = new OleDbCommand(dbQuery, con);
                            cmd.ExecuteNonQuery();
                            int occtamp = 1;

                            // BillIndex ab loop ke BAHAR, sirf EK baar set hota hai — kyunki purana code har
                            // Event Type (har yy) ke liye "Select Max(Temper_index)" dobara compute karta
                            // tha, jisse do alag Event Types ke passes kabhi-kabhi accidentally SAME
                            // Temper_index le lete the, aur ek hi row 2 alag naamon se duplicate dikhti thi
                            // report mein. Ab BillIndex saare Event Types ke across continuously badhta hai.
                            string IndexValueInit = "Select Max(Temper_index) from Voltage_tamp";
                            OleDbDataAdapter tempdaaInit = new OleDbDataAdapter(IndexValueInit, con);
                            DataTable tempdttInit = new DataTable();
                            tempdaaInit.Fill(tempdttInit);
                            if (tempdttInit.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArrayInit = new int[tempdttInit.Rows.Count];
                                for (int b = 0; b < tempdttInit.Rows.Count; b++)
                                    localIndexArrayInit[b] = Convert.ToInt32(tempdttInit.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArrayInit.Length > 0)
                                {
                                    Array.Sort(localIndexArrayInit);
                                    BillIndex = localIndexArrayInit[localIndexArrayInit.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }

                            while (yy < y.Length)
                            {
                                if (yy == 35)
                                {
                                }
                                dtt1 = new DataTable();
                                string IndexValue;
                                ///summary

                                // string sql11 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                                //string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                                string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by CLng([Event Sequence]) asc";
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
                                if (dtt1.Rows.Count != 0)
                                {
                                    for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                                    {

                                        if (dtt1.Rows[ii]["Event_Status"].ToString() == "Occurrence")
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
                                                ExecScalarLogged(cmd);
                                                IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                sr++;
                                                BillIndex++;
                                            }
                                            else
                                            {
                                                //string InValue1 = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occtamp + "," + checkindbill1.ToString() + ")";
                                                string InValue1 = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                cmd = new OleDbCommand(InValue1, con);
                                                ExecScalarLogged(cmd);
                                                //IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy kVAh]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occtamp + ")";
                                                IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                                //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                occtamp++;
                                                BillIndex++;
                                                sr++;
                                            }

                                            du = "";

                                        }
                                        else if (dtt1.Rows[ii]["Event_Status"].ToString() == "Restoration")
                                        {
                                            bool correct = true;
                                            if (occrtc != "")
                                            {
                                                resrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                                                ressec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                                                if (occrtc != "" && occrtc.Length == 19)
                                                {
                                                    TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                                                    if (result.ToString().Contains('-'))
                                                        correct = false;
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
                                                    if (result.ToString().Contains('-'))
                                                        correct = false;
                                                    du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                                                    day = "";
                                                    hourr = "";
                                                    minytt = "";
                                                    secc = "";
                                                    occrtc = "";
                                                    resrtc = "";
                                                }
                                                if (!correct)
                                                {
                                                    if (dtt1.Rows[ii]["Event Type"].ToString() == "Plug in Communication")
                                                    {
                                                        string hhh = "Plug Out Communication";
                                                        IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        ExecScalarLogged(cmd);
                                                        IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + hhh.ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        ExecScalarLogged(cmd);
                                                        BillIndex++;
                                                        du = "";
                                                        sr++;
                                                    }
                                                    else
                                                    {
                                                        IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        ExecScalarLogged(cmd);
                                                        IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        ExecScalarLogged(cmd);
                                                        BillIndex++;
                                                        du = "";
                                                        sr++;
                                                    }
                                                }
                                                else
                                                {
                                                    if (dtt1.Rows[ii]["Event Type"].ToString() == "Plug in Communication")
                                                    {
                                                        string hhh = "Plug Out Communication";
                                                        IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        ExecScalarLogged(cmd);
                                                        IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + hhh.ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        ExecScalarLogged(cmd);
                                                        BillIndex++;
                                                        du = "";

                                                    }
                                                    else
                                                    {
                                                        IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        ExecScalarLogged(cmd);
                                                        IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                                        cmd = new OleDbCommand(IndexValue, con);
                                                        ExecScalarLogged(cmd);
                                                        BillIndex++;
                                                        du = "";
                                                    }
                                                    //    sr++;
                                                }

                                            }
                                            else
                                            {
                                                //IndexValue = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occtamp + "," + checkindbill1.ToString() + ")";
                                                IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";

                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);

                                                //IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy kVAh]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occtamp + ")";
                                                IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";


                                                cmd = new OleDbCommand(IndexValue, con);
                                                ExecScalarLogged(cmd);
                                                occrtc = "";
                                                resrtc = "";
                                                occtamp++;
                                                BillIndex++;
                                                sr++;
                                            }
                                        }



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
                                ExecScalarLogged(cmd);
                                IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[i]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[i]["Event_Code"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[i]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[i]["Event_Status"].ToString() + "'),[Duration]=('" + dtt1.Rows[i]["Duration"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[i]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[i]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[i]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[i]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[i]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[i]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[i]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[i]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[i]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[i]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[i]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[i]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[i]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[i]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[i]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[i]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[i]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[i]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[i]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                ExecScalarLogged(cmd);
                                BillIndex++;
                                sr++;
                            }
                            y = new string[27] { "Phase-R Over Current", "Phase-Y Over Current", "Phase-B Over Current", "Voltage In Neutral", "Earth Loading", "Current Reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT Open", "Phase-Y CT Open", "Phase-B CT Open", "Current Unbalance", "CT ByPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage Unbalance", "Phase Sequence reversal", "Neutral Disturbance", "Single Wire Operation (Neutral Missing)", "Abnormal External Magnetic Influence", "Low PF", "Load disconnected", "Meter Cover Opening" };

                            yy = 0;
                        }
                        //else
                        //{
                        //    string[] y = new string[39] { "Microwave", "Overload", "PlugIn Communication Module Removal", "Configuration change to Pre-Paid Mode", "Configuration change to Post-Paid Mode", "Configuration change to Forwarded only Mode", "Configuration change to Import and Export Mode", "Phase-R Over Current", "Phase-Y Over Current", "Phase-B Over Current", "Voltage In Neutral", "Earth Loading", "Current Reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT Open", "Phase-Y CT Open", "Phase-B CT Open", "Current Unbalance", "CT ByPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage Unbalance", "Phase Sequence reversal", "Neutral Disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open", "Two phase Input", "Swtich Weld", "Temperature-Rise", "ESD", "Current Mismatch" };

                        //    int yy = 0;
                        //    int sr = 1;

                        //    dbQuery = "DELETE * FROM occurTemper_statusSort";
                        //    cmd = new OleDbCommand(dbQuery, con);
                        //    cmd.ExecuteNonQuery();
                        //    int occtamp = 1;

                        //    // int BillIndex;
                        //    while (yy < y.Length)
                        //    {
                        //        if (yy == 35)
                        //        {
                        //        }
                        //        dtt1 = new DataTable();
                        //        string IndexValue = "Select Max(Temper_index) from Voltage_tamp";
                        //        //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                        //        OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                        //        DataTable tempdtt1 = new DataTable();
                        //        tempdaa1.Fill(tempdtt1);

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
                        //        ///summary

                        //        // string sql11 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                        //        string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";

                        //        da = new OleDbDataAdapter(sql11, con);
                        //        da.Fill(dtt1);
                        //        string occrtc = "";
                        //        string resrtc = "";
                        //        string du = "";
                        //        string day = "";
                        //        string hourr = "";
                        //        string minytt = "";
                        //        string secc = "";
                        //        Int64 occsec = 0;
                        //        Int64 ressec = 0;
                        //        if (dtt1.Rows.Count != 0)
                        //        {
                        //            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                        //            {

                        //                if (dtt1.Rows[ii]["Event_Status"].ToString() == "Occurrence")
                        //                {
                        //                    occrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                        //                    occsec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                        //                    if (resrtc != "" && resrtc.Length == 19)
                        //                    {
                        //                        TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                        //                        du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                        //                        day = "";
                        //                        hourr = "";
                        //                        minytt = "";
                        //                        secc = "";
                        //                        occrtc = "";
                        //                        resrtc = "";

                        //                    }
                        //                    else if (resrtc != "" && resrtc.Length == 16)
                        //                    {
                        //                        TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                        //                        du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                        //                        day = "";
                        //                        hourr = "";
                        //                        minytt = "";
                        //                        secc = "";
                        //                        occrtc = "";
                        //                        resrtc = "";

                        //                    }
                        //                    if (dtt1.Rows.Count > ii + 1)
                        //                    {
                        //                        IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                        //                        cmd = new OleDbCommand(IndexValue, con);
                        //                        cmd.ExecuteScalar();
                        //                        IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                        cmd = new OleDbCommand(IndexValue, con);
                        //                        cmd.ExecuteScalar();
                        //                        sr++;
                        //                        BillIndex++;
                        //                    }
                        //                    else
                        //                    {
                        //                        //string InValue1 = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occtamp + "," + checkindbill1.ToString() + ")";
                        //                        string InValue1 = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                        //                        cmd = new OleDbCommand(InValue1, con);
                        //                        cmd.ExecuteScalar();
                        //                        //IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy kVAh]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occtamp + ")";
                        //                        IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                        //                        //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                        cmd = new OleDbCommand(IndexValue, con);
                        //                        cmd.ExecuteScalar();
                        //                        occtamp++;
                        //                        BillIndex++;
                        //                        sr++;
                        //                    }

                        //                    du = "";

                        //                }
                        //                else if (dtt1.Rows[ii]["Event_Status"].ToString() == "Restoration")
                        //                {
                        //                    bool correct = true;
                        //                    if (occrtc != "")
                        //                    {
                        //                        resrtc = dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString();
                        //                        ressec = Convert.ToInt64(dtt1.Rows[ii]["Timesec"].ToString());
                        //                        if (occrtc != "" && occrtc.Length == 19)
                        //                        {
                        //                            TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                        //                            if (result.ToString().Contains('-'))
                        //                                correct = false;
                        //                            du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                        //                            day = "";
                        //                            hourr = "";
                        //                            minytt = "";
                        //                            secc = "";
                        //                            occrtc = "";
                        //                            resrtc = "";
                        //                        }
                        //                        else if (occrtc != "" && occrtc.Length == 16)
                        //                        {
                        //                            TimeSpan result = TimeSpan.FromSeconds(ressec) - TimeSpan.FromSeconds(occsec);
                        //                            if (result.ToString().Contains('-'))
                        //                                correct = false;
                        //                            du = result.Days.ToString() + "d" + " " + result.Hours.ToString() + "h" + " " + result.Minutes.ToString() + "m" + " " + result.Seconds.ToString() + "s";

                        //                            day = "";
                        //                            hourr = "";
                        //                            minytt = "";
                        //                            secc = "";
                        //                            occrtc = "";
                        //                            resrtc = "";
                        //                        }
                        //                        if (!correct)
                        //                        {
                        //                            if (dtt1.Rows[ii]["Event Type"].ToString() == "Plug in Communication")
                        //                            {
                        //                                string hhh = "Plug Out Communication";
                        //                                IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                        //                                cmd = new OleDbCommand(IndexValue, con);
                        //                                cmd.ExecuteScalar();
                        //                                IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + hhh.ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                                //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                                cmd = new OleDbCommand(IndexValue, con);
                        //                                cmd.ExecuteScalar();
                        //                                BillIndex++;
                        //                                du = "";
                        //                                sr++;
                        //                            }
                        //                            else
                        //                            {
                        //                                IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                        //                                cmd = new OleDbCommand(IndexValue, con);
                        //                                cmd.ExecuteScalar();
                        //                                IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                                //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                                cmd = new OleDbCommand(IndexValue, con);
                        //                                cmd.ExecuteScalar();
                        //                                BillIndex++;
                        //                                du = "";
                        //                                sr++;
                        //                            }
                        //                        }
                        //                        else
                        //                        {
                        //                            if (dtt1.Rows[ii]["Event Type"].ToString() == "Plug in Communication")
                        //                            {
                        //                                string hhh = "Plug Out Communication";
                        //                                IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                        //                                cmd = new OleDbCommand(IndexValue, con);
                        //                                cmd.ExecuteScalar();
                        //                                IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + hhh.ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                                //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                                cmd = new OleDbCommand(IndexValue, con);
                        //                                cmd.ExecuteScalar();
                        //                                BillIndex++;
                        //                                du = "";

                        //                            }
                        //                            else
                        //                            {
                        //                                IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                        //                                cmd = new OleDbCommand(IndexValue, con);
                        //                                cmd.ExecuteScalar();
                        //                                IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                                //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                        //                                cmd = new OleDbCommand(IndexValue, con);
                        //                                cmd.ExecuteScalar();
                        //                                BillIndex++;
                        //                                du = "";
                        //                            }
                        //                            //    sr++;
                        //                        }

                        //                    }
                        //                    else
                        //                    {
                        //                        //IndexValue = "INSERT INTO occurTemper_statusSort ([Temper_index],[Index]) VALUES(" + occtamp + "," + checkindbill1.ToString() + ")";
                        //                        IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";

                        //                        cmd = new OleDbCommand(IndexValue, con);
                        //                        cmd.ExecuteScalar();

                        //                        //IndexValue = "UPDATE  occurTemper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii]["Cumulative Energy kWh"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy kVAh]=('" + dtt1.Rows[ii]["Cumulative Energy kVAh"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Power Factor"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + occtamp + ")";
                        //                        IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii]["Voltage"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[ii]["Neutral Current"].ToString() + "'),[Phase Current]=('" + dtt1.Rows[ii]["Phase Current"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii]["Active ccurrent"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[ii]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[ii]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[ii]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[ii]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[ii]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[ii]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[ii]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[ii]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[ii]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[ii]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[ii]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";


                        //                        cmd = new OleDbCommand(IndexValue, con);
                        //                        cmd.ExecuteScalar();
                        //                        occrtc = "";
                        //                        resrtc = "";
                        //                        occtamp++;
                        //                        BillIndex++;
                        //                        sr++;
                        //                    }
                        //                }



                        //            }

                        //        }
                        //        yy++;
                        //    }

                        //    dtt1 = new DataTable();
                        //    sql1 = "SELECT * FROM occurTemper_statusSort WHERE [Index] = " + checkindbill1 + "";
                        //    da = new OleDbDataAdapter(sql1, con);
                        //    da.Fill(dtt1);
                        //    for (Int32 i = 0; i < dtt1.Rows.Count; i++)
                        //    {

                        //        string IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[i]["Index"].ToString() + ")";
                        //        cmd = new OleDbCommand(IndexValue, con);
                        //        cmd.ExecuteScalar();
                        //        IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[i]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[i]["Event_Code"].ToString() + "'),[Event Sequence]=('" + dtt1.Rows[i]["Event Sequence"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[i]["Event_Status"].ToString() + "'),[Duration]=('" + dtt1.Rows[i]["Duration"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[i]["Real Time Clock (Date and Time)"].ToString() + "'),[Voltage]=('" + dtt1.Rows[i]["Voltage"].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[i]["Active ccurrent"].ToString() + "'),[Neutral Current]=('" + dtt1.Rows[i]["Neutral Current"].ToString() + "'),[System Power Factor(R-phase)]=('" + dtt1.Rows[i]["System Power Factor(R-phase)"].ToString() + "'),[System Power Factor(Y-phase)]=('" + dtt1.Rows[i]["System Power Factor(Y-phase)"].ToString() + "'),[System Power Factor(B-phase)]=('" + dtt1.Rows[i]["System Power Factor(B-phase)"].ToString() + "'),[Current Ir]=('" + dtt1.Rows[i]["Current Ir"].ToString() + "'),[Current Iy]=('" + dtt1.Rows[i]["Current Iy"].ToString() + "'),[Current Ib]=('" + dtt1.Rows[i]["Current Ib"].ToString() + "'),[Voltage Vr]=('" + dtt1.Rows[i]["Voltage Vr"].ToString() + "'),[Voltage Vy]=('" + dtt1.Rows[i]["Voltage Vy"].ToString() + "'),[Voltage Vb]=('" + dtt1.Rows[i]["Voltage Vb"].ToString() + "'),[Cumulative Energy, kWh (Import)]=('" + dtt1.Rows[i]["Cumulative Energy, kWh (Import)"].ToString() + "'),[Cumulative Energy, kWh (Export)]=('" + dtt1.Rows[i]["Cumulative Energy, kWh (Export)"].ToString() + "'),[Cumulative Energy, kVAh (Import)]=('" + dtt1.Rows[i]["Cumulative Energy, kVAh (Import)"].ToString() + "'),[Cumulative Energy, kVAh (Export)]=('" + dtt1.Rows[i]["Cumulative Energy, kVAh (Export)"].ToString() + "'),[Signed Power Factor]=('" + dtt1.Rows[i]["Signed Power Factor"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[i]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[i]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";

                        //        cmd = new OleDbCommand(IndexValue, con);
                        //        cmd.ExecuteScalar();
                        //        BillIndex++;
                        //        sr++;
                        //    }
                        //    y = new string[27] { "Phase-R Over Current", "Phase-Y Over Current", "Phase-B Over Current", "Voltage In Neutral", "Earth Loading", "Current Reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT Open", "Phase-Y CT Open", "Phase-B CT Open", "Current Unbalance", "CT ByPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage Unbalance", "Phase Sequence reversal", "Neutral Disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };

                        //    yy = 0;
                        //}
                        //while (yy < y.Length)
                        //{
                        //    string sql111 = "SELECT [Event Type],[Event_Status],[Duration],[Event_Code] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'";
                        //    DataTable summary = new DataTable();
                        //    da = new OleDbDataAdapter(sql111, con);
                        //    da.Fill(summary);
                        //    int tampcntoccur = 0;
                        //    int tampcntrestore = 0;
                        //    string duu = "";
                        //    if (summary.Rows.Count >= 1)
                        //    {
                        //        string cl = y[yy] + " " + "Count";
                        //        string qy = "Select [" + cl + "] from Temper_Summary WHERE [Index]=(" + checkindbill1 + ")";

                        //        cmd1 = new OleDbCommand(qy, con);
                        //        string check1 = (cmd1.ExecuteScalar().ToString());
                        //        if (Convert.ToInt32(check1) * 2 == summary.Rows.Count)
                        //        {
                        //            string st = "Completed";
                        //            string col = y[yy] + " " + "Status";
                        //            string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                        //            cmd = new OleDbCommand(queryy, con);
                        //            cmd.ExecuteScalar();
                        //        }
                        //        else if (Convert.ToInt32(check1) * 2 != summary.Rows.Count)
                        //        {
                        //            string st = "Pending";
                        //            string col = y[yy] + " " + "Status";
                        //            string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                        //            cmd = new OleDbCommand(queryy, con);
                        //            cmd.ExecuteScalar();
                        //        }
                        //        else if (Convert.ToInt32(check1) == 0)
                        //        {
                        //            string st = "----";
                        //            string col = y[yy] + " " + "Status";
                        //            string queryy = "UPDATE Temper_Summary SET [" + col + "]=('" + st + "') WHERE [Index]=(" + checkindbill1 + ")";
                        //            cmd = new OleDbCommand(queryy, con);
                        //            cmd.ExecuteScalar();
                        //        }
                        //    }
                        //    yy++;
                        //}

                        // tNode = treeView2.Nodes[0].Nodes.Add("Voltage Tamper Profile");

                        tNode = treeView2.Nodes[0].Nodes.Add("Other Event Profile");
                        //   tNode = treeView2.Nodes[0].Nodes.Add("Other Tamper Profile");
                    }

                    ds = new DataSet();
                    dtt1 = new DataTable();
                    string cmdd1 = "Delete * From NonRollOver_tampnew";
                    cmd = new OleDbCommand(cmdd1, con);
                    cmd.ExecuteReader();

                    if (comboBox4.SelectedIndex == 0)
                    {
                        sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] ASC";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(dtt1);
                        int sr = 1;
                        for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                        {

                            string IndexValue = "INSERT INTO NonRollOver_tampnew ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            ExecScalarLogged(cmd);
                            IndexValue = "UPDATE  NonRollOver_tampnew SET [Power Factor]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                            //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            ExecScalarLogged(cmd);
                            sr++;
                            BillIndex++;


                        }
                    }
                    else
                    {
                        sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Event Sequence] ASC";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(dtt1);
                        int sr = 1;
                        for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                        {

                            string IndexValue = "INSERT INTO NonRollOver_tampnew ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            ExecScalarLogged(cmd);
                            IndexValue = "UPDATE  NonRollOver_tampnew SET [Power Factor]=('" + sr + "'),[Event Sequence]=('" + dtt1.Rows[ii]["Event Sequence"].ToString() + "'),[Event Type]=('" + dtt1.Rows[ii]["Event Type"].ToString() + "'),[Event_Code]=('" + dtt1.Rows[ii]["Event_Code"].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii]["Event_Status"].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii]["Real Time Clock (Date and Time)"].ToString() + "'),[Cumulative Tamper Count]=('" + dtt1.Rows[ii]["Cumulative Tamper Count"].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii]["Index"].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                            //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            ExecScalarLogged(cmd);
                            sr++;
                            BillIndex++;


                        }
                    }
                    sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");
                    if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables["Billing5"].Rows[0][4].ToString() != "")
                    {


                        tNode = treeView2.Nodes[0].Nodes.Add("Non-Roll Over Event Profile");


                    }
                    ds = new DataSet();
                    cmdd1 = "Delete * From Event_tamper_up";
                    cmd = new OleDbCommand(cmdd1, con);
                    cmd.ExecuteReader();
                    //cmdd1 = "DROP TABLE Event_tamper_up";
                    //cmd = new OleDbCommand(cmdd1, con);
                    //cmd.ExecuteReader();
                    // cmdd1 = "SELECT * INTO Event_tamper_up FROM Event_tamper WHERE [Index] = " + checkindbill1 + "";
                    cmdd1 = "insert into [Event_tamper_up] select [Event_tamper].* from [Event_tamper] WHERE [Index] = " + checkindbill1 + "";

                    cmd = new OleDbCommand(cmdd1, con);
                    cmd.ExecuteReader();
                    sql1 = "SELECT * FROM Event_tamper_up WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");
                    // FIX: previously only Rows[0] was checked (row order is not guaranteed), so one blank/placeholder
                    // first row hid the whole Control Event Profile even when other rows had data.
                    if (ds.Tables["Billing5"].Rows.Count >= 1 &&
                        ds.Tables["Billing5"].Select("[Real Time Clock (Date and Time)] IS NOT NULL AND [Real Time Clock (Date and Time)] <> ''").Length >= 1)
                    {
                        tNode = treeView2.Nodes[0].Nodes.Add("Control Event Profile");
                    }
                    ds = new DataSet();
                    cmdd1 = "Delete * From Temper_Summarynew";
                    cmd = new OleDbCommand(cmdd1, con);
                    cmd.ExecuteReader();
                    //cmdd1 = "DROP TABLE Temper_Summarynew";
                    //cmd = new OleDbCommand(cmdd1, con);
                    //cmd.ExecuteReader();
                    //  cmdd1 = "SELECT * INTO Temper_Summarynew FROM Temper_Summary WHERE [Index] = " + checkindbill1 + "";
                    cmdd1 = "insert into [Temper_Summarynew] select [Temper_Summary].* from [Temper_Summary] WHERE [Index] = " + checkindbill1 + "";

                    cmd = new OleDbCommand(cmdd1, con);
                    cmd.ExecuteReader();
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
                        string sk = "Delete * From TODzones_Upnew";
                        cmd = new OleDbCommand(sk, con);
                        cmd.ExecuteReader();
                        //sk = "DROP TABLE TODzones_Upnew";
                        //cmd = new OleDbCommand(sk, con);
                        //cmd.ExecuteReader();
                        // string nwcmd = "SELECT * INTO TODzones_Upnew FROM TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                        string nwcmd = "insert into [TODzones_Upnew] select [TODzones_Up].* from [TODzones_Up] WHERE [Index] = " + checkindbill1 + "";

                        cmd = new OleDbCommand(nwcmd, con);
                        cmd.ExecuteReader();
                        //  comboBox1.Items.Add("Active TOD Zone");

                        tNode = treeView2.Nodes[0].Nodes.Add("Active TOD");

                    }

                    ds = new DataSet();
                    sql1 = "SELECT * FROM passive_TODzones WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing11");
                    if (ds.Tables["Billing11"].Rows.Count >= 1)
                    {
                        //if (Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "RND")
                        //{
                            string sk = "Delete * From passive_TODzones_up";
                            cmd = new OleDbCommand(sk, con);
                            cmd.ExecuteReader();
                            //sk = "DROP TABLE passive_TODzones_up";
                            //cmd = new OleDbCommand(sk, con);
                            //cmd.ExecuteReader();

                            string nwcmd = "insert into [passive_TODzones_up] select [passive_TODzones].* from [passive_TODzones] WHERE [Index] = " + checkindbill1 + "";

                            cmd = new OleDbCommand(nwcmd, con);
                            cmd.ExecuteReader();
                            //  comboBox1.Items.Add("Active TOD Zone");

                            tNode = treeView2.Nodes[0].Nodes.Add("Passive TOD");
                       // }

                    }
                    ds = new DataSet();
                    sql1 = "SELECT * FROM passive_Season WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing11");
                    if (ds.Tables["Billing11"].Rows.Count >= 1)
                    {
                        if (Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "RND")
                        {
                            string sk = "Delete * From passive_Season_up";
                            cmd = new OleDbCommand(sk, con);
                            cmd.ExecuteReader();
                            //sk = "DROP TABLE passive_Season_up";
                            //cmd = new OleDbCommand(sk, con);
                            //cmd.ExecuteReader();

                            string nwcmd = "insert into [passive_Season_up] select [passive_Season].* from [passive_Season] WHERE [Index] = " + checkindbill1 + "";

                            cmd = new OleDbCommand(nwcmd, con);
                            cmd.ExecuteReader();
                            //  comboBox1.Items.Add("Active TOD Zone");

                            tNode = treeView2.Nodes[0].Nodes.Add("Passive Season");
                        }

                    }
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Active_Season WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing11");
                    if (ds.Tables["Billing11"].Rows.Count >= 1)
                    {
                        if (Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "RND")
                        {
                            string sk = "Delete * From Active_Season_up";
                            cmd = new OleDbCommand(sk, con);
                            cmd.ExecuteReader();
                            //sk = "DROP TABLE Active_Season_up";
                            //cmd = new OleDbCommand(sk, con);
                            //cmd.ExecuteReader();

                            string nwcmd = "insert into [Active_Season_up] select [Active_Season].* from [Active_Season] WHERE [Index] = " + checkindbill1 + "";

                            cmd = new OleDbCommand(nwcmd, con);
                            cmd.ExecuteReader();
                            //  comboBox1.Items.Add("Active TOD Zone");

                            tNode = treeView2.Nodes[0].Nodes.Add("Active Season");
                        }

                    }
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Active_Week WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing11");
                    if (ds.Tables["Billing11"].Rows.Count >= 1)
                    {
                        if (Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "RND")
                        {
                            string sk = "Delete * From Active_Week_up";
                            cmd = new OleDbCommand(sk, con);
                            cmd.ExecuteReader();
                            //sk = "DROP TABLE Active_Week_up";
                            //cmd = new OleDbCommand(sk, con);
                            //cmd.ExecuteReader();

                            string nwcmd = "insert into [Active_Week_up] select [Active_Week].* from [Active_Week] WHERE [Index] = " + checkindbill1 + "";

                            cmd = new OleDbCommand(nwcmd, con);
                            cmd.ExecuteReader();
                            //  comboBox1.Items.Add("Active TOD Zone");

                            tNode = treeView2.Nodes[0].Nodes.Add("Active Week");
                        }

                    }
                    ds = new DataSet();
                    sql1 = "SELECT * FROM passive_Week WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing11");
                    if (ds.Tables["Billing11"].Rows.Count >= 1)
                    {
                        if (Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "RND")
                        {
                            string sk = "Delete * From passive_Week_up";
                            cmd = new OleDbCommand(sk, con);
                            cmd.ExecuteReader();
                            //sk = "DROP TABLE passive_Week_up";
                            //cmd = new OleDbCommand(sk, con);
                            //cmd.ExecuteReader();

                            string nwcmd = "insert into [passive_Week_up] select [passive_Week].* from [passive_Week] WHERE [Index] = " + checkindbill1 + "";

                            cmd = new OleDbCommand(nwcmd, con);
                            cmd.ExecuteReader();
                            //  comboBox1.Items.Add("Active TOD Zone");

                            tNode = treeView2.Nodes[0].Nodes.Add("Passive Week");
                        }

                    }

                    if ((Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "RND") || (Login_Page.comboValue == "BSES"))
                    {

                        ds = new DataSet();
                        skkk = "Delete * From TransStatus_up";
                        cmd = new OleDbCommand(skkk, con);
                        cmd.ExecuteReader();
                        //skkk = "DROP TABLE TransStatus_up";
                        //cmd = new OleDbCommand(skkk, con);
                        //cmd.ExecuteReader();
                        // nwcmddd = "SELECT * INTO TransStatus_up FROM TransStatus WHERE [Index] = " + checkindbill1 + "";
                        nwcmddd = "insert into [TransStatus_up] select [TransStatus].* from [TransStatus] WHERE [Index] = " + checkindbill1 + "";

                        cmd = new OleDbCommand(nwcmddd, con);
                        cmd.ExecuteReader();
                        sql1 = "SELECT * FROM TransStatus_up WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing10");
                        if (ds.Tables["Billing10"].Rows.Count >= 1)
                        {


                            tNode = treeView2.Nodes[0].Nodes.Add("Self Diagnostic");

                        }
                    }

                    if (Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "FIELD")
                    {
                        if (Login_Page.comboValue == "ADMIN" && Login_Page.departmentValue == "FIELD")
                        {
                            string sql2 = "SELECT * FROM GeneralTbl WHERE [Index] = ? AND MeterSerialNo = ?";
                            da = new OleDbDataAdapter(sql2, con);
                            da.SelectCommand.Parameters.AddWithValue("?", checkindbill1);
                            da.SelectCommand.Parameters.AddWithValue("?", mtr);

                            DataTable dtConfig = new DataTable("Confirguration");
                            da.Fill(dtConfig);

                            if (dtConfig.Rows.Count >= 1 && dtConfig.Rows[0][0].ToString() != "")
                            {
                                treeView2.Nodes[0].Nodes.Add("Configuration");
                            }
                        }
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
            pictureBox1.Visible = false;
        }
        string data = "";
        //public void ObisCode(string obiscode)
        //{
        //    data = "";
        //    if (obiscode == "00005E5B0BFF")
        //    { data = "Category"; }
        //    if (obiscode == "0100600500FF")
        //    { data = "selfDiagnostic"; }
        //    if (obiscode == "0100600501FF")
        //    { data = "Phase Sequence"; }
        //    if (obiscode == "0100600502FF")
        //    { data = "Voltage Sequence"; }
        //    if (obiscode == "00005E5B0CFF")
        //    { data = "Meter Rating"; }
        //    if (obiscode == "0000000100FF")
        //    { data = "BILLING PERIOD COUNTER"; }
        //    if (obiscode == "0000000101FF")
        //    { data = "AVAILABLE BILLINGPERIOD"; }

        //    if (obiscode == "BILLING PERIOD")
        //    { data = "0.0.0.1.2.255"; }  ///
        //    if (obiscode == "BILLING Date")
        //    { data = "0.0.0.1.2.255"; }
        //    if (obiscode == "Real Time Clock (Date and Time)")///
        //    { data = "0.0.1.0.0.255"; }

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

        //    if (obiscode == "CUMULATIVE TAMP COUNT")///
        //    { data = "0.0.94.91.0.255"; }

        //    if (obiscode == "POWER FAILURE DURATION")///
        //    { data = "0.0.94.91.8.255"; }

        //    if (obiscode == "00005E5B09FF")
        //    { data = "METER TYPE"; }
        //    if (obiscode == "00002A0000FF")
        //    //   { data = "METER Make"; }
        //    { data = "Logical Device name"; }
        //    if (obiscode == "MeterSerialNo")///
        //    { data = "0.0.96.1.0.255"; }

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

        //    if (obiscode == "Block energy Kvarh-lag")  ///
        //    { data = "1.0.5.29.0.255"; }
        //    if (obiscode == "Block energy Kvarh-lead")///
        //    { data = "1.0.8.29.0.255"; }

        //    if (obiscode == "Cumulative Energy, kWh (Import)")//
        //    { data = "1.0.1.8.0.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh (Import)")//
        //    { data = "1.0.9.8.0.255"; }
        //    if (obiscode == "0100030700FF")
        //    { data = "REACTIVE POWER(Kvar)"; }
        //    ///
        //    if (obiscode == "CUMM ENERGY KVARH LEAD(I)")//
        //    { data = "1.0.8.8.0.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ1(I)")//
        //    { data = "1.0.8.8.1.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ2(I)")//
        //    { data = "1.0.8.8.2.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ3(I)")//
        //    { data = "1.0.8.8.3.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ4(I)")//
        //    { data = "1.0.8.8.4.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ5(I)")//
        //    { data = "1.0.8.8.5.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ6(I)")//
        //    { data = "1.0.8.8.6.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ7(I)")//
        //    { data = "1.0.8.8.7.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ8(I)")//
        //    { data = "1.0.8.8.8.255"; }
        //    ///
        //    if (obiscode == "CUMM ENERGY KVARH LEAD(E)")//
        //    { data = "1.0.7.8.0.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ1(E)")//
        //    { data = "1.0.8.8.1.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ2(E)")//
        //    { data = "1.0.8.8.2.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ3(E)")//
        //    { data = "1.0.8.8.3.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ4(E)")//
        //    { data = "1.0.8.8.4.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ5(E)")//
        //    { data = "1.0.8.8.5.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ6(E)")//
        //    { data = "1.0.8.8.6.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ7(E)")//
        //    { data = "1.0.8.8.7.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LEAD-TZ8(E)")//
        //    { data = "1.0.8.8.8.255"; }

        //    if (obiscode == "0100090700FF")
        //    { data = "APPARENT POWER(KVA)"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG(I)")//
        //    { data = "1.0.5.8.0.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG(E)")//
        //    { data = "1.0.6.8.0.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG-TZ1")//
        //    { data = "1.0.5.8.1.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG-TZ2")//
        //    { data = "1.0.5.8.2.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG-TZ3")//
        //    { data = "1.0.5.8.3.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG-TZ4")//
        //    { data = "1.0.5.8.4.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG-TZ5")//
        //    { data = "1.0.5.8.5.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG-TZ6")//
        //    { data = "1.0.5.8.6.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG-TZ7")//
        //    { data = "1.0.5.8.7.255"; }
        //    if (obiscode == "CUMM ENERGY KVARH LAG-TZ8")//
        //    { data = "1.0.5.8.8.255"; }
        //    //if (obiscode == "01000D0700FF")
        //    //{ data = "INSTANT 3-PHASE PF"; }
        //    if (obiscode == "01000E0700FF")
        //    { data = "INSTANT FREQUENCY"; }
        //    if (obiscode == "CURRENT(Ir)")///
        //    { data = "1.0.31.7.0.255"; }
        //    if (obiscode == "VOLTAGE(Vr)")
        //    { data = "1.0.32.7.255"; }
        //    if (obiscode == "01001F1B00FF")
        //    { data = "Avg CURRENT(Ir)"; }
        //    if (obiscode == "0100201B00FF")
        //    { data = "Avg VOLTAGE(Vr)"; }
        //    if (obiscode == "SIGNED PF(R-PHASE)")///
        //    { data = "1.0.33.7.0.255"; }
        //    if (obiscode == "CURRENT(Iy)")
        //    { data = "1.0.51.7.0.255"; }
        //    if (obiscode == "VOLTAGE(Vy)")
        //    { data = "1.0.52.7.0.255"; }
        //    if (obiscode == "0100331B00FF")
        //    { data = "Avg CURRENT(Iy)"; }
        //    if (obiscode == "0100341B00FF")
        //    { data = "Avg VOLTAGE(Vy)"; }
        //    if (obiscode == "SIGNED PF(Y-PHASE)")
        //    { data = "1.0.53.7.0.255"; }
        //    if (obiscode == "CURRENT(Ib)")
        //    { data = "1.0.71.7.0.255"; }
        //    if (obiscode == "0100480700FF")//VOLTAGE(Vb)
        //    { data = "1.0.72.7.0.255"; }
        //    if (obiscode == "0100471B00FF")
        //    { data = "Avg CURRENT(Ib)"; }
        //    if (obiscode == "0100481B00FF")
        //    { data = "Avg VOLTAGE(Vb) "; }
        //    if (obiscode == "0100490700FF")///SIGNED PF(B-PHASE)
        //    { data = "1.0.73.7.0.255"; }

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
        //    if (obiscode == "Real Time Clock (Date and Time)")//
        //    { data = "0.0.1.0.0.255"; }
        //    if (obiscode == "01000C0700FF")
        //    { data = "Voltage"; }
        //    if (obiscode == "01000C1B00FF")
        //    { data = "Average Voltage"; }


        //    if (obiscode == "01000B0700FF")
        //    { data = "Phase Current"; }
        //    if (obiscode == "Neutral Current")///
        //    { data = "1.0.91.7.0.255"; }
        //    if (obiscode == "Power Factor")///
        //    { data = "1.0.13.7.0.255"; }
        //    if (obiscode == "Frequency")//
        //    { data = "1.0.14.7.0.255"; }
        //    if (obiscode == "Apparent power")//
        //    { data = "1.0.9.7.0.255"; }
        //    if (obiscode == "Active power")///
        //    { data = "1.0.1.7.0.255"; }
        //    if (obiscode == "Cumulative Energy, kWh (Import)")
        //    { data = "1.0.1.8.0.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ1 (Import)")
        //    { data = "1.0.1.8.1.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ2 (Import)")
        //    { data = "1.0.1.8.2.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ3 (Import)")
        //    { data = "1.0.1.8.3.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ4 (Import)")
        //    { data = "1.0.1.8.4.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ5 (Import)")
        //    { data = "1.0.1.8.5.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ6 (Import))
        //    { data = "1.0.1.8.6.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ7 (Import)")
        //    { data = "1.0.1.8.7.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ8 (Import)")
        //    { data = "1.0.1.8.8.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh (Import)")
        //    { data = "1.0.9.8.0.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ1 (Import)")
        //    { data = "1.0.9.8.1.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ2 (Import)")
        //    { data = "1.0.9.8.2.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ3 (Import)")
        //    { data = "1.0.9.8.3.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ4 (Import)")
        //    { data = "1.0.9.8.4.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ5 (Import)")
        //    { data = "1.0.9.8.5.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ6 (Import)")
        //    { data = "1.0.9.8.6.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ7 (Import)")
        //    { data = "1.0.9.8.7.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ8 (Import)")
        //    { data = "1.0.9.8.8.255"; }
        //    if (obiscode == "MD, kW (Import)")
        //    { data = "1.0.1.6.0.255"; }
        //    if (obiscode == "MD kW - Date & Time (Import)")
        //    { data = "1.0.1.6.0.255"; }
        //    if (obiscode == "MD kW - TZ1 (Import)")
        //    { data = "1.0.1.6.1.255"; }
        //    if (obiscode == "MD TZ1 kW - Date & Time (Import)")
        //    { data = "1.0.1.6.1.255"; }
        //    if (obiscode == "MD kW - TZ2 (Import)")
        //    { data = "1.0.1.6.2.255"; }
        //    if (obiscode == "MD TZ2 kW - Date & Time (Import)")
        //    { data = "1.0.1.6.2.255"; }
        //    if (obiscode == "MD kW - TZ3 (Import)")
        //    { data = "1.0.1.6.3.255"; }
        //    if (obiscode == "MD TZ3 kW - Date & Time (Import)")
        //    { data = "1.0.1.6.3.255"; }
        //    if (obiscode == "MD kW - TZ4 (Import)")
        //    { data = "1.0.1.6.4.255"; }
        //    if (obiscode == "MD TZ4 kW - Date & Time (Import)")
        //    { data = "1.0.1.6.4.255"; }
        //    if (obiscode == "MD kW - TZ5 (Import)")
        //    { data = "1.0.1.6.5.255"; }
        //    if (obiscode == "MD TZ5 kW - Date & Time (Import)")
        //    { data = "1.0.1.6.5.255"; }
        //    if (obiscode == "MD kW - TZ6 (Import)")
        //    { data = "1.0.1.6.6.255"; }
        //    if (obiscode == "MD TZ6 kW - Date & Time (Import)")
        //    { data = "1.0.1.6.6.255"; }
        //    if (obiscode == "MD kW - TZ7 (Import)")
        //    { data = "1.0.1.6.7.255"; }
        //    if (obiscode == "MD TZ7 kW - Date & Time (Import)")
        //    { data = "1.0.1.6.7.255"; }
        //    if (obiscode == "MD kW - TZ8 (Import)")
        //    { data = "1.0.1.6.8.255"; }
        //    if (obiscode == "MD TZ8 kW - Date & Time (Import)")
        //    { data = "1.0.1.6.8.255"; }
        //    if (obiscode == "MD, kVA (Import)")
        //    { data = "1.0.9.6.0.255"; }
        //    if (obiscode == "MD kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.0.255"; }

        //    if (obiscode == "MD kVA - TZ1 (Import)")
        //    { data = "1.0.9.6.1.255"; }
        //    if (obiscode == "MD TZ1 kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.1.255"; }
        //    if (obiscode == "MD kVA - TZ2 (Import)")
        //    { data = "1.0.9.6.2.255"; }
        //    if (obiscode == "MD TZ2 kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.2.255"; }
        //    if (obiscode == "MD kVA - TZ3 (Import)")
        //    { data = "1.0.9.6.3.255"; }
        //    if (obiscode == "MD TZ3 kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.3.255"; }
        //    if (obiscode == "MD kVA - TZ4 (Import)")
        //    { data = "1.0.9.6.4.255"; }
        //    if (obiscode == "MD TZ4 kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.4.255"; }
        //    if (obiscode == "MD kVA - TZ5 (Import)")
        //    { data = "1.0.9.6.5.255"; }
        //    if (obiscode == "MD TZ5 kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.5.255"; }
        //    if (obiscode == "MD kVA - TZ6 (Import)")
        //    { data = "1.0.9.6.6.255"; }
        //    if (obiscode == "MD TZ6 kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.6.255"; }
        //    if (obiscode == "MD kVA - TZ7 (Import)")
        //    { data = "1.0.9.6.7.255"; }
        //    if (obiscode == "MD TZ7 kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.7.255"; }
        //    if (obiscode == "MD kVA - TZ8 (Import)")
        //    { data = "1.0.9.6.8.255"; }
        //    if (obiscode == "MD TZ8 kVA - Date & Time (Import)")
        //    { data = "1.0.9.6.8.255"; }
        //    ////export//
        //    if (obiscode == "Cumulative Energy, kWh (Export)")
        //    { data = "1.0.2.8.0.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ1 (Export)")
        //    { data = "1.0.2.8.1.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ2 (Export)")
        //    { data = "1.0.2.8.2.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ3 (Export)")
        //    { data = "1.0.2.8.3.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ4 (Export)")
        //    { data = "1.0.2.8.4.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ5 (Export)")
        //    { data = "1.0.2.8.5.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ6 (Export)")
        //    { data = "1.0.2.8.6.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ7 (Export)")
        //    { data = "1.0.2.8.7.255"; }
        //    if (obiscode == "Cumulative Energy, kWh for TZ8 (Export)")
        //    { data = "1.0.2.8.8.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh (Export)")
        //    { data = "1.0.10.8.0.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ1 (Export)")
        //    { data = "1.0.10.8.1.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ2 (Export)")
        //    { data = "1.0.10.8.2.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ3 (Export)")
        //    { data = "1.0.10.8.3.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ4 (Export)")
        //    { data = "1.0.10.8.4.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ5 (Export)")
        //    { data = "1.0.10.8.5.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ6 (Export)")
        //    { data = "1.0.10.8.6.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ7 (Export)")
        //    { data = "1.0.10.8.7.255"; }
        //    if (obiscode == "Cumulative Energy, kVAh for TZ8 (Export)")
        //    { data = "1.0.10.8.8.255"; }
        //    if (obiscode == "MD, kW (Export)")
        //    { data = "1.0.2.6.0.255"; }
        //    if (obiscode == "MD kW - Date & Time (Export)")
        //    { data = "1.0.2.6.0.255"; }
        //    if (obiscode == "MD kW - TZ1 (Export)")
        //    { data = "1.0.2.6.1.255"; }
        //    if (obiscode == "MD TZ1 kW - Date & Time (Export)")
        //    { data = "1.0.2.6.1.255"; }
        //    if (obiscode == "MD kW - TZ2 (Export)")
        //    { data = "1.0.2.6.2.255"; }
        //    if (obiscode == "MD TZ2 kW - Date & Time (Export)")
        //    { data = "1.0.2.6.2.255"; }
        //    if (obiscode == "MD kW - TZ3 (Export)")
        //    { data = "1.0.2.6.3.255"; }
        //    if (obiscode == "MD TZ3 kW - Date & Time (Export)")
        //    { data = "1.0.2.6.3.255"; }
        //    if (obiscode == "MD kW - TZ4 (Export)")
        //    { data = "1.0.2.6.4.255"; }
        //    if (obiscode == "MD TZ4 kW - Date & Time (Export)")
        //    { data = "1.0.2.6.4.255"; }
        //    if (obiscode == "MD kW - TZ5 (Export)")
        //    { data = "1.0.2.6.5.255"; }
        //    if (obiscode == "MD TZ5 kW - Date & Time (Export)")
        //    { data = "1.0.2.6.5.255"; }
        //    if (obiscode == "MD kW - TZ6 (Export)")
        //    { data = "1.0.2.6.6.255"; }
        //    if (obiscode == "MD TZ6 kW - Date & Time (Export)")
        //    { data = "1.0.2.6.6.255"; }
        //    if (obiscode == "MD kW - TZ7 (Export)")
        //    { data = "1.0.2.6.7.255"; }
        //    if (obiscode == "MD TZ7 kW - Date & Time (Export)")
        //    { data = "1.0.2.6.7.255"; }
        //    if (obiscode == "MD kW - TZ8 (Export)")
        //    { data = "1.0.2.6.8.255"; }
        //    if (obiscode == "MD TZ8 kW - Date & Time (Export)")
        //    { data = "1.0.2.6.8.255"; }
        //    if (obiscode == "MD, kVA (Export)")
        //    { data = "1.0.10.6.0.255"; }
        //    if (obiscode == "MD kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.0.255"; }

        //    if (obiscode == "MD kVA - TZ1 (Export)")
        //    { data = "1.0.10.6.1.255"; }
        //    if (obiscode == "MD TZ1 kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.1.255"; }
        //    if (obiscode == "MD kVA - TZ2 (Export)")
        //    { data = "1.0.10.6.2.255"; }
        //    if (obiscode == "MD TZ2 kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.2.255"; }
        //    if (obiscode == "MD kVA - TZ3 (Export)")
        //    { data = "1.0.10.6.3.255"; }
        //    if (obiscode == "MD TZ3 kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.3.255"; }
        //    if (obiscode == "MD kVA - TZ4 (Export)")
        //    { data = "1.0.10.6.4.255"; }
        //    if (obiscode == "MD TZ4 kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.4.255"; }
        //    if (obiscode == "MD kVA-TZ5 (Export)")
        //    { data = "1.0.10.6.5.255"; }
        //    if (obiscode == "MD TZ5 kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.5.255"; }
        //    if (obiscode == "MD kVA-TZ6 (Export)")
        //    { data = "1.0.10.6.6.255"; }
        //    if (obiscode == "MD TZ6 kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.6.255"; }
        //    if (obiscode == "MD kVA-TZ7 (Export)")
        //    { data = "1.0.10.6.7.255"; }
        //    if (obiscode == "MD TZ7 kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.7.255"; }
        //    if (obiscode == "MD kVA-TZ8 (Export)")
        //    { data = "1.0.10.6.8.255"; }
        //    if (obiscode == "MD TZ8 kVA - Date & Time (Export)")
        //    { data = "1.0.10.6.8.255"; }
        //    ////
        //    if (obiscode == "00005E5B0EFF")
        //    { data = "POH"; }
        //   // if (obiscode == "Tamper Count")
        //   // { data = "0.0.254.251.0.255"; }//
        //    if (obiscode == "Tamper Count")
        //    { data = "0.0.94.91.0.255"; }//
        //    if (obiscode == "00005E5BFBFF")
        //    { data = "Monthly Tamper Count"; }
        //    if (obiscode == "Billing Count")///
        //    { data = "0.0.0.1.0.255"; }
        //    if (obiscode == "Programing Count")///
        //    { data = "0.0.96.2.0.255"; }
        //    if (obiscode == "0100011D00FF")
        //    { data = "Block Kwh"; }
        //    if (obiscode == "0100091D00FF")
        //    { data = "Block Kvah"; }
        //    if (obiscode == "Average Power Factor for Billing Period")//
        //    { data = "1.0.13.0.0.255"; }
        //    if (obiscode == "Average PF for Billing Period Export")//
        //    { data = "1.0.13.0.128.255"; }
        //    if (obiscode == "01005E5B0EFF")
        //    { data = "Active ccurrent"; }
        //    if (obiscode == "Total power on time")//
        //    { data = "0.0.94.91.13.255"; }
        //    if (obiscode == "00000F0000FF")
        //    { data = "Billday"; }
        //    if (obiscode == "POH(RPh)")//
        //    { data = "0.0.94.91.252.255"; }
        //    if (obiscode == "POH(YPh)")//
        //    { data = "0.0.94.91.253.255"; }
        //    if (obiscode == "POH(BPh)")//
        //    { data = "0.0.94.91.254.255"; }
        //    if (obiscode == "MinVolatge")//
        //    { data = "1.0.12.254.0.255"; }
        //}
        public void ObisCodeunitinst(string obiscode)
        {
            this.data = "";
            if (obiscode == "00005E5B0BFF")
            {
                this.data = "Category";
            }
            if (obiscode == "0080600004FF")
            {
                this.data = "Signal Strength ( RSSI )";
            }
            if (obiscode == "0100600500FF")
            {
                this.data = "SelfDiagnostic";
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
            if (obiscode.Contains("Cumulative Energy kVArh LEAD"))
            {
                this.data = "kVArh";
            }
            if (obiscode == "Signal Strength ( RSSI )")
            {
                this.data = "dBm";
            }
            if (obiscode == "Apparent power (kVA)")
            {
                this.data = "kVA";
            }
            if (obiscode == "Active Power (kW)")
            {
                this.data = "kW";
            }
            if (obiscode.Contains("Cumulative Energy kVArh") || obiscode.Contains("Cumulative Energy, kVArh"))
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
                this.data = "DD/MM/YYYY HH:MM:SS";
            }
            if ((obiscode == "Frequency (Hz)") || (obiscode == "INSTANT FREQUENCY"))
            {
                this.data = "Hz";
            }
            //if ((((obiscode == "R-Ph Apparent Power") || (obiscode == "Y-Ph Apparent Power"))) || (obiscode == "B-Ph Apparent Power"))
            //{
            //    this.data = "kVA";
            //}
            // if (((obiscode == "Active Power (kW)") || (obiscode == "Load Limit Value (kW)") || ((obiscode == "R-Ph Active Power") || (obiscode == "Y-Ph Active Power"))) || (obiscode == "B-Ph Active Power"))
            if ((obiscode == "Load Limit Value (kW)"))
            {
                this.data = "kW";
            }
            if (obiscode.Contains("MD, kVA (Import)"))
            {
                this.data = "kVA";
            }
            if (obiscode.Contains("MD, kW (Import)"))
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
            if (obiscode.Contains("Cumulative Energy, kWh (Import)"))
            {
                this.data = "kWh";
            }
            if (obiscode.Contains("Cumulative Energy, kVAh (Export)"))
            {
                this.data = "kVAh";
            }
            if (obiscode.Contains("Cumulative Energy, kWh (Export)"))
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
            if (obiscode.Contains("Cumulative Energy, kVAh (Import)"))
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
            if (obiscode.Contains("Maximum Demand - kW") || obiscode.Contains("Maximum Demand kW"))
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
            if (obiscode.Contains("Maximum Demand -  kVA") || obiscode.Contains("Maximum Demand kVA") || obiscode.Contains("MD, kVA"))
            {
                if (obiscode.Contains("Date & Time") || obiscode.Contains("Date")|| obiscode.Contains("Time"))
                {
                    this.data = "";
                }
                else
                {
                    this.data = "kVA";
                }
            }
            if (obiscode.Contains("Maximum Demand -  kW") || obiscode.Contains("Maximum Demand kW") || obiscode.Contains("MD, kW"))
            {
                if (obiscode.Contains("Date & Time") || obiscode.Contains("Date") || obiscode.Contains("Time"))
                {
                    this.data = "";
                }
                else
                {
                    this.data = "kW";
                }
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
            if ((obiscode == "Cumulative Power ON Duration(Min)") || (obiscode == "Cumulative Power Failure Duration") || (obiscode == "Total power on time") || (obiscode == "Cumulative Power ON Duration (min)") || (obiscode == "Billing Power OFF Duration") || (obiscode == "Billing Power On Duration"))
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
        public void ObisCode(string obiscode)
        {
            this.data = "";
            //if (obiscode == "0100600500FF")
            //{
            //    this.data = "selfDiagnostic";
            //}
            if (obiscode == "00005E5B0BFF")
            {
                this.data = "Category";
            }
            if (obiscode == "0100600500FF")
            {
                this.data = "SelfDiagnostic";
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
            if (obiscode == "Signal Strength ( RSSI )")
            {
                this.data = "0.128.96.0.4.255";
            }
            if (obiscode == "Real Time Clock (Date and Time)")
            {
                this.data = "0.0.1.0.0.255";
            }
            if (obiscode == "Cumulative Power ON Duration (min)")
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
            if (obiscode == "SelfDiagnostic")
            {
                this.data = "1.0.96.5.0.255";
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
            if (obiscode == "Cumulative Energy, kWh (Import)")
            {
                this.data = "1.0.1.8.0.255";
            }
            if (obiscode == "Cumulative Energy, kVAh (Import)")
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
            if (obiscode == "Cumulative Energy, kVArh LAG (Import)")
            {
                this.data = "1.0.5.8.0.255";
            }
            if (obiscode == "Cumulative Energy, kVArh LEAD (Import)")
            {
                this.data = "1.0.8.8.0.255";
            }
            if (obiscode == "Cumulative Energy kVArh LAG (Export)")
            {
                this.data = "1.0.7.8.0.255";
            }
            if (obiscode == "Cumulative Energy kVArh LEAD (Export)")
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
            if (obiscode == "Frequency (Hz)")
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
            if (obiscode == "Cumulative Energy, kWh (Import)")
            {
                this.data = "1.0.1.8.0.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ1 (Import)")
            {
                this.data = "1.0.1.8.1.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ2 (Import)")
            {
                this.data = "1.0.1.8.2.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ3 (Import)")
            {
                this.data = "1.0.1.8.3.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ4 (Import)")
            {
                this.data = "1.0.1.8.4.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ5 (Import)")
            {
                this.data = "1.0.1.8.5.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ6 (Import)")
            {
                this.data = "1.0.1.8.6.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ7 (Import)")
            {
                this.data = "1.0.1.8.7.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ8 (Import)")
            {
                this.data = "1.0.1.8.8.255";
            }
            if (obiscode == "Cumulative Energy, kVAh (Import)")
            {
                this.data = "1.0.9.8.0.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ1 (Import)")
            {
                this.data = "1.0.9.8.1.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ2 (Import)")
            {
                this.data = "1.0.9.8.2.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ3 (Import)")
            {
                this.data = "1.0.9.8.3.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ4 (Import)")
            {
                this.data = "1.0.9.8.4.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ5 (Import)")
            {
                this.data = "1.0.9.8.5.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ6 (Import)")
            {
                this.data = "1.0.9.8.6.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ7 (Import)")
            {
                this.data = "1.0.9.8.7.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ8 (Import)")
            {
                this.data = "1.0.9.8.8.255";
            }
            if (obiscode == "MD, kW (Import)")
            {
                this.data = "1.0.1.6.0.255";
            }
            if (obiscode == "MD kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.0.255";
            }
            if (obiscode == "MD kW - TZ1 (Import)")
            {
                this.data = "1.0.1.6.1.255";
            }
            if (obiscode == "MD TZ1 kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.1.255";
            }
            if (obiscode == "MD kW - TZ2 (Import)")
            {
                this.data = "1.0.1.6.2.255";
            }
            if (obiscode == "MD TZ2 kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.2.255";
            }
            if (obiscode == "MD kW - TZ3 (Import)")
            {
                this.data = "1.0.1.6.3.255";
            }
            if (obiscode == "MD TZ3 kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.3.255";
            }
            if (obiscode == "MD kW - TZ4 (Import)")
            {
                this.data = "1.0.1.6.4.255";
            }
            if (obiscode == "MD TZ4 kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.4.255";
            }
            if (obiscode == "MD kW - TZ5 (Import)")
            {
                this.data = "1.0.1.6.5.255";
            }
            if (obiscode == "MD TZ5 kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.5.255";
            }
            if (obiscode == "MD kW - TZ6 (Import)")
            {
                this.data = "1.0.1.6.6.255";
            }
            if (obiscode == "MD TZ6 kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.6.255";
            }
            if (obiscode == "MD kW - TZ7 (Import)")
            {
                this.data = "1.0.1.6.7.255";
            }
            if (obiscode == "MD TZ7 kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.7.255";
            }
            if (obiscode == "MD kW - TZ8 (Import)")
            {
                this.data = "1.0.1.6.8.255";
            }
            if (obiscode == "MD TZ8 kW - Date & Time (Import)")
            {
                this.data = "1.0.1.6.8.255";
            }
            if (obiscode == "MD, kVA (Import)")
            {
                this.data = "1.0.9.6.0.255";
            }
            if (obiscode == "MD kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.0.255";
            }
            if (obiscode == "MD kVA - TZ1 (Import)")
            {
                this.data = "1.0.9.6.1.255";
            }
            if (obiscode == "MD TZ1 kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.1.255";
            }
            if (obiscode == "MD kVA - TZ2 (Import)")
            {
                this.data = "1.0.9.6.2.255";
            }
            if (obiscode == "MD TZ2 kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.2.255";
            }
            if (obiscode == "MD kVA - TZ3 (Import)")
            {
                this.data = "1.0.9.6.3.255";
            }
            if (obiscode == "MD TZ3 kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.3.255";
            }
            if (obiscode == "MD kVA - TZ4 (Import)")
            {
                this.data = "1.0.9.6.4.255";
            }
            if (obiscode == "MD TZ4 kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.4.255";
            }
            if (obiscode == "MD kVA - TZ5 (Import)")
            {
                this.data = "1.0.9.6.5.255";
            }
            if (obiscode == "MD TZ5 kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.5.255";
            }
            if (obiscode == "MD kVA - TZ6 (Import)")
            {
                this.data = "1.0.9.6.6.255";
            }
            if (obiscode == "MD TZ6 kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.6.255";
            }
            if (obiscode == "MD kVA - TZ7 (Import)")
            {
                this.data = "1.0.9.6.7.255";
            }
            if (obiscode == "MD TZ7 kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.7.255";
            }
            if (obiscode == "MD kVA - TZ8 (Import)")
            {
                this.data = "1.0.9.6.8.255";
            }
            if (obiscode == "MD TZ8 kVA - Date & Time (Import)")
            {
                this.data = "1.0.9.6.8.255";
            }
            if (obiscode == "Cumulative Energy, kWh (Export)")
            {
                this.data = "1.0.2.8.0.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ1 (Export)")
            {
                this.data = "1.0.2.8.1.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ2 (Export)")
            {
                this.data = "1.0.2.8.2.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ3 (Export)")
            {
                this.data = "1.0.2.8.3.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ4 (Export)")
            {
                this.data = "1.0.2.8.4.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ5 (Export)")
            {
                this.data = "1.0.2.8.5.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ6 (Export)")
            {
                this.data = "1.0.2.8.6.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ7 (Export)")
            {
                this.data = "1.0.2.8.7.255";
            }
            if (obiscode == "Cumulative Energy, kWh for TZ8 (Export)")
            {
                this.data = "1.0.2.8.8.255";
            }
            if (obiscode == "Cumulative Energy, kVAh (Export)")
            {
                this.data = "1.0.10.8.0.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ1 (Export)")
            {
                this.data = "1.0.10.8.1.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ2 (Export)")
            {
                this.data = "1.0.10.8.2.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ3 (Export)")
            {
                this.data = "1.0.10.8.3.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ4 (Export)")
            {
                this.data = "1.0.10.8.4.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ5 (Export)")
            {
                this.data = "1.0.10.8.5.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ6 (Export)")
            {
                this.data = "1.0.10.8.6.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ7 (Export)")
            {
                this.data = "1.0.10.8.7.255";
            }
            if (obiscode == "Cumulative Energy, kVAh for TZ8 (Export)")
            {
                this.data = "1.0.10.8.8.255";
            }
            if (obiscode == "MD, kW (Export)")
            {
                this.data = "1.0.2.6.0.255";
            }
            if (obiscode == "MD kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.0.255";
            }
            if (obiscode == "MD kW - TZ1 (Export)")
            {
                this.data = "1.0.2.6.1.255";
            }
            if (obiscode == "MD TZ1 kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.1.255";
            }
            if (obiscode == "MD kW - TZ2 (Export)")
            {
                this.data = "1.0.2.6.2.255";
            }
            if (obiscode == "MD TZ2 kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.2.255";
            }
            if (obiscode == "MD kW - TZ3 (Export)")
            {
                this.data = "1.0.2.6.3.255";
            }
            if (obiscode == "MD TZ3 kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.3.255";
            }
            if (obiscode == "MD kW - TZ4 (Export)")
            {
                this.data = "1.0.2.6.4.255";
            }
            if (obiscode == "MD TZ4 kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.4.255";
            }
            if (obiscode == "MD kW - TZ5 (Export)")
            {
                this.data = "1.0.2.6.5.255";
            }
            if (obiscode == "MD TZ5 kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.5.255";
            }
            if (obiscode == "MD kW - TZ6 (Export)")
            {
                this.data = "1.0.2.6.6.255";
            }
            if (obiscode == "MD TZ6 kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.6.255";
            }
            if (obiscode == "MD kW - TZ7 (Export)")
            {
                this.data = "1.0.2.6.7.255";
            }
            if (obiscode == "MD TZ7 kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.7.255";
            }
            if (obiscode == "MD kW - TZ8 (Export)")
            {
                this.data = "1.0.2.6.8.255";
            }
            if (obiscode == "MD TZ8 kW - Date & Time (Export)")
            {
                this.data = "1.0.2.6.8.255";
            }
            if (obiscode == "MD, kVA (Export)")
            {
                this.data = "1.0.10.6.0.255";
            }
            if (obiscode == "MD kVA - Date & Time (Export)")
            {
                this.data = "1.0.10.6.0.255";
            }
            if (obiscode == "MD kVA - TZ1 (Export)")
            {
                this.data = "1.0.10.6.1.255";
            }
            if (obiscode == "MD TZ1 kVA - Date & Time (Export)")
            {
                this.data = "1.0.10.6.1.255";
            }
            if (obiscode == "MD kVA - TZ2 (Export)")
            {
                this.data = "1.0.10.6.2.255";
            }
            if (obiscode == "MD TZ2 kVA - Date & Time (Export)")
            {
                this.data = "1.0.10.6.2.255";
            }
            if (obiscode == "MD kVA - TZ3 (Export)")
            {
                this.data = "1.0.10.6.3.255";
            }
            if (obiscode == "MD TZ3 kVA - Date & Time (Export)")
            {
                this.data = "1.0.10.6.3.255";
            }
            if (obiscode == "MD kVA - TZ4 (Export)")
            {
                this.data = "1.0.10.6.4.255";
            }
            if (obiscode == "MD TZ4 kVA - Date & Time (Export)")
            {
                this.data = "1.0.10.6.4.255";
            }
            if (obiscode == "MD kVA-TZ5 (Export)")
            {
                this.data = "1.0.10.6.5.255";
            }
            if (obiscode == "MD TZ5 kVA - Date & Time (Export)")
            {
                this.data = "1.0.10.6.5.255";
            }
            if (obiscode == "MD kVA-TZ6 (Export)")
            {
                this.data = "1.0.10.6.6.255";
            }
            if (obiscode == "MD TZ6 kVA - Date & Time (Export)")
            {
                this.data = "1.0.10.6.6.255";
            }
            if (obiscode == "MD kVA-TZ7 (Export)")
            {
                this.data = "1.0.10.6.7.255";
            }
            if (obiscode == "MD TZ7 kVA - Date & Time (Export)")
            {
                this.data = "1.0.10.6.7.255";
            }
            if (obiscode == "MD kVA-TZ8 (Export)")
            {
                this.data = "1.0.10.6.8.255";
            }
            if (obiscode == "MD TZ8 kVA - Date & Time (Export)")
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
                this.data = "1.0.84.0.0.255";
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
            if (obiscode == "Billing Power OFF Duration")
            {
                this.data = "0.0.94.91.7.255";

            }
            //
            if (obiscode == "Cumulative Net Energy, kWh")
            {
                this.data = "1.0.16.8.0.255";
            }
            if (obiscode == "Cumulative Active Maximum Demand(I)")
            {
                this.data = "1.0.1.2.0.255";
            }
            if (obiscode == "Cumulative Apparent Maximum Demand(I)")
            {
                this.data = "1.0.2.2.0.255";
            }
            if (obiscode == "Cumulative Active Maximum Demand(E)")
            {
                this.data = "1.0.10.2.0.255";
            }
            if (obiscode == "Cumulative Apparent Maximum Demand(E)")
            {
                this.data = "1.0.09.2.0.255";
            }
            if (obiscode == "Cumulative Net Energy, kWh for TZ1")
            {
                this.data = "1.0.16.8.1.255";
            }
            if (obiscode == "Cumulative Net Energy, kWh for TZ2")
            {
                this.data = "1.0.16.8.2.255";
            }
            if (obiscode == "Cumulative Net Energy, kWh for TZ3")
            {
                this.data = "1.0.16.8.3.255";
            }
            if (obiscode == "Cumulative Net Energy, kWh for TZ4")
            {
                this.data = "1.0.16.8.4.255";
            }
            if (obiscode == "Cumulative Net Energy, kWh for TZ5")
            {
                this.data = "1.0.16.8.5.255";
            }
            if (obiscode == "Cumulative Net Energy, kWh for TZ6")
            {
                this.data = "1.0.16.8.6.255";
            }
            if (obiscode == "Cumulative Net Energy, kWh for TZ7")
            {
                this.data = "1.0.16.8.7.255";
            }
            if (obiscode == "Cumulative Net Energy, kWh for TZ8")
            {
                this.data = "1.0.16.8.8.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh")
            {
                this.data = "1.0.128.8.0.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh for TZ1")
            {
                this.data = "1.0.128.8.1.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh for TZ2")
            {
                this.data = "1.0.128.8.2.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh for TZ3")
            {
                this.data = "1.0.128.8.3.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh for TZ4")
            {
                this.data = "1.0.128.8.4.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh for TZ5")
            {
                this.data = "1.0.128.8.5.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh for TZ6")
            {
                this.data = "1.0.128.8.6.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh for TZ7")
            {
                this.data = "1.0.128.8.7.255";
            }
            if (obiscode == "Cumulative Net Energy, kVAh for TZ8")
            {
                this.data = "1.0.128.8.8.255";
            }
            ////
            if (obiscode == "THD Voltage")
            {
                this.data = "1.0.12.7.124.255";
            }
            if (obiscode == "THD Current")
            {
                this.data = "1.0.11.7.124.255";
            }

            ///// BSES
            if (obiscode == "Month of manufacture")
            {
                this.data = "0.128.169.128.128.255";
            }

            if (obiscode == "Meter constant")
            {
                this.data = "1.0.0.3.0.255";
            }

            if (obiscode == "Voltage rating")
            {
                this.data = "0.128.169.128.128.255";
            }

            if (obiscode == "NIC FW version")
            {
                this.data = "0.128.169.128.128.255";
            }
        }


        string obsiatt = "";
        private void treeView1_AfterSelect(object sender, TreeViewEventArgs e)
        {

        }

        private void deleteToolStripMenuItem_Click(object sender, EventArgs e)
        {
            con.Close();
            if (treeView1.SelectedNode.Text.ToString() != "All Meter" && treeView1.SelectedNode.Index != -1)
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
                    //    string mtr = delete.Substring(0, 6);
                    //   string rtc = delete.Remove(0, 7);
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
                        string[] tablesArray = new string[] { "CMRIID", "Instantaneousprofile", "LoadSuervay_Up", "LoadSuervay", "TransStatus", "Power_Tmp_Log", "GeneralTbl", "Temper_statusSort", "Voltage_Temper_statusSort", "Voltage_Temper_statusSort_Timespan", "Current_Temper_statusSort", "Current_Temper_statusSort_Timespan", "Up_Voltage_Temper_statusSort", "Up_Current_Temper_statusSort", "Event_tamper", "Billing_Profile", "Billing_Profile_Export", "Day_Load_Profile", "TODzones", "Active_calender", "passive_calender", "Active_Season", "passive_Season", "Active_Week", "passive_Week", "Active_TODzones", "passive_TODzones", "Programable_parameter", "CMRIID", "transction_tamper", "consumer_report", "NonRollOver_tamp" };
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
                    treeView1.Nodes[0].Nodes.Clear();
                    // con = new OleDbConnection(ConnectionString);
                    // con.Open();
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl  WHERE [RSDevice] = '" + Login_Page.boardname + "' order by [Index]";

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
                    // con.Close();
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
        TreeNode newNode3;
        private void printReportToolStripMenuItem_Click(object sender, EventArgs e)
        {
            try
            {
                if (treeView2.Nodes[0].Nodes.Count <= 0)
                {
                    MessageBox.Show("Please open report first Before Print....");
                    return;
                }
            }
            catch (Exception o)
            {
                MessageBox.Show("Please open report first Before Print....");
                return;
            }

                string login = "";
            // string passWd = "aewsiddhant";
            string passWd = "";
            try
            {

                string connectionString = null;
                string sql = null;
                con = new OleDbConnection(ConnectionString);

                con.Open();


                string[] Node = new string[0];
                foreach (TreeNode tn in treeView2.Nodes[0].Nodes)
                {
                    string a = tn.ToString();
                    a = a.Remove(0, 10);
                    Array.Resize(ref Node, Node.Length + 1);
                    Node[Node.Length - 1] = a;
                }
                if (treeView1.SelectedNode.Text != "All Meter" && treeView1.SelectedNode.Index >= 0)
                {
                    progressBar1.Visible = true;
                    RecoverProgressBar.Visible = false;
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };
                    string mtr = "";
                    // string g = treeView1.SelectedNode.Text.ToString();
                    string g = mtrnoo;
                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    gg = hh[1] + " " + hh[2];

                    string gg1 = hh[1] + hh[2];
                    string DATE = hh[1].Replace("/", "");
                    string TIME = hh[2].Replace(":", "");
                    gg1 = gg1.Replace("/", "");
                    gg1 = gg1.Replace(":", "");

                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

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


                    string foldername1 = "DLMSRP";
                    string allpath = mtr + "_" + DATE + "_" + TIME;

                    if (!Directory.Exists(@"C:\AEWBCS\SMARTBCS\1PH\" + foldername1))
                    {
                        Directory.CreateDirectory(@"C:\AEWBCS\SMARTBCS\1PH\" + foldername1);
                    }
                    string abz = (@"C:\AEWBCS\\SMARTBCS\\1PH\\DLMSRP\\" + allpath);
                    if (Directory.Exists(@"C:\AEWBCS\SMARTBCS\1PH\DLMSRP\"))
                    {

                        Directory.CreateDirectory(@"C:\AEWBCS\SMARTBCS\1PH\DLMSRP\" + allpath);

                        path = @"C:\AEWBCS\SMARTBCS\1PH\DLMSRP\" + allpath;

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
                    else if (chechmtrtype.Contains("1P-2W") || chechmtrtype.Contains("1-Ph, 2-Wire, Static Watt-Hour Smart Meter") || chechmtrtype.Contains("1-Ph"))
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
                        RecoverProgressBar.Visible = false;
                        if (progressBar1.Value >= 90)
                        {
                            progressBar1.Value = 10;
                        }
                        progressBar1.Value = progressBar1.Value + 10;

                        if (Node[i].ToString() == "Name Plate Details")
                        {
                            query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                            //con.Open();
                            cmd = new OleDbCommand(query, con);
                            checkindbill1 = (cmd.ExecuteScalar().ToString());

                            query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                            cmd1 = new OleDbCommand(query1, con);
                            chechmtrtype = (cmd1.ExecuteScalar().ToString());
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

                                    if (Login_Page.boardname.ToUpper() == "BSES")
                                    {
                                        BSESnameplateNew cryRpt = new BSESnameplateNew();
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
                        else if (Node[i].ToString() == "Configuration")
                        {
                            DataSet ds = new DataSet();
                            // Remove the commented code block entirely since it's not being used
                            string sql2 = "SELECT * FROM GeneralTbl WHERE RTC = @RTC AND MeterSerialNo = @MeterSerialNumber";

                            using (var da = new OleDbDataAdapter(sql2, con))
                            {
                                da.SelectCommand.Parameters.AddWithValue("@RTC", gg);
                                da.SelectCommand.Parameters.AddWithValue("@MeterSerialNumber", mtr);

                                var configDs = new DataSet(); // Local dataset for configuration
                                da.Fill(configDs, "Configuration");

                                if (configDs.Tables["Configuration"].Rows.Count > 0)
                                {
                                    using (var cryRpt = new Configuration())
                                    {
                                        cryRpt.SetDataSource(configDs);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();

                                        CrDiskFileDestinationOptions.DiskFileName = Path.Combine(TempFolder, "Configuration.pdf");
                                        CrExportOptions = cryRpt.ExportOptions;
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;

                                        cryRpt.Export();
                                    }
                                }
                                else
                                {
                                    // Handle no data scenario
                                    MessageBox.Show("No configuration data found for the specified Meter..");
                                }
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
                        else if (Node[i].ToString() == "Day Load Profile")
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
                                    if (ds.Tables["Billing1"].Rows.Count >= 1)

                                        if (REPORT_VIEW.sort == "FIFO")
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
                                        else
                                        {
                                            //singlephaseCopy_of_Dayload cryRpt = new singlephaseCopy_of_Dayload();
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

                                //if (rep.ToString() == "Daily Load Profile(Consumption)")
                                //{
                                //    DataSet ds = new DataSet();

                                //    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                //    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                //    da1.Fill(ds, "GeneralTbl1");
                                //    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                //    {
                                //        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                //        // c.Open();
                                //        cmd1 = new OleDbCommand(Test, con);
                                //        dr1 = cmd1.ExecuteReader();
                                //    }
                                //    string sql1 = "SELECT * FROM Day_Load_Profile_up  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] DESC";
                                //    da = new OleDbDataAdapter(sql1, con);
                                //    da.Fill(ds, "Billing1");
                                //    if (ds.Tables["Billing1"].Rows.Count >= 1 && mtrtype == "3phase")
                                //    {
                                //        // Dayload objRpt = new Dayload();
                                //        phaseDayload cryRpt = new phaseDayload();
                                //        cryRpt.SetDataSource(ds);
                                //        cryRpt.SetDatabaseLogon(login, passWd);
                                //        crystalReportViewer1.ReportSource = cryRpt;
                                //        crystalReportViewer1.Refresh();

                                //        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Profile(Consumption).pdf";
                                //        CrExportOptions = cryRpt.ExportOptions;
                                //        {
                                //            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //        }
                                //        cryRpt.Export();
                                //        cryRpt.Close();
                                //    }
                                //    else if (ds.Tables["Billing1"].Rows.Count >= 1 && (mtrtype == "1phase" || mtrtype == "1-Ph,2-Wire"))
                                //    {

                                //        SinglephaseDayload cryRpt = new SinglephaseDayload();
                                //        cryRpt.SetDataSource(ds);
                                //        cryRpt.SetDatabaseLogon(login, passWd);
                                //        crystalReportViewer1.ReportSource = cryRpt;
                                //        crystalReportViewer1.Refresh();

                                //        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Profile(Consumption).pdf";
                                //        CrExportOptions = cryRpt.ExportOptions;
                                //        {
                                //            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //        }
                                //        cryRpt.Export();
                                //        cryRpt.Close();

                                //    }
                                //}
                                //if (rep.ToString() == "Daily Load Derived Report")
                                //{
                                //    DataSet ds = new DataSet();

                                //    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                //    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                //    da1.Fill(ds, "GeneralTbl1");
                                //    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                //    {
                                //        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                //        // c.Open();
                                //        cmd1 = new OleDbCommand(Test, con);
                                //        dr1 = cmd1.ExecuteReader();
                                //    }
                                //    string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + " ORDER BY [Timesec] DESC";
                                //    da = new OleDbDataAdapter(sql1, con);
                                //    da.Fill(ds, "Billing1");
                                //    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                //    {
                                //        // Dayload objRpt = new Dayload();
                                //        phaseDayloadDrived cryRpt = new phaseDayloadDrived();
                                //        cryRpt.SetDataSource(ds);
                                //        cryRpt.SetDatabaseLogon(login, passWd);
                                //        crystalReportViewer1.ReportSource = cryRpt;
                                //        crystalReportViewer1.Refresh();

                                //        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Derived Report.pdf";
                                //        CrExportOptions = cryRpt.ExportOptions;
                                //        {
                                //            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //        }
                                //        cryRpt.Export();
                                //        cryRpt.Close();
                                //    }
                                //    else
                                //    {

                                //        phaseDayloadDrived cryRpt = new phaseDayloadDrived();

                                //        cryRpt.SetDataSource(ds);
                                //        cryRpt.SetDatabaseLogon(login, passWd);
                                //        crystalReportViewer1.ReportSource = cryRpt;
                                //        crystalReportViewer1.Refresh();

                                //        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Derived Report.pdf";
                                //        CrExportOptions = cryRpt.ExportOptions;
                                //        {
                                //            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //        }
                                //        cryRpt.Export();
                                //        cryRpt.Close();
                                //    }
                                //}
                            }
                        }
                        else if (Node[i].ToString() == "Load Profile")
                        {

                            string[] vl = new string[5] { "Load Surevy Derived Report", "Block Load Profile", "MAX/MIN Load Surevy Report", "Load Surevy Energy Report", "Load Surevy VI Report" };
                            foreach (string rep in vl)
                            {

                                string a = "";

                                //if (rep.ToString() == "Load Surevy Derived Report")
                                //{

                                //    DataSet ds = new DataSet();

                                //    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                //    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                //    da1.Fill(ds, "GeneralTbl1");
                                //    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                //    {
                                //        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                //        cmd1 = new OleDbCommand(Test, con);
                                //        dr1 = cmd1.ExecuteReader();
                                //    }
                                //    string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                                //    da = new OleDbDataAdapter(sql1, con);
                                //    da.Fill(ds, "Billing1");
                                //    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                //    {
                                //        if (mtrtype == "3phase")
                                //        {

                                //            Copy_of_phaseLoadSurvey cryRpt = new Copy_of_phaseLoadSurvey();
                                //            cryRpt.SetDataSource(ds);
                                //            cryRpt.SetDatabaseLogon(login, passWd);
                                //            crystalReportViewer1.ReportSource = cryRpt;
                                //            crystalReportViewer1.Refresh();
                                //            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy Derived Profile.pdf";
                                //            CrExportOptions = cryRpt.ExportOptions;
                                //            {
                                //                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //            }
                                //            cryRpt.Export();
                                //            cryRpt.Close();
                                //        }
                                //        else
                                //        {
                                //            Copy_of_phaseLoadSurvey cryRpt = new Copy_of_phaseLoadSurvey();
                                //            cryRpt.SetDataSource(ds);
                                //            cryRpt.SetDatabaseLogon(login, passWd);
                                //            crystalReportViewer1.ReportSource = cryRpt;
                                //            crystalReportViewer1.Refresh();
                                //            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy Derived Profile.pdf";
                                //            CrExportOptions = cryRpt.ExportOptions;
                                //            {
                                //                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //            }
                                //            cryRpt.Export();
                                //            cryRpt.Close();
                                //        }
                                //    }
                                //    else
                                //    {

                                //        con.Close();
                                //    }
                                //}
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

                                        if (REPORT_VIEW.sort == "FIFO")
                                        {

                                            if (Login_Page.boardname.ToUpper() == "BSES")
                                            {
                                                BSES_LoadSurvey cryRpt = new BSES_LoadSurvey();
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
                                        else
                                        {
                                            if (Login_Page.boardname.ToUpper() == "BSES")
                                            {
                                                BSES_LoadSurvey cryRpt = new BSES_LoadSurvey();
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
                                                //AscLoadSurvey cryRpt = new AscLoadSurvey();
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
                                //if (rep.ToString() == "Load Surevy VI Report")
                                //{
                                //    DataSet ds = new DataSet();

                                //    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                //    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                //    da1.Fill(ds, "GeneralTbl1");
                                //    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                //    {
                                //        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                //        cmd1 = new OleDbCommand(Test, con);
                                //        dr1 = cmd1.ExecuteReader();
                                //    }
                                //    string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                                //    da = new OleDbDataAdapter(sql1, con);
                                //    da.Fill(ds, "Billing1");
                                //    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                //    {
                                //        if (mtrtype == "3phase")
                                //        {

                                //            VI_phaseLoadSurvey cryRpt = new VI_phaseLoadSurvey();
                                //            cryRpt.SetDataSource(ds);
                                //            cryRpt.SetDatabaseLogon(login, passWd);
                                //            crystalReportViewer1.ReportSource = cryRpt;
                                //            crystalReportViewer1.Refresh();
                                //            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy VI Report.pdf";
                                //            CrExportOptions = cryRpt.ExportOptions;
                                //            {
                                //                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //            }
                                //            cryRpt.Export();
                                //            cryRpt.Close();
                                //        }
                                //        else
                                //        {
                                //            Copy_of_VI_phaseLoadSurvey cryRpt = new Copy_of_VI_phaseLoadSurvey();
                                //            cryRpt.SetDataSource(ds);
                                //            cryRpt.SetDatabaseLogon(login, passWd);
                                //            crystalReportViewer1.ReportSource = cryRpt;
                                //            crystalReportViewer1.Refresh();
                                //            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy VI Report.pdf";
                                //            CrExportOptions = cryRpt.ExportOptions;
                                //            {
                                //                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //            }
                                //            cryRpt.Export();
                                //            cryRpt.Close();
                                //        }
                                //    }
                                //    else
                                //    {

                                //        con.Close();
                                //    }
                                //}
                                //if (rep.ToString() == "Load Surevy Energy Report")
                                //{
                                //    DataSet ds = new DataSet();

                                //    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                //    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                //    da1.Fill(ds, "GeneralTbl1");
                                //    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                //    {
                                //        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                //        cmd1 = new OleDbCommand(Test, con);
                                //        dr1 = cmd1.ExecuteReader();
                                //    }
                                //    string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                                //    da = new OleDbDataAdapter(sql1, con);
                                //    da.Fill(ds, "Billing1");
                                //    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                //    {
                                //        if (mtrtype == "3phase")
                                //        {

                                //            kwhphaseLoadSurvey cryRpt = new kwhphaseLoadSurvey();
                                //            cryRpt.SetDataSource(ds);
                                //            cryRpt.SetDatabaseLogon(login, passWd);
                                //            crystalReportViewer1.ReportSource = cryRpt;
                                //            crystalReportViewer1.Refresh();
                                //            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy Energy Report.pdf";
                                //            CrExportOptions = cryRpt.ExportOptions;
                                //            {
                                //                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //            }
                                //            cryRpt.Export();
                                //            cryRpt.Close();
                                //        }
                                //        else if ((mtrtype == "1phase" || mtrtype == "1-Ph,2-Wire"))
                                //        {
                                //            singlekwhphaseLoadSurvey cryRpt = new singlekwhphaseLoadSurvey();
                                //            cryRpt.SetDataSource(ds);
                                //            cryRpt.SetDatabaseLogon(login, passWd);
                                //            crystalReportViewer1.ReportSource = cryRpt;
                                //            crystalReportViewer1.Refresh();
                                //            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Load Surevy Energy Report.pdf";
                                //            CrExportOptions = cryRpt.ExportOptions;
                                //            {
                                //                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //            }
                                //            cryRpt.Export();
                                //            cryRpt.Close();
                                //        }
                                //    }
                                //    else
                                //    {

                                //        con.Close();
                                //    }
                                //}
                                //if (rep.ToString() == "MAX/MIN Load Surevy Report")
                                //{
                                //    DataSet ds = new DataSet();

                                //    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                //    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                //    da1.Fill(ds, "GeneralTbl1");
                                //    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                //    {
                                //        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                                //        cmd1 = new OleDbCommand(Test, con);
                                //        dr1 = cmd1.ExecuteReader();
                                //    }
                                //    string sql1 = "SELECT * FROM LoadSuervayMAXMIN WHERE [Index] = " + checkindbill1 + " ORDER BY [DATEONLY] DESC";
                                //    da = new OleDbDataAdapter(sql1, con);
                                //    da.Fill(ds, "Billing1");
                                //    if (ds.Tables["Billing1"].Rows.Count >= 1)
                                //    {
                                //        if (mtrtype == "3phase")
                                //        {

                                //            maxldreport cryRpt = new maxldreport();
                                //            cryRpt.SetDataSource(ds);
                                //            cryRpt.SetDatabaseLogon(login, passWd);
                                //            crystalReportViewer1.ReportSource = cryRpt;
                                //            crystalReportViewer1.Refresh();
                                //            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\MAX/MIN Load Surevy Report.pdf";
                                //            CrExportOptions = cryRpt.ExportOptions;
                                //            {
                                //                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //            }
                                //            cryRpt.Export();
                                //            cryRpt.Close();
                                //        }
                                //        else
                                //        {
                                //            LoadSurvey cryRpt = new LoadSurvey();
                                //            cryRpt.SetDataSource(ds);
                                //            cryRpt.SetDatabaseLogon(login, passWd);
                                //            crystalReportViewer1.ReportSource = cryRpt;
                                //            crystalReportViewer1.Refresh();
                                //            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\MAX/MIN Load Surevy Report.pdf";
                                //            CrExportOptions = cryRpt.ExportOptions;
                                //            {
                                //                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                //                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                //                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                //                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                //            }
                                //            cryRpt.Export();
                                //            cryRpt.Close();
                                //        }
                                //    }
                                //    else
                                //    {
                                //        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                                //        con.Close();
                                //    }
                                //}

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
                                if (REPORT_VIEW.sort == "FIFO")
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
                                    Power_Failwithoutduration cryRpt = new Power_Failwithoutduration();
                                    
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
                        else if (Node[i].ToString() == "Non-Roll Over Event Profile")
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

                                if (REPORT_VIEW.sort == "FIFO")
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
                                    Single_Phase_NONROLLOVER_TAMPER_Profile cryRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                                   // DescSingle_Phase_NONROLLOVER_TAMPER_Profile cryRpt = new DescSingle_Phase_NONROLLOVER_TAMPER_Profile();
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

                                if (Login_Page.boardname.ToUpper() == "VIZAG" || MDIParent1.lls == "ALLPWR25")
                                {
                                    if (REPORT_VIEW.sort == "FIFO")
                                    {
                                        singlephaseCurrent_Phase_TampVizac cryRpt = new singlephaseCurrent_Phase_TampVizac();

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
                                        singlephaseCurrent_Phase_TampwithdurationVizac cryRpt = new singlephaseCurrent_Phase_TampwithdurationVizac();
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
                                else if (Login_Page.boardname.ToUpper() == "BSES")
                                {
                                    if (REPORT_VIEW.sort == "FIFO")
                                    {
                                        BSES_Current_Tamp cryRpt = new BSES_Current_Tamp();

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
                                        BSES_Current_Tampwithduration cryRpt = new BSES_Current_Tampwithduration();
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
                                    if (Login_Page.boardname.ToUpper() == "VIZAG" || MDIParent1.lls == "ALLPWR25")
                                    {
                                        if (REPORT_VIEW.sort == "FIFO")
                                        {
                                            TampVizac cryRpt = new TampVizac();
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
                                            TampdurationVizac cryRpt = new TampdurationVizac();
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
                                    else if (Login_Page.boardname.ToUpper() == "BSES")
                                    {
                                        if (REPORT_VIEW.sort == "FIFO")
                                        {
                                            BSES_OtherTamp cryRpt = new BSES_OtherTamp();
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
                                            BSES_OtherTampduration cryRpt = new BSES_OtherTampduration();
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
                                    if (Login_Page.boardname.ToUpper() == "VIZAG" || MDIParent1.lls == "ALLPWR25")
                                    {
                                        if (REPORT_VIEW.sort == "FIFO")
                                        {
                                            Single_Voltage_Phase_TampVizac cryRpt = new Single_Voltage_Phase_TampVizac();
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
                                            Single_Voltage_Phase_TampwithdurationVizac cryRpt = new Single_Voltage_Phase_TampwithdurationVizac();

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
                                    else if (Login_Page.boardname.ToUpper() == "BSES")
                                    {
                                        if (REPORT_VIEW.sort == "FIFO")
                                        {
                                            BSES_Voltage_Tamp cryRpt = new BSES_Voltage_Tamp();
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
                                            BSES_Voltage_Tampwithduration cryRpt = new BSES_Voltage_Tampwithduration();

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
                        else if (Node[i].ToString() == "Billing Profile Export")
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


                            string sql1 = "SELECT * FROM Billing_Profile2_Export WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");

                            string mtamper = "";
                            string kwhexport = "";
                            string kvahexport = "";
                            try
                            {


                                crystalReportViewer1.Refresh();

                                Billing_Export cryRpt = new Billing_Export();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing_Export Report.pdf";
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
                            catch (Exception o)
                            {
                                crystalReportViewer1.Refresh();
                                Billing_Export cryRpt = new Billing_Export();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing_Export Report.pdf";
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
                                if (Login_Page.boardname.ToUpper() == "BSES")
                                {
                                    BSES_Status cryRpt = new BSES_Status();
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
                        else if (Node[i].ToString() == "Active Week")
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
                            string sql1 = "SELECT * FROM Active_Week_Up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "todtimming");
                            if (ds.Tables["todtimming"].Rows.Count >= 1)
                            {

                                ActiveTODWeek cryRpt = new ActiveTODWeek();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\ActiveTODWeek Report.pdf";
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
                        else if (Node[i].ToString() == "Active Season")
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
                            string sql1 = "SELECT * FROM Active_Season_Up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "todtimming");
                            if (ds.Tables["todtimming"].Rows.Count >= 1)
                            {

                                ActiveTODSeason cryRpt = new ActiveTODSeason();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\ActiveTODSeason Report.pdf";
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
                        else if (Node[i].ToString() == "Passive Week")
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
                            string sql1 = "SELECT * FROM passive_Week_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "todtimming");
                            if (ds.Tables["todtimming"].Rows.Count >= 1)
                            {

                                PassiveTODWeek cryRpt = new PassiveTODWeek();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\PassiveTODWeek Report.pdf";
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
                        else if (Node[i].ToString() == "Passive Season")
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
                            string sql1 = "SELECT * FROM passive_Season_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "todtimming");
                            if (ds.Tables["todtimming"].Rows.Count >= 1)
                            {
                                PassiveTODSeason cryRpt = new PassiveTODSeason();
                                cryRpt.SetDataSource(ds);
                                cryRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = cryRpt;
                                crystalReportViewer1.Refresh();
                                CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Passive Season Report.pdf";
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

                    progressBar1.Value = 100;


                    MessageBox.Show("PDF generated and saved successfully.\r\n\r\nFile Location:\r\n" + path, "PDF Generation Successful", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    con.Close();
                }
                else
                {
                    progressBar1.Value = 100;
                    MessageBox.Show("First select the Meter from MeterList.");
                }

            }
            catch (Exception ex)
            {
                progressBar1.Value = 100;
                MessageBox.Show(ex.ToString());
            }
            con.Close();
        }

        private void easreAllDataToolStripMenuItem_Click(object sender, EventArgs e)
        {
            RecoverProgressBar.Visible = false;
            // Hardened: previously any failing DELETE (table locked by the open report/viewer, missing table, etc.)
            // or a null/disposed control after clearing threw an unhandled exception at random.
            try
            {
                DialogResult dialogresult = MessageBox.Show("Do you want to continue to Erase All Data", "Attention !!!", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation);
                if (dialogresult == DialogResult.Yes)
                {
                    // Release whatever the report viewer / Crystal report still holds on the .mdb (the usual cause of lock errors).
                    try { crystalReportViewer1.ReportSource = null; } catch { }
                    try { if (con != null) con.Close(); } catch { }
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    OleDbConnection.ReleaseObjectPool();

                    string[] tablesToErase = new string[] {
                        "NamePlate_Details","CMRIID","Instantaneousprofile","Instantaneousprofile1","loadsurveygraph","LoadSuervay","LoadSuervay_Up",
                        "TransStatus","GeneralTbl","Power_Tmp_Log","Power_Tmp_Log_Timespan","Temper_statusSort","Voltage_Temper_statusSort",
                        "Voltage_Temper_statusSort_Timespan","Current_Temper_statusSort","Current_Temper_statusSort_Timespan",
                        "Up_Voltage_Temper_statusSort","Up_Current_Temper_statusSort","Event_tamper","Billing_Profile","Billing_Profile_Export",
                        "Day_Load_Profile","TODzones","TODzones_Up","Active_calender","passive_calender","Active_Season","passive_Season",
                        "Active_Week","passive_Week","Active_TODzones","passive_TODzones","Programable_parameter","transction_tamper",
                        "nBilling_Profile","NonRollOver_tamp","LoadSuervayMAXMIN","BiMode1Auto","BiMode2push","UniMode1Auto","UniMode2push" };
                    List<string> failed = new List<string>();
                    using (OleDbConnection ec = new OleDbConnection(ConnectionString))
                    {
                        ec.Open();
                        foreach (string tbl in tablesToErase)
                        {
                            bool done = false; string lastErr = "";
                            for (int attemptNo = 0; attemptNo < 3 && !done; attemptNo++)
                            {
                                try
                                {
                                    using (OleDbCommand dc = new OleDbCommand("DELETE * FROM [" + tbl + "]", ec)) { dc.ExecuteNonQuery(); }
                                    done = true;
                                }
                                catch (Exception ex) { lastErr = ex.Message; System.Threading.Thread.Sleep(300); }
                            }
                            if (!done) failed.Add(tbl + " : " + lastErr);
                        }
                    }
                    try { listView1.Clear(); listView1.Visible = false; } catch { }
                    if (failed.Count == 0)
                    {
                        MessageBox.Show("Erasing Data Successfully...");
                    }
                    else
                    {
                        try { File.AppendAllText(@"C:\AEWBCS\SMARTBCS\1PH\ERROR_LOG\report_sql_error.txt", DateTime.Now + " ERASE ALL failed tables:\r\n" + string.Join("\r\n", failed) + "\r\n"); } catch { }
                        MessageBox.Show("Some data could not be erased (file locked / table error):\r\n\r\n" + string.Join("\r\n", failed.ToArray()) + "\r\n\r\nClose other report windows and try again.", "Erase All Data", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }


                    // Rebuild the meter list from whatever is left in the DB.
                    DataTable dt = new DataTable();
                    using (OleDbConnection rc = new OleDbConnection(ConnectionString))
                    {
                        OleDbDataAdapter rda = new OleDbDataAdapter("Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]", rc);
                        rda.Fill(dt);
                    }
                    if (treeView1.Nodes.Count > 0) treeView1.Nodes[0].Nodes.Clear();
                    if (treeView2.Nodes.Count > 0) treeView2.Nodes[0].Nodes.Clear();
                    if (treeView3.Nodes.Count > 0) treeView3.Nodes[0].Nodes.Clear();
                    for (int y = 0; y < dt.Rows.Count; y++)
                    {
                        string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();
                        if (treeView1.Nodes.Count > 0) treeView1.Nodes[0].Nodes.Add(mtrno);
                    }
                }
            }
            catch (Exception ex)
            {
                try { File.AppendAllText(@"C:\AEWBCS\SMARTBCS\1PH\ERROR_LOG\report_sql_error.txt", DateTime.Now + " ERASE ALL error: " + ex + "\r\n"); } catch { }
                MessageBox.Show("Erase All Data failed: " + ex.Message, "Erase All Data", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                try { con = new OleDbConnection(ConnectionString); } catch { }
            }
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

        private void treeView2_DoubleClick(object sender, EventArgs e)
        {
            progressBar1.Visible = false;
            RecoverProgressBar.Visible = false;
            if (con != null)
            {
                try
                {
                    if (con.State != ConnectionState.Closed)
                        con.Close();
                }
                catch
                {
                }
            }

            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";
            string reportprivew = "show";
            string[] reports = new string[0];
            OleDbDataReader dr1;
            try
            {
                if (treeView2.SelectedNode.Text != "" && treeView1.SelectedNode.Text != null)
                {
                    if (treeView2.SelectedNode.Text == "Name Plate Details")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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

                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");
                        //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "Cmri");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{


                        //    if (ds.Tables["Cmri"].Rows.Count >= 1 && ds.Tables["Cmri"].Rows[0][0].ToString() == "DIRECT-METER")
                        //    {

                        //        DirectNamePlatedetails objRpt = new DirectNamePlatedetails();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;
                        //        int wt = crystalReportViewer1.ToolPanelWidth;
                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else
                        //    {


                        //        NamePlatedetails objRpt = new NamePlatedetails();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;
                        //        int wt = crystalReportViewer1.ToolPanelWidth;
                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }

                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Configuration")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Daily Load Profile(Consumption)")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Daily Load Derived Report")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Instantaneous Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();
                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{
                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);
                        //}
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


                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());
                        ////  string checkindbill1 = "1";
                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                        ////   con.Open();
                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");
                        //string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}
                        //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //string kwhexport = ds.Tables["Billing1"].Rows[0][61].ToString();
                        //string kvahexport = ds.Tables["Billing1"].Rows[0][62].ToString();
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{
                        //    if (mtrtype == "3phase")
                        //    {
                        //        phaseINST objRpt = new phaseINST();

                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else if (kwhexport == "" && kvahexport == "")
                        //    {
                        //        INST objRpt = new INST();

                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else if (kwhexport != "" && kvahexport != "")
                        //    {
                        //        INST_SM objRpt = new INST_SM();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Daily Load Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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

                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());
                        ////  string checkindbill1 = "1";
                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                        ////   con.Open();
                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");
                        ////string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        ////da = new OleDbDataAdapter(sql1, con);
                        ////da.Fill(ds, "Billing1");
                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}
                        //string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{
                        //    Dayload objRpt = new Dayload();

                        //    objRpt.SetDataSource(ds);
                        //    objRpt.SetDatabaseLogon(login, passWd);
                        //    crystalReportViewer1.ReportSource = objRpt;
                        //    //crystalReportViewer1.Zoom(75);
                        //    crystalReportViewer1.Refresh();
                        //    con.Close();
                        //}
                        //else
                        //{
                        //    //Dayload objRpt = new Dayload();
                        //    Copy_of_Dayload objRpt = new Copy_of_Dayload();

                        //    objRpt.SetDataSource(ds);
                        //    objRpt.SetDatabaseLogon(login, passWd);
                        //    crystalReportViewer1.ReportSource = objRpt;
                        //    //crystalReportViewer1.Zoom(75);
                        //    crystalReportViewer1.Refresh();
                        //    con.Close();

                        //    //MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    //con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Block Load Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //string typereport = "";

                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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

                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");

                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}
                        //string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + " ";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{
                        //    if (mtrtype == "3phase")
                        //    {
                        //        phaseLoadSurvey objRpt = new phaseLoadSurvey();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else
                        //    {
                        //        LoadSurvey objRpt = new LoadSurvey();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "MAX/MIN Load Surevy Report")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Tamper_Summary")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Load Surevy Energy Report")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Load Surevy VI Report")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Load Surevy Derived Report")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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

                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");

                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}
                        //string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{
                        //    if (mtrtype == "3phase")
                        //    {

                        //        Copy_of_phaseLoadSurvey objRpt = new Copy_of_phaseLoadSurvey();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else
                        //    {
                        //        LoadSurvey objRpt = new LoadSurvey();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Power Failure")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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

                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");

                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}
                        //string sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{

                        //    Power_Fail objRpt = new Power_Fail();
                        //    objRpt.SetDataSource(ds);
                        //    objRpt.SetDatabaseLogon(login, passWd);
                        //    crystalReportViewer1.ReportSource = objRpt;

                        //    crystalReportViewer1.Refresh();
                        //    con.Close();
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Non-Roll Over Event Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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




                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");

                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}

                        //string sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{

                        //    if (mtrtype == "3phase")
                        //    {

                        //        NONROLLOVER_TAMPER_Profile objRpt = new NONROLLOVER_TAMPER_Profile();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else
                        //    {

                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Control Event Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Current Event Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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




                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");

                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}

                        //string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{

                        //    if (mtrtype == "3phase")
                        //    {

                        //        Current_Phase_Tamp objRpt = new Current_Phase_Tamp();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else
                        //    {
                        //        string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //        da = new OleDbDataAdapter(sql15, con);
                        //        da.Fill(ds, "Billing15");

                        //        Tamp objRpt = new Tamp();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }

                    else if (treeView2.SelectedNode.Text == "MD Billing Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }

                    else if (treeView2.SelectedNode.Text == "Other Event Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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




                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");

                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}

                        //string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{

                        //    if (mtrtype == "3phase")
                        //    {

                        //        Phase_Tamp objRpt = new Phase_Tamp();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else
                        //    {
                        //        string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //        da = new OleDbDataAdapter(sql15, con);
                        //        da.Fill(ds, "Billing15");

                        //        Tamp objRpt = new Tamp();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Voltage Event Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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




                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");

                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}

                        //string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{

                        //    if (mtrtype == "3phase")
                        //    {

                        //        Voltage_Phase_Tamp objRpt = new Voltage_Phase_Tamp();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //    else
                        //    {
                        //        string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                        //        da = new OleDbDataAdapter(sql15, con);
                        //        da.Fill(ds, "Billing15");

                        //        Tamp objRpt = new Tamp();
                        //        objRpt.SetDataSource(ds);
                        //        objRpt.SetDatabaseLogon(login, passWd);
                        //        crystalReportViewer1.ReportSource = objRpt;

                        //        crystalReportViewer1.Refresh();
                        //        con.Close();
                        //    }
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }  ///"POH Profile"
                    else if (treeView2.SelectedNode.Text == "POH Profile")
                    {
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

                        string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        cmd1 = new OleDbCommand(query1, con);
                        string metr = (cmd1.ExecuteScalar().ToString());
                        query1 = "Select [MeterDetail] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        cmd1 = new OleDbCommand(query1, con);
                        string makemetr = (cmd1.ExecuteScalar().ToString());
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
                        string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            // Allied
                            if (mtrtype == "3phase" && makemetr.Contains("Allied"))
                            {
                                Transaction1 objRpt = new Transaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                //crystalReportViewer1.Zoom(75);
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (mtrtype == "3phase" && makemetr.Contains("GENUS"))
                            {
                                GenusTransaction1 objRpt = new GenusTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                //crystalReportViewer1.Zoom(75);
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (mtrtype == "3phase" && makemetr.Contains("HPL"))
                            {
                                HPLTransaction1 objRpt = new HPLTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                //crystalReportViewer1.Zoom(75);
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (mtrtype == "3phase" && makemetr.Contains("LARSEN AND TOUBRO LIMITED"))
                            {
                                LNTTransaction1 objRpt = new LNTTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                //crystalReportViewer1.Zoom(75);
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (mtrtype == "3phase" && makemetr.Contains("AVON"))
                            {
                                AvonTransaction1 objRpt = new AvonTransaction1();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                //crystalReportViewer1.Zoom(75);
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else
                            {
                                // LoadSurvey objRpt = new LoadSurvey();
                                otherTransaction1 objRpt = new otherTransaction1();
                                //Billing objRpt = new Billing();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                // crystalReportViewer1.Zoom(75);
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
                    else if (treeView2.SelectedNode.Text == "Billing Profile Export")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Billing Profile")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        // DataSet ds = new DataSet();

                        // string g = treeView1.SelectedNode.Text.ToString();
                        // if (g.Length < 7)
                        // {


                        //     mtr = g.Substring(0, 6);
                        //     gg = g.Substring(7, 14);

                        // }
                        // else
                        // {
                        //     string[] hh = new string[0];
                        //     string[] ar = new string[1] { " " };

                        //     hh = g.Split(' ', '\r');

                        //     mtr = hh[0];

                        //     if (hh[2] == "")
                        //     {
                        //         gg = hh[1] + "  " + hh[3];
                        //     }
                        //     else
                        //     {
                        //         gg = hh[1] + " " + hh[2];
                        //     }
                        // }

                        // string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        // con.Open();
                        // OleDbCommand cmd = new OleDbCommand(query, con);
                        // string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        // string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        // OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        // string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        // if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        // {
                        //     mtrtype = "3phase";
                        // }
                        // else if (chechmtrtype.Contains("1P-2W"))
                        // {
                        //     mtrtype = "1phase";
                        // }
                        // else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        // {
                        //     mtrtype = "3phase";
                        // }
                        // string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        // OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        // da.Fill(ds, "GeneralTbl");
                        //sql = "SELECT * FROM TransStatus WHERE [Index] = " + checkindbill1 + "";
                        // da = new OleDbDataAdapter(sql, con);
                        // da.Fill(ds, "GeneralTbl2");

                        // string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                        // OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        // da1.Fill(ds, "GeneralTbl1");
                        // if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        // {
                        //     string Test = "INSERT INTO consumer_report " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //     // c.Open();
                        //     cmd1 = new OleDbCommand(Test, con);
                        //     dr1 = cmd1.ExecuteReader();
                        // }


                        // string sql1 = "SELECT * FROM Billing_Profile2 WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                        // da = new OleDbDataAdapter(sql1, con);
                        // da.Fill(ds, "Billing1");

                        // string mtamper = "";
                        // string kwhexport = "";
                        // string kvahexport = "";
                        // try
                        // {
                        //     string qu = "Select [PFY] from GeneralTbl where [Index] = " + checkindbill1 + "";
                        //     //   con.Open();
                        //     OleDbCommand cm = new OleDbCommand(qu, con);
                        //     string billprofile = (cm.ExecuteScalar().ToString());
                        //     Int32 bil = Convert.ToInt32(billprofile);
                        //     if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //     {
                        //         if (mtrtype == "3phase")
                        //         {
                        //             if (bil > 8)
                        //             {
                        //                 crystalReportViewer1.Refresh();

                        //                 CrystalReport2 objRpt = new CrystalReport2();
                        //                 objRpt.SetDataSource(ds);
                        //                 objRpt.SetDatabaseLogon(login, passWd);
                        //                 crystalReportViewer1.ReportSource = objRpt;
                        //                 //crystalReportViewer1.Zoom(75);
                        //                 crystalReportViewer1.Refresh();
                        //                 con.Close();
                        //             }
                        //             else
                        //             {
                        //                 crystalReportViewer1.Refresh();

                        //                 Copy_of_CrystalReport2 objRpt = new Copy_of_CrystalReport2();
                        //                 objRpt.SetDataSource(ds);
                        //                 objRpt.SetDatabaseLogon(login, passWd);
                        //                 crystalReportViewer1.ReportSource = objRpt;
                        //                 //crystalReportViewer1.Zoom(75);
                        //                 crystalReportViewer1.Refresh();
                        //                 con.Close();
                        //             }
                        //         }
                        //         if (mtrtype == "1phase" && mtamper == "" && kwhexport == "" && kvahexport == "")
                        //         {

                        //             Billing objRpt = new Billing();
                        //             objRpt.SetDataSource(ds);
                        //             objRpt.SetDatabaseLogon(login, passWd);
                        //             crystalReportViewer1.ReportSource = objRpt;
                        //             crystalReportViewer1.Refresh();
                        //             con.Close();
                        //         }
                        //         else if (mtrtype == "1phase" && mtamper == "" && kwhexport != "" && kvahexport != "")
                        //         {
                        //             //   LoadSurvey objRpt = new LoadSurvey();
                        //             Billing_SM objRpt = new Billing_SM();
                        //             objRpt.SetDataSource(ds);
                        //             objRpt.SetDatabaseLogon(login, passWd);
                        //             crystalReportViewer1.ReportSource = objRpt;
                        //             crystalReportViewer1.Refresh();
                        //             con.Close();
                        //         }
                        //         else if (mtrtype == "1phase" && mtamper != "" && kwhexport != "" && kvahexport != "")
                        //         {
                        //             /////
                        //             Billingwithtampercnt objRpt = new Billingwithtampercnt();
                        //             objRpt.SetDataSource(ds);
                        //             objRpt.SetDatabaseLogon(login, passWd);
                        //             crystalReportViewer1.ReportSource = objRpt;
                        //             crystalReportViewer1.Refresh();
                        //             con.Close();
                        //         }
                        //         else if (mtrtype == "1phase" && mtamper != "" && kwhexport == "" && kvahexport == "")
                        //         {
                        //             Billingwithtampercnt objRpt = new Billingwithtampercnt();
                        //             objRpt.SetDataSource(ds);
                        //             objRpt.SetDatabaseLogon(login, passWd);
                        //             crystalReportViewer1.ReportSource = objRpt;
                        //             crystalReportViewer1.Refresh();
                        //             con.Close();
                        //         }
                        //     }
                        //     else
                        //     {
                        //         MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //         con.Close();
                        //     }
                        // }
                        // catch (Exception o)
                        // {
                        //     crystalReportViewer1.Refresh();
                        //     //  phaseBilling objRpt = new phaseBilling();
                        //     // newBilling objRpt = new newBilling();
                        //     CrystalReport2 objRpt = new CrystalReport2();
                        //     objRpt.SetDataSource(ds);
                        //     objRpt.SetDatabaseLogon(login, passWd);
                        //     crystalReportViewer1.ReportSource = objRpt;
                        //     //crystalReportViewer1.Zoom(75);
                        //     crystalReportViewer1.Refresh();
                        //     con.Close();
                        // }
                    }
                    else if (treeView2.SelectedNode.Text == "TOD")
                    {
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
                        //  string checkindbill1 = "1";
                        string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                        //   con.Open();
                        OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        string chechmtrtype = (cmd1.ExecuteScalar().ToString());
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
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");
                        //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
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
                        string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                        // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing");

                        string t1kwmd = ds.Tables["Billing"].Rows[0][31].ToString();
                        string t1kvamd = ds.Tables["Billing"].Rows[0][49].ToString();
                        string t1kvah = ds.Tables["Billing"].Rows[0][19].ToString();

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

                        if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "8" || noofzone == "7"))
                        {
                            //   LoadSurvey objRpt = new LoadSurvey();
                            if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                            {
                                TOD11 objRpt = new TOD11();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (t1kvamd == "" && t1kwmd == "")
                            {
                                TOD8zonewithoutMD objRpt = new TOD8zonewithoutMD();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();

                            }
                            else if (t1kvamd == "" && t1kvah == "")
                            {
                                TOD8zonewithoutkvah objRpt = new TOD8zonewithoutkvah();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                        }

                        else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "2" || noofzone == "1"))
                        {
                            if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                            {
                                TOD2zone objRpt = new TOD2zone();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }

                            else if (t1kvamd == "" && t1kwmd == "")
                            {
                                TOD2zonewithoutMD objRpt = new TOD2zonewithoutMD();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (t1kvamd == "" && t1kvah == "")
                            {
                                TOD2zonewithoutkvah objRpt = new TOD2zonewithoutkvah();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                        }

                        else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "4" || noofzone == "3"))
                        {
                            if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                            {
                                TOD4zone objRpt = new TOD4zone();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (t1kvamd == "" && t1kwmd == "")
                            {
                                TOD4zonewithoutMD objRpt = new TOD4zonewithoutMD();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (t1kvamd == "" && t1kvah == "")
                            {
                                TOD4zonewithoutkvah objRpt = new TOD4zonewithoutkvah();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                        }

                        else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "6" || noofzone == "5"))
                        {
                            if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                            {
                                TOD6zone objRpt = new TOD6zone();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (t1kvamd == "" && t1kwmd == "")
                            {
                                TOD6zonewithoutMD objRpt = new TOD6zonewithoutMD();
                                // todd objRpt = new todd();
                                objRpt.SetDataSource(ds);
                                objRpt.SetDatabaseLogon(login, passWd);
                                crystalReportViewer1.ReportSource = objRpt;
                                crystalReportViewer1.Refresh();
                                con.Close();
                            }
                            else if (t1kvamd == "" && t1kvah == "")
                            {
                                TOD6zonewithoutkvah objRpt = new TOD6zonewithoutkvah();
                                // todd objRpt = new todd();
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
                    else if (treeView2.SelectedNode.Text == "Programmable Parameter")
                    {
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
                        //  string checkindbill1 = "1";
                        string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                        //   con.Open();
                        OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        string chechmtrtype = (cmd1.ExecuteScalar().ToString());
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
                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                        OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        da1.Fill(ds, "GeneralTbl1");
                        if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        {
                            string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                            // c.Open();
                            cmd1 = new OleDbCommand(Test, con);
                            dr1 = cmd1.ExecuteReader();
                        }
                        string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        query1 = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";
                        //   con.Open();
                        cmd1 = new OleDbCommand(query1, con);
                        string pseq = (cmd1.ExecuteScalar().ToString());
                        if (ds.Tables["Billing1"].Rows.Count >= 1)
                        {
                            //   LoadSurvey objRpt = new LoadSurvey();
                            if (mtrtype == "3phase" && pseq != "")
                            {
                                //Programable_Parameter objRpt = new Programable_Parameter();
                                //objRpt.SetDataSource(ds);
                                //objRpt.SetDatabaseLogon(login, passWd);
                                //crystalReportViewer1.ReportSource = objRpt;
                                //crystalReportViewer1.Refresh();
                                //con.Close();
                            }
                            else
                            {
                                //Programable_Parameter_withoutPSeq objRpt = new Programable_Parameter_withoutPSeq();
                                //objRpt.SetDataSource(ds);
                                //objRpt.SetDatabaseLogon(login, passWd);
                                //crystalReportViewer1.ReportSource = objRpt;
                                //crystalReportViewer1.Refresh();
                                //con.Close();
                            }
                        }
                        else
                        {
                            MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                            con.Close();
                        }
                    }
                    else if (treeView2.SelectedNode.Text == "Self Diagnostic")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();


                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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

                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());
                        ////  string checkindbill1 = "1";
                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                        ////   con.Open();
                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");
                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}
                        //string sql1 = "SELECT * FROM TransStatus WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{
                        //    // LoadSurvey objRpt = new LoadSurvey();
                        //    Status1 objRpt = new Status1();
                        //    objRpt.SetDataSource(ds);
                        //    objRpt.SetDatabaseLogon(login, passWd);
                        //    crystalReportViewer1.ReportSource = objRpt;
                        //    crystalReportViewer1.Refresh();
                        //    con.Close();
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Transaction Event")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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

                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());
                        ////  string checkindbill1 = "1";
                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                        ////   con.Open();
                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");
                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        //    // c.Open();
                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}
                        //string sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{
                        //   transaction_event objRpt = new transaction_event();
                        //    objRpt.SetDataSource(ds);
                        //    objRpt.SetDatabaseLogon(login, passWd);
                        //    crystalReportViewer1.ReportSource = objRpt;
                        //    crystalReportViewer1.Refresh();
                        //    con.Close();
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Active TOD")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Passive TOD")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "TOD_Tarrif")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                        //DataSet ds = new DataSet();

                        //string g = treeView1.SelectedNode.Text.ToString();
                        //if (g.Length < 7)
                        //{


                        //    mtr = g.Substring(0, 6);
                        //    gg = g.Substring(7, 14);

                        //}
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

                        //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        //con.Open();
                        //OleDbCommand cmd = new OleDbCommand(query, con);
                        //string checkindbill1 = (cmd.ExecuteScalar().ToString());

                        //string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";

                        //OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        //string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                        //if (chechmtrtype.Contains("3P-4W Whole Current Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //else if (chechmtrtype.Contains("1P-2W"))
                        //{
                        //    mtrtype = "1phase";
                        //}
                        //else if (chechmtrtype.Contains("3P-4W LT CT Meter"))
                        //{
                        //    mtrtype = "3phase";
                        //}
                        //string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        //OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                        //da.Fill(ds, "GeneralTbl");
                        //string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                        //OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                        //da1.Fill(ds, "GeneralTbl1");
                        //if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                        //{
                        //    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";

                        //    cmd1 = new OleDbCommand(Test, con);
                        //    dr1 = cmd1.ExecuteReader();
                        //}
                        //string sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                        //da = new OleDbDataAdapter(sql1, con);
                        //da.Fill(ds, "Billing1");
                        //if (ds.Tables["Billing1"].Rows.Count >= 1)
                        //{
                        //    TOD_timming objRpt = new TOD_timming();

                        //    objRpt.SetDataSource(ds);
                        //    objRpt.SetDatabaseLogon(login, passWd);
                        //    crystalReportViewer1.ReportSource = objRpt;
                        //    crystalReportViewer1.Refresh();
                        //    con.Close();
                        //}
                        //else
                        //{
                        //    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        //    con.Close();
                        //}
                    }
                    else if (treeView2.SelectedNode.Text == "Active TOD")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Active Week")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Active Season")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Passive TOD")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Passive Week")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    else if (treeView2.SelectedNode.Text == "Passive Season")
                    {
                        //string mtrnoo = treeView1.SelectedNode.Text.ToString();
                        string reporttype = treeView2.SelectedNode.Text.ToString();

                        Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                        bb.Show();
                    }
                    con.Close();
                }
                con.Close();
            }
            catch (Exception o)
            {
                //  MessageBox.Show("Error");
            }
        }
        ColumnHeader header = new ColumnHeader();
        string startdt, finaldt;
        string[] mtraray = new string[0];
        private void button2_Click(object sender, EventArgs e)
        {
            treeView2.Nodes.Clear();
            treeView1.Nodes.Clear();
            lastMeterNode = null;
            EnsureReportTrees();
            listView1.Items.Clear();
            this.Text = "Report_View  " + Login_Page.bcsversion + "  _ " + Login_Page.boardname;
            comboBox1.SelectedIndex = 0;
            comboBox4.SelectedIndex = 1;
            pictureBox1.Visible = false;

            label3.Text = dlsm.Login_Page.bcsver + "  " + "Logged in @ AEW";
            label4.Text = DateTime.Now.ToString("dd-MM-yyyy(hh-mm)");
            this.Location = new Point(0, 0);
            this.Size = Screen.PrimaryScreen.WorkingArea.Size;

            try
            {
                con = JetAccess.EnsureOpen(ConnectionString, con);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not open the report database. Close other BCS windows and try again.\n\n" + ex.Message, "Report View", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string board = dlsm.MDIParent1.boardd;
            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl  WHERE [RSDevice] = '" + board + "' order by [Index]";

            //string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            TreeNode tNode;

            EnsureReportTrees();
            for (int y = 0; y < dt.Rows.Count; y++)
            {
                if (dt.Rows[y][0].ToString() != "" && dt.Rows[y][1].ToString() != "")
                {
                    string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();

                    treeView1.Nodes[0].Nodes.Add(mtrno);
                }

            }
            con.Close();
            //listView1.Visible = true;
            //treeView1.Nodes.Clear();
            //if (comboBox1.SelectedItem.ToString() == "CMRI_ID")
            //{

            //    listView1.Visible = true;

            //    if (listView1.Columns.Count != 1)
            //    {
            //        header.Text = "CMRI_ID_SERIAL Number";


            //        listView1.Columns.Add("CMRI_ID_SERIAL Number", 300);
            //    }
            //    //treeView2.Nodes.Clear();
            //    treeView1.Nodes.Clear();
            //    // listBox1.Items.Clear();
            //    listView1.Items.Clear();

            //    //dateTimePicker1.Visible = false;
            //    //button3.Visible = true;

            //    con = new OleDbConnection(ConnectionString);
            //    con.Open();
            //    string sql = "SELECT distinct Cmriid  FROM CMRIID ";
            //    //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
            //    OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
            //    DataTable ds = new DataTable();
            //    dscmd.Fill(ds);


            //    for (int i = 0; i < ds.Rows.Count; i++)
            //    {
            //        // string mr = ds.Rows[i][0].ToString();
            //        string r = ds.Rows[i][0].ToString();
            //        //  string mrr = mr + " " + r;
            //        Array.Resize(ref mtraray, mtraray.Length + 1);
            //        mtraray[mtraray.Length - 1] = r;

            //        // mtraray[mtraray.Length - 1] = mrr;
            //    }
            //    Array.Sort(mtraray);
            //    listView1.BackColor = Color.Gray;
            //    for (int i = 0; i < mtraray.Length; i++)
            //    {
            //        //  listBox1.Items.Add(mtraray[i]);

            //        listView1.Items.Add(mtraray[i]);
            //    }
            //    mtraray = new string[0];
            //    if (ds.Rows.Count == 0)
            //    {
            //        MessageBox.Show("No Records to Display");
            //        //listView1.

            //    }
            //    con.Close();
            //}

            //else if (comboBox1.SelectedItem.ToString() == "ConsumerID")
            //{
            //    label1.Visible = true;
            //    textBox1.Visible = true;
            //    label1.Text = "ConsumerID";
            //}
            //else if (comboBox2.SelectedItem.ToString() == "MeterRTC")
            //{
            //    //label1.Visible = true;
            //    //label1.Text = "Select RTC";
            //    //textBox1.Visible = false;
            //    //dateTimePicker1.Visible = true;
            //    //button3.Visible = true;
            //    //button4.Visible = true;
            //    //comboBox3.Visible = false;
            //}
            //else if (comboBox1.SelectedItem.ToString() == "MeterSrNo")
            //{


            //    //listBox1.Items.Clear();
            //    listView1.Items.Clear();
            //    label1.Visible = true;
            //    textBox1.Visible = true;
            //    // label3.Text = "Enter Meter SR No";
            //    // dateTimePicker1.Visible = false;
            //    // button3.Visible = true;
            //    // comboBox2.Visible = true;

            //    con = new OleDbConnection(ConnectionString);
            //    con.Open();
            //    string sr = textBox1.Text; ;
            //    string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + sr + "'";
            //    //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
            //    OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
            //    DataTable ds = new DataTable();
            //    dscmd.Fill(ds);
            //    //string gg="SELECT * FROM base.columns WHERE TABLE_NAME=GeneralTbl AND TABLE_SCHEMA=PUBLIC";
            //    //OleDbDataAdapter dscmd1 = new OleDbDataAdapter(gg, con);
            //    //DataTable ds1 = new DataTable();
            //    //dscmd1.Fill(ds1);
            //    for (int i = 0; i < ds.Rows.Count; i++)
            //    {
            //        string mr = ds.Rows[i][0].ToString();
            //        string r = ds.Rows[i][1].ToString();
            //        if (mr != "" && r != "")
            //        {
            //            string mrr = mr + " " + r;
            //            Array.Resize(ref mtraray, mtraray.Length + 1);

            //            mtraray[mtraray.Length - 1] = mrr;
            //        }
            //    }
            //    Array.Sort(mtraray);
            //    for (int i = 0; i < mtraray.Length; i++)
            //    {
            //        //listBox1.Items.Add(mtraray[i]);
            //        listView1.Items.Add(mtraray[i]);

            //    }
            //    textBox1.Clear();
            //    textBox1.Clear();
            //    textBox1.Visible = true;
            //    comboBox2.Text = "";
            //    mtraray = new string[0];
            //    if (ds.Rows.Count == 0)
            //    {
            //        MessageBox.Show("No Records to Display");
            //        string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            //        DataTable dt = new DataTable();
            //        OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            //        da.Fill(dt);
            //        treeView1.Nodes.Clear();
            //        // listBox1.Items.Clear();
            //        for (int i = 0; i < dt.Rows.Count; i++)
            //        {
            //            mtrrtc = dt.Rows[i][0].ToString();
            //            mtrrtc1 = dt.Rows[i][1].ToString();
            //            if (mtrrtc != "" && mtrrtc1 != "")
            //            {
            //                cmmtr = mtrrtc + " " + mtrrtc1;
            //                //  cmmtr = mtrrtc + "  " + mtrrtc1;
            //                //listBox1.Items.Add(cmmtr);
            //                treeView1.Nodes.Add(cmmtr);
            //                listView1.BackColor = Color.Gray;
            //            }
            //            //  listView1.Items.Add(cmmtr);
            //            //  listBox3.Items.Add(dt.Rows[i][0]);
            //            //if (listBox1.Items.Count > 0)
            //            //    listBox1.SelectedIndex = 0;

            //            if (treeView1.Nodes.Count > 0)
            //            {
            //                // listBox1.SelectedIndex = 0;
            //            }
            //        }
            //        textBox1.Clear();
            //        textBox1.Visible = false;
            //        label1.Visible = false;
            //    }
            //    con.Close();
            //}
            //else if (comboBox2.SelectedItem.ToString() == "MeterRTC")
            //{
            //    label1.Visible = true;
            //    label1.Text = "Select RTC";
            //    textBox1.Visible = false;
            //    dateTimePicker1.Visible = true;
            //    button3.Visible = true;
            //    // button4.Visible = true;
            //    //  comboBox3.Visible = false;
            //}
        }

        private void comboBox1_SelectedIndexChanged_1(object sender, EventArgs e)
        {
            // listView1.Visible = true;
            comboBox2.Items.Clear();
            treeView1.Nodes[0].Nodes.Clear();
            treeView2.Nodes[0].Nodes.Clear();
            button2.Visible = true;
            button3.Visible = true;
            label1.Visible = false;
            textBox1.Visible = false;
            dateTimePicker1.Visible = false;
            comboBox2.Visible = false;
            comboBox3.Visible = false;
            if (comboBox1.SelectedItem.ToString() == "CMRI_ID")
            {
                textBox1.Visible = false;
                dateTimePicker1.Visible = false;
                // listView1.Visible = true;
                label1.Visible = false;
                comboBox2.Visible = false;
                comboBox3.Visible = true;
                if (treeView2.Nodes.Count >= 1)
                {
                    treeView2.Nodes[0].Nodes.Clear();
                }


                label1.Text = "Select CMRI_ID";

                if (treeView1.Nodes.Count >= 1)
                {
                    treeView1.Nodes[0].Nodes.Clear();
                }

                listView1.Items.Clear();

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "SELECT distinct Cmriid  FROM CMRIID ";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);


                for (int i = 0; i < ds.Rows.Count; i++)
                {

                    string r = ds.Rows[i][0].ToString();

                    Array.Resize(ref mtraray, mtraray.Length + 1);
                    mtraray[mtraray.Length - 1] = r;


                }
                Array.Sort(mtraray);

                for (int i = 0; i < mtraray.Length; i++)
                {

                    comboBox3.Items.Add(mtraray[i]);

                }
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");

                }
                con.Close();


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
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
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
            //button2.Visible = false;
            //button3.Visible = false;
            //dateTimePicker1.Visible = false;
            //textBox1.Visible = false;
            //label1.Visible = false;
            //comboBox3.Visible = false;
            //comboBox2.Visible = false;
        }

        private void listView1_SelectedIndexChanged(object sender, EventArgs e)
        {

            //if (treeView1.Nodes.Count >= 1)
            //{
            //    treeView1.Nodes[0].Nodes.Clear();
            //}
            //string cmriid = listView1.FocusedItem.Text.ToString();
            //string sql = "SELECT * FROM CMRIID where Cmriid = '" + cmriid + "'";

            //OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
            //DataTable ds = new DataTable();
            //dscmd.Fill(ds);

            //for (int i = 0; i < ds.Rows.Count; i++)
            //{
            //    string mr = ds.Rows[i][4].ToString();
            //    string query = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [Index] = " + mr + "";
            //    dscmd = new OleDbDataAdapter(query, con);
            //    DataTable ds1 = new DataTable();
            //    dscmd.Fill(ds1);

            //    for (int i1 = 0; i1 < ds1.Rows.Count; i1++)
            //    {
            //        mtrrtc = ds1.Rows[i1][0].ToString();
            //        mtrrtc1 = ds1.Rows[i1][1].ToString();
            //        if (mtrrtc != "" && mtrrtc1 != "")
            //        {
            //            cmmtr = mtrrtc + " " + mtrrtc1;

            //            treeView1.Nodes[0].Nodes.Add(cmmtr);
            //        }

            //        if (treeView1.Nodes.Count > 0)
            //        {

            //        }


            //    }
            //}



        }

        private void button3_Click(object sender, EventArgs e)
        {

            if (treeView2.Nodes.Count >= 1)
            {
                treeView2.Nodes[0].Nodes.Clear();
            }
            if (treeView1.Nodes.Count >= 1)
            {
                treeView1.Nodes[0].Nodes.Clear();
            }
            if (comboBox1.SelectedIndex != -1 && comboBox1.SelectedItem == "CMRI_ID" && comboBox3.SelectedIndex != -1)
            {
                // treeView1.Nodes.Add("All Meter");
                string cmriid = comboBox3.SelectedItem.ToString();
                string sql = "SELECT * FROM CMRIID where Cmriid = '" + cmriid + "'";

                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);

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

                            treeView1.Nodes[0].Nodes.Add(cmmtr);
                        }
                    }
                }
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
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

                }
                comboBox3.Items.Clear();
                comboBox3.Visible = false;
                button3.Visible = false;
                button2.Visible = false;
                //  comboBox1.SelectedIndex = 0;
                con.Close();
            }

            if (comboBox1.SelectedIndex != -1 && comboBox1.SelectedItem == "MeterSrNo")
            {
                // treeView1.Nodes.Add("All Meter");
                comboBox3.Items.Clear();
                comboBox3.Visible = false;
                listView1.Items.Clear();
                label1.Visible = true;
                label1.Text = "Select MeterSerialNo";
                textBox1.Visible = true;

                //if (treeView1.Nodes.Count >= 1)
                //{
                //    treeView1.Nodes[0].Nodes.Clear();
                //}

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
                    TreeNode tNode;


                    for (int y = 0; y < dt.Rows.Count; y++)
                    {
                        if (dt.Rows[y][0].ToString() != "" && dt.Rows[y][1].ToString() != "")
                        {
                            string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();

                            treeView1.Nodes[0].Nodes.Add(mtrno);
                        }

                    }

                }
                textBox1.Clear();
                textBox1.Visible = false;
                label1.Visible = false;
                button2.Visible = false;
                button3.Visible = false;
                con.Close();

            }
            else if (comboBox1.SelectedIndex != -1 && comboBox1.SelectedItem == "Make")
            {
                //  treeView1.Nodes.Add("All Meter");
                comboBox3.Items.Clear();
                comboBox3.Visible = false;
                listView1.Items.Clear();
                label1.Visible = false;
                label1.Text = "Select MeterSerialNo";
                textBox1.Visible = false;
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
                //if (treeView1.Nodes.Count >= 1)
                //{
                //    treeView1.Nodes[0].Nodes.Clear();
                //}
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
                textBox1.Clear();
                textBox1.Visible = false;
                label1.Visible = false;
                comboBox2.Visible = false;
                label1.Visible = false;
                comboBox2.Items.Clear();
                button2.Visible = false;
                button3.Visible = false;
                con.Close();
            }

            else if (comboBox1.SelectedItem.ToString() == "Location")
            {
                // treeView1.Nodes.Add("All Meter");
                comboBox3.Items.Clear();
                comboBox3.Visible = false;
                listView1.Items.Clear();
                label1.Visible = false;
                label1.Text = "Select MeterSerialNo";
                textBox1.Visible = false;
                comboBox2.Items.Clear();
                comboBox2.Visible = false;
                //treeView1.Nodes.Clear();
                listView1.Items.Clear();
                label1.Visible = true;
                textBox1.Visible = true;
                label1.Text = "Enter Location";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                //TreeNode newNode = new TreeNode("All Meter");
                //treeView1.Nodes.Add(newNode);
                //if (treeView1.Nodes.Count >= 1)
                //{
                //    treeView1.Nodes[0].Nodes.Clear();
                //}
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
                    TreeNode tNode;


                    for (int y = 0; y < dt.Rows.Count; y++)
                    {
                        if (dt.Rows[y][0].ToString() != "" && dt.Rows[y][1].ToString() != "")
                        {
                            string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();

                            treeView1.Nodes[0].Nodes.Add(mtrno);
                        }

                    }

                }
                textBox1.Clear();
                textBox1.Visible = false;
                label1.Visible = false;
                con.Close(); ;
            }

            if (comboBox1.SelectedIndex != -1 && comboBox1.SelectedItem == "ConsumerID")
            {
                //  treeView1.Nodes.Add("All Meter");
                comboBox3.Items.Clear();
                comboBox3.Visible = false;
                listView1.Items.Clear();
                label1.Visible = false;
                label1.Text = "Select MeterSerialNo";
                textBox1.Clear();
                textBox1.Visible = false;
                comboBox2.Items.Clear();
                comboBox2.Visible = false;
                //  treeView1.Nodes.Clear();
                listView1.Items.Clear();
                label1.Visible = true;
                textBox1.Visible = true;
                label1.Text = "Enter ConsumerID";
                //dateTimePicker1.Visible = false;
                button3.Visible = true;
                //TreeNode newNode = new TreeNode("All Meter");
                //treeView1.Nodes.Add(newNode);
                //if (treeView1.Nodes.Count >= 1)
                //{
                //    treeView1.Nodes[0].Nodes.Clear();
                //}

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
                    TreeNode tNode;


                    for (int y = 0; y < dt.Rows.Count; y++)
                    {
                        if (dt.Rows[y][0].ToString() != "" && dt.Rows[y][1].ToString() != "")
                        {
                            string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();

                            treeView1.Nodes[0].Nodes.Add(mtrno);
                        }

                    }

                }
                textBox1.Clear();
                textBox1.Visible = false;
                label1.Visible = false;
                button2.Visible = false;
                button3.Visible = false;
                con.Close(); ;
            }
            else if (comboBox1.SelectedItem.ToString() == "MeterRTC")
            {
                //  treeView1.Nodes.Add("All Meter");
                comboBox3.Items.Clear();
                comboBox3.Visible = false;
                listView1.Items.Clear();
                label1.Visible = false;
                label1.Text = "Select MeterSerialNo";
                textBox1.Clear();
                textBox1.Visible = false;
                comboBox2.Items.Clear();
                comboBox2.Visible = false;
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
                    TreeNode tNode;


                    for (int y = 0; y < dt.Rows.Count; y++)
                    {
                        if (dt.Rows[y][0].ToString() != "" && dt.Rows[y][1].ToString() != "")
                        {
                            string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();

                            treeView1.Nodes[0].Nodes.Add(mtrno);
                        }

                    }
                }
                label1.Visible = false;
                dateTimePicker1.Visible = false;
                button3.Visible = false;
                button2.Visible = false;
                con.Close();
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            string time = dateTimePicker1.Value.ToString();
            time = time.Replace("-", "/");
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }
        int j;
        int Indx;
        // .ddt line -> array of "key#value" tokens.
        // Handles (1) field names that contain commas, e.g. "Cumulative Energy, kWh (Import)#0   kWh"
        //         (2) records glued together without a separator, e.g. "newentry#$Tarrif#T1"
        // (the old line.Split(',') broke both cases and produced non-existent column names -> OleDbException)
        private static string[] SplitDdtFields(string line)
        {
            line = Regex.Replace(line, @"newentry#\$(?=[^,])", "newentry#$$,");
            string[] raw = line.Split(',');
            List<string> res = new List<string>();
            string pend = "";
            foreach (string t in raw)
            {
                if (t.IndexOf('#') >= 0) { res.Add(pend + t); pend = ""; }
                // empty fields (",,,,") must not be glued onto the next column name
                else if (pend.Length > 0 || t.Trim().Length > 0) pend += t + ",";
            }
            return res.ToArray();
        }

        private void recoverToolStripMenuItem_Click(object sender, EventArgs e)
        {
            this.con = new OleDbConnection(this.ConnectionString);
            this.con.Open();
            // if (MessageBox.Show("Do you want to continue to Erase All Data", "Attention !!!", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation) == DialogResult.Yes)
            // {
            //string cmdText = "DELETE * FROM NamePlate_Details";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM CMRIID";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Instantaneousprofile";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Instantaneousprofile1";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM loadsurveygraph";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM LoadSuervay";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM TransStatus";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM GeneralTbl";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Power_Tmp_Log";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Power_Tmp_Log_Timespan";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Temper_statusSort";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Voltage_Temper_statusSort";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Voltage_Temper_statusSort_Timespan";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Current_Temper_statusSort";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Current_Temper_statusSort_Timespan";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Up_Voltage_Temper_statusSort";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Up_Current_Temper_statusSort";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Billing_Profile";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM MDBilling_Profile";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Temper_Summary";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM HighResloution_Profile";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Day_Load_Profile";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM TODzones";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM TODzones_Up";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Active_calender";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM passive_calender";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Active_Season";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM passive_Season";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Active_Week";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM passive_Week";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Active_TODzones";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM passive_TODzones";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM Programable_parameter";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM CMRIID";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM transction_tamper";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM nBilling_Profile";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM NonRollOver_tamp";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM LoadSuervayMAXMIN";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM BiMode1Auto";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM BiMode2push";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM UniMode1Auto";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            //cmdText = "DELETE * FROM UniMode2push";
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.cmd.ExecuteNonQuery();
            ////MessageBox.Show("Erasing Data Successfull...");
            //this.cmd = new OleDbCommand(cmdText, this.con);
            //this.con.Close();
            // }
            String PCDownloadingDate = DateTime.Now.ToString("dd/MM/yy HH:mm:ss");
            OpenFileDialog openFile = new OpenFileDialog();
            openFile.DefaultExt = "text";
            // openFile.Filter = "txt files (*.text)|All files (*.*)|*.text";
            //openFile.Filter = "txt files (*.txt)|*.txt|All files (*.*)|*.*";
            // openFile.Filter = "txt files (*.txt)|*.txt|All files (*.*)|*.*";
            openFile.Filter = "All Files|*.*";
            openFile.Multiselect = true;
            openFile.InitialDirectory = Application.StartupPath;
            // openFile.InitialDirectory = "C:\\AEWBCS\\SMARTBCS\\ESSEL\\Terra_V1.0.5";  
            if (openFile.ShowDialog() != DialogResult.OK)
                return;
            string FileName1 = openFile.FileName;
            string[] FileName = openFile.SafeFileNames;
            //  string pth = "C:\\AEWBCS\\DLMSBCSTextfile\\" + FileName[y];
            string[] lines1 = File.ReadAllLines("" + FileName1 + "");
            bool Inst = false;
            bool Bill = false;
            bool MDBill = false;
            bool Billexport = false;
            bool Gen = false;
            bool Ldsyy = false;
            bool Ldsyymax = false;
            bool dayy = false;
            bool tamp = false;
            bool volttamp = false;
            bool currenttamp = false;
            bool eventtamp = false;
            bool trantamp = false;
            bool powertamp = false;
            bool traiff = false;
            bool high = false;
            bool cmri = false;
            bool opentamp = false;
            bool tampersummaryy = false;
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
            //string sql = "Delete from CMRIID where [Index] = " + Indx + "";
            //cmd = new OleDbCommand(sql, con);
            //cmd.ExecuteScalar();
            //IndexValue = "INSERT INTO CMRIID ([Index]) VALUES(" + Indx + ")";
            //cmd = new OleDbCommand(IndexValue, con);
            //cmd.ExecuteScalar();
            int BillIndex = 0;

            
            
                //IndexValue = "INSERT INTO Day_Load_Profile ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                //cmd = new OleDbCommand(IndexValue, con);
                //cmd.ExecuteScalar();
                for (int i = 0; i < lines1.Length; i++)
                {

                RecoverProgressBar.Visible = true;
                if (RecoverProgressBar.Value >= 90)
                {
                    RecoverProgressBar.Value = 10;
                }
                RecoverProgressBar.Value = RecoverProgressBar.Value + 10;
                if (lines1[i].Contains("CMRI"))
                    {
                        if (lines1[i].Contains("CMRI End"))
                        {
                            cmri = false;

                        }
                        else
                        {
                            //  cmri = true;
                            i++;
                            IndexValue = "INSERT INTO CMRIID ([Index]) VALUES(" + Indx + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] allinst = SplitDdtFields(lines1[i]);
                            for (j = 0; j < allinst.Length; j++)
                            {
                                string[] allinst1 = allinst[j].Split('#');
                                if (allinst1.Length > 1 && allinst1[1] != "")
                                {
                                    string sqlk = "UPDATE  CMRIID SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";

                                    cmd = new OleDbCommand(sqlk, con);

                                    cmd.ExecuteScalar();
                                }
                            }
                            i++;
                        }
                    }
                    if (lines1[i].Contains("LoadMAXMIN"))
                    {
                        if (lines1[i].Contains("LoadMAXMIN End"))
                        {
                            Ldsyymax = false;

                        }
                        else
                        {
                            Ldsyymax = true;
                            string IndexValue1 = "Select Max(LS_Index) from LoadSuervayMAXMIN";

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
                            IndexValue = "INSERT INTO LoadSuervayMAXMIN ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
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
                            string IndexValue1 = "Select Max(LS_Index) from LoadSuervay_Up";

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
                            IndexValue = "INSERT INTO LoadSuervay_Up ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            i++;
                        }
                    }
                    if (lines1[i].Contains("Tarrif"))
                    {
                        if (lines1[i].Contains("Tarrif End"))
                        {
                            traiff = false;

                        }
                        else
                        {
                            traiff = true;
                            string IndexValue1 = "Select Max(Temp_Index) from TODzones_Up";
                            //  string IndexValue = "Select [Temp_Index] from Active_TODzones";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue1, con);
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
                            IndexValue = "INSERT INTO TODzones_Up ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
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
                    if (lines1[i].Contains("HighResloution Profile"))
                    {
                        if (lines1[i].Contains("HighResloution Profile End"))
                        {
                            BillIndex = 0;
                            high = false;

                        }
                        else
                        {
                            high = true;
                            IndexValue = "INSERT INTO HighResloution_Profile ([Index]) VALUES(" + Indx + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            i++;
                        }
                    }

                    if (lines1[i].Contains("Temper_Summary"))
                    {
                        if (lines1[i].Contains("Temper_Summary End"))
                        {
                            BillIndex = 0;
                            tampersummaryy = false;

                        }
                        else
                        {
                            tampersummaryy = true;
                            string xValue = "INSERT INTO Temper_Summary ([Index]) VALUES(" + Indx + ")";
                            cmd = new OleDbCommand(xValue, con);
                            cmd.ExecuteScalar();
                            i++;
                        }
                    }
                    if (lines1[i].Contains("Bill date"))
                    {
                        if (lines1[i].Contains("Bill date End"))
                        {
                            BillIndex = 0;
                            //  Inst = false;

                        }
                        else
                        {
                            i++;
                            //  Inst = true;
                            string[] allinst = SplitDdtFields(lines1[i]);
                            for (j = 0; j < allinst.Length; j++)
                            {
                                string[] allinst1 = allinst[j].Split('#');
                                if (allinst1.Length > 1 && allinst1[1] != "")
                                {
                                    string query = "UPDATE GeneralTbl SET [New]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                                    cmd = new OleDbCommand(query, con);
                                    cmd.ExecuteScalar();
                                    string sqll = "UPDATE  TransStatus SET [BILLDAY] =('" + allinst1[1].Substring(0, 2).ToString() + "') WHERE [Index]=(" + Indx + ")";
                                    cmd = new OleDbCommand(sqll, con);
                                    cmd.ExecuteScalar();
                                }
                            }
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
                    if (lines1[i].Contains("TRANSACTION TAMPER"))
                    {
                        if (lines1[i].Contains("TRANSACTION TAMPER End"))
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
                            int Bi = 1; ;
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
                            IndexValue = "INSERT INTO transction_tamper ([Power Factor],[Index],[Temper_index]) VALUES(" + Bi + "," + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            i++;
                        }
                    }
                    if (lines1[i].Contains("OTHER TAMPER"))
                    {
                        if (lines1[i].Contains("OTHER TAMPER End"))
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
                    if (lines1[i].Contains("NONROLLOVER TAMPER"))
                    {
                        if (lines1[i].Contains("NONROLLOVER TAMPER  End"))
                        {
                            BillIndex = 0;
                            opentamp = false;

                        }
                        else
                        {
                            opentamp = true;
                            string IndexValue1 = "Select Max(Temper_index) from NonRollOver_tamp";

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
                            IndexValue = "INSERT INTO NonRollOver_tamp ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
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

                    if (lines1[i].Contains("EVENT TAMPER"))
                    {
                        if (lines1[i].Contains("EVENT TAMPER End"))
                        {
                            BillIndex = 0;
                            eventtamp = false;

                        }
                        else
                        {
                            eventtamp = true;
                            string IndexValue1 = "Select Max(Temper_index) from Event_tamper";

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
                            IndexValue = "INSERT INTO Event_tamper ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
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
                    if (lines1[i].Contains("MDBilling Profile"))
                    {
                        if (lines1[i].Contains("MDBilling Profile End"))
                        {
                            BillIndex = 0;
                            MDBill = false;

                        }
                        else
                        {
                            MDBill = true;
                            string IndexValue1 = "Select Max(Temp_Index) from MDBilling_Profile";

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
                            IndexValue = "INSERT INTO MDBilling_Profile ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            i++;
                        }
                    }
                    if (lines1[i].Contains("Billing Profile Export"))
                    {
                        if (lines1[i].Contains("Billing Profile Export End"))
                        {
                            BillIndex = 0;
                            Billexport = false;

                        }
                        else
                        {
                            Billexport = true;
                            //string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile";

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
                            //IndexValue = "INSERT INTO Billing_Profile ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                            //cmd = new OleDbCommand(IndexValue, con);
                            //cmd.ExecuteScalar();
                            i++;
                        }
                    }
                    if (Inst)
                    {

                        ////string[] allinst = SplitDdtFields(lines1[i]);
                        //MatchCollection matches = Regex.Matches(lines1[i], @"([^,#]+(?:\([^)]*\))?[^,#]*)#([^,]*)");
                        //for (j = 0; j < allinst.Length; j++)
                        //{
                        //    string[] allinst1 = allinst[j].Split('#');
                        //    if (allinst1.Length > 1 && allinst1[1] != "")
                        //    {
                        //        if (allinst1[0] == "nosupplydays")
                        //        {
                        //            Int64 totalseconds = Convert.ToInt64(allinst1[1]);

                        //            TimeSpan tt = TimeSpan.FromMinutes(totalseconds);


                        //            string nosupply = tt.Days.ToString() + "d" + " " + (tt.Hours.ToString()) + "h" + " " + (tt.Minutes.ToString()) + "m";

                        //            string vl = (tt.Hours.ToString()) + ":" + (tt.Minutes.ToString());
                        //            string dayss = tt.Days.ToString() + " " + "Days";
                        //            string query1y = "UPDATE GeneralTbl SET [PowerOFF]=('" + dayss + "') WHERE [Index]=(" + Indx + ")";
                        //            cmd = new OleDbCommand(query1y, con);
                        //            cmd.ExecuteScalar();
                        //            query1y = "UPDATE GeneralTbl SET [nosupply]=('" + nosupply + "') WHERE [Index]=(" + Indx + ")";
                        //            cmd = new OleDbCommand(query1y, con);
                        //            cmd.ExecuteScalar();
                        //        }
                        //        else
                        //        {
                        //            string query = "UPDATE Instantaneousprofile SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                        //            cmd = new OleDbCommand(query, con);
                        //            cmd.ExecuteScalar();
                        //        }
                        //    }
                        //}

                        if (Inst)
                        {
                            foreach (string instTok in SplitDdtFields(lines1[i]))
                            {
                                int hashPos = instTok.IndexOf('#');
                                string key = instTok.Substring(0, hashPos).Trim();
                                string value = instTok.Substring(hashPos + 1).Trim();

                                if (key != "" && value != "")
                                {
                                    if (key == "nosupplydays")
                                    {
                                        Int64 totalseconds = Convert.ToInt64(value);
                                        TimeSpan tt = TimeSpan.FromMinutes(totalseconds);
                                        string nosupply = tt.Days.ToString() + "d" + " " + (tt.Hours.ToString()) + "h" + " " + (tt.Minutes.ToString()) + "m";
                                        string vl = (tt.Hours.ToString()) + ":" + (tt.Minutes.ToString());
                                        string dayss = tt.Days.ToString() + " " + "Days";
                                        string query1y = "UPDATE GeneralTbl SET [PowerOFF]=('" + dayss + "') WHERE [Index]=(" + Indx + ")";
                                        cmd = new OleDbCommand(query1y, con);
                                        cmd.ExecuteScalar();
                                        query1y = "UPDATE GeneralTbl SET [nosupply]=('" + nosupply + "') WHERE [Index]=(" + Indx + ")";
                                        cmd = new OleDbCommand(query1y, con);
                                        cmd.ExecuteScalar();
                                    }
                                    else
                                    {
                                        string query = "UPDATE Instantaneousprofile SET [" + key + "]=('" + value + "') WHERE [Index]=(" + Indx + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                }
                            }
                        }
                    }
                    if (high)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[1] != "")
                            {

                                string query = "UPDATE HighResloution_Profile SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                                cmd = new OleDbCommand(query, con);
                                cmd.ExecuteScalar();

                            }
                        }
                    }
                    if (traiff)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                                {
                                    string query = "UPDATE TODzones_Up SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(query, con);
                                    cmd.ExecuteScalar();
                                }
                                else
                                {
                                    BillIndex++;
                                    IndexValue = "INSERT INTO TODzones_Up ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                            }
                        }
                    }
                    if (Gen)
                    {


                        var matches = Regex.Matches(lines1[i], @"([^,#]+)#(.*?)(?=,[^,#]+#|$)");

                        foreach (Match match in matches)
                        {
                            string key = match.Groups[1].Value.Trim();

                            string value = match.Groups[2].Value.Trim().TrimEnd(',');

                            if (!string.IsNullOrEmpty(value))
                            {
                                string query =
                                    "UPDATE GeneralTbl SET [" + key.Replace("'", "''") +
                                    "] = ? WHERE [Index] = ?";

                                using (cmd = new OleDbCommand(query, con))
                                {
                                    cmd.Parameters.AddWithValue("@p1", value);
                                    cmd.Parameters.AddWithValue("@p2", Indx);
                                    cmd.ExecuteNonQuery();
                                }
                            }
                        }

                        //string[] allinst = SplitDdtFields(lines1[i]);
                        //for (j = 0; j < allinst.Length - 1; j++)
                        //{
                        //    string[] allinst1 = allinst[j].Split('#');
                        //    if (allinst1.Length > 1 && allinst1[1] != "")
                        //    {
                        //        string query = "UPDATE GeneralTbl SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                        //        cmd = new OleDbCommand(query, con);
                        //        cmd.ExecuteScalar();
                        //    }
                        //}
                    }
                    if (tampersummaryy)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length - 1; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[1] != "")
                            {
                                // string query = "UPDATE GeneralTbl SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                                // cmd = new OleDbCommand(query, con);
                                // cmd.ExecuteScalar();

                                if (((allinst1[0] == "Cumulative No Load Period") || ((allinst1[0] == "R-Phase-VT Link Missing Duration") || ((allinst1[0] == "Y-Phase-VT Link Missing Duration") || ((allinst1[0] == "B-Phase-VT Link Missing Duration") || ((allinst1[0] == "Over Voltage Duration") || ((allinst1[0] == "Low Voltage Duration") || ((allinst1[0] == "Voltage Unbalance Duration") || ((allinst1[0] == "Phase-R CT Reverse Duration") || ((allinst1[0] == "Phase-Y CT Reverse Duration") || ((allinst1[0] == "Phase-B CT Reverse Duration") || ((allinst1[0] == "Phase-R CT Open Duration") || ((allinst1[0] == "Phase-Y CT Open Duration") || ((allinst1[0] == "Phase-B CT Open Duration") || ((allinst1[0] == "Current Unbalance Duration") || ((allinst1[0] == "CT Bypass Duration") || ((allinst1[0] == "Over Current Duration") || ((allinst1[0] == "Magnet Duration") || ((allinst1[0] == "Neutral Disturbance Duration") || (allinst1[0] == "Very Low PF Duration"))))))))))))))))))) || (allinst1[0] == "Power ON/OFF Duration"))
                                {
                                    TimeSpan span = TimeSpan.FromMinutes((double)Convert.ToInt64(allinst1[1]));
                                    string se = span.Days.ToString() + "d " + span.Hours.ToString() + "h " + span.Minutes.ToString() + "m";
                                    string query = "UPDATE Temper_Summary  SET [" + allinst1[0] + "]=('" + se + "') WHERE [Index]=(" + Indx + ")";
                                    cmd = new OleDbCommand(query, con);
                                    cmd.ExecuteScalar();
                                }
                                if (((allinst1[0] != "R-Phase-VT Link Missing Count") && ((allinst1[0] != "Y-Phase-VT Link Missing Count") && ((allinst1[0] != "B-Phase-VT Link Missing Count") && ((allinst1[0] != "Over Voltage Count") && ((allinst1[0] != "Low Voltage Count") && ((allinst1[0] != "Voltage Unbalance Count") && ((allinst1[0] != "Phase-R CT Reverse Count") && ((allinst1[0] != "Phase-Y CT Reverse Count") && ((allinst1[0] != "Phase-B CT Reverse Count") && ((allinst1[0] != "Phase-R CT Open Count") && ((allinst1[0] != "Phase-Y CT Open Count") && ((allinst1[0] != "Phase-B CT Open Count") && ((allinst1[0] != "Current Unbalance Count") && ((allinst1[0] != "CT Bypass Count") && ((allinst1[0] != "Over Current Count") && ((allinst1[0] != "Magnet Count") && ((allinst1[0] != "Neutral Disturbance Count") && (allinst1[0] != "Very Low PF Count")))))))))))))))))) && (allinst1[0] != "Power ON/OFF Count")) ;

                                {
                                    string query = "UPDATE Temper_Summary  SET [" + allinst1[0] + "]=('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")";
                                    cmd = new OleDbCommand(query, con);
                                    cmd.ExecuteScalar();
                                }
                            }
                        }
                    }

                    if (cmri)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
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

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');

                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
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
                        tamp = false;

                    }
                    if (opentamp)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                                {
                                    IndexValue = "UPDATE  NonRollOver_tamp SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                                else
                                {
                                    BillIndex++;
                                    IndexValue = "INSERT INTO NonRollOver_tamp ([Index],[Temper_index]) VALUES(" + Indx + "," + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                            }
                        }
                        opentamp = false;

                    }
                    if (volttamp)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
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
                        volttamp = false;
                    }
                    if (currenttamp)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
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
                        currenttamp = false;

                    }
                    if (trantamp)
                    {
                        int srr = 1;
                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                                {
                                    IndexValue = "UPDATE  transction_tamper SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                                else
                                {
                                    srr++;
                                    BillIndex++;
                                    IndexValue = "INSERT INTO transction_tamper ([Power Factor],[Index],[Temper_index]) VALUES(" + srr + "," + Indx + "," + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();

                                }
                            }
                        }
                        currenttamp = false;
                    }
                    if (powertamp)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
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
                        powertamp = false;
                    }

                    if (eventtamp)
                    {
                        int sr = 1;
                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                                {
                                    if (j == 0)
                                    {
                                        IndexValue = "UPDATE Event_tamper SET [Power Factor] = " + sr + ", [" + allinst1[0] + "] = '" + allinst1[1] + "'" + " WHERE [Index] = " + Indx + " AND [Temper_Index] = " + BillIndex;
                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteNonQuery();
                                        sr++;
                                    }
                                    else
                                    {
                                        IndexValue = "UPDATE  Event_tamper SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ")and [Temper_Index] = (" + BillIndex + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                }
                                else
                                {
                                    BillIndex++;
                                    IndexValue = "INSERT INTO Event_tamper ([Power Factor],[Index],[Temper_Index]) VALUES(" + sr + "," + Indx + "," + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    sr++;
                                }

                            }
                        }
                        eventtamp = false;
                    }

                    if (dayy)
                    {

                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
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
                        dayy = false;
                    }
                    if (Bill)
                    {
                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                                {
                                    TimeSpan tt;
                                    int s;
                                    if (allinst1[0] == "Billing Date")
                                    {
                                        IndexValue = "UPDATE  Billing_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                        string vl = allinst1[1];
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
                                        IndexValue = "UPDATE  Billing_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                    else
                                    {
                                        IndexValue = "UPDATE  Billing_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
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
                        Bill = false;
                    }
                    if (MDBill)
                    {
                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                                {
                                    IndexValue = "UPDATE  MDBilling_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                                else
                                {
                                    BillIndex++;
                                    IndexValue = "INSERT INTO MDBilling_Profile ([Index],[Temp_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                            }
                        }
                        MDBill = false;
                    }
                    if (Billexport)
                    {
                        Int32 ii = 0;
                        string his = "Present";
                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[1] != "$")
                                {
                                    TimeSpan tt;
                                    int s;
                                    if (allinst1[0] == "Billing Date")
                                    {
                                        IndexValue = "UPDATE  Billing_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [Temp_Index] = (" + BillIndex + ")";
                                        string vl = allinst1[1];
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
                                            string sqll = "UPDATE  Billing_Profile SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ")and [History] = ('" + his + "')";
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
                                            string sqll = "UPDATE  Billing_Profile SET [Timesec] =('" + s + "') WHERE [Index]=(" + Indx + ") and [History] = ('" + his + "')";
                                            // sql = "UPDATE Instant SET [Para1] =('" + VoltageValueToUpdate + "'), [Para2] =('" + NeuCurrent + "'),[Para4] =('" + temppf + "'),[Para5] =('" + sKWValueToUpdate + "')   WHERE [Indx]=(" + Indx + ")";
                                            cmd = new OleDbCommand(sqll, con);

                                            cmd.ExecuteScalar();
                                        }
                                        string sql = "UPDATE  Billing_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [History] = ('" + his + "')";

                                        cmd = new OleDbCommand(sql, con);

                                        cmd.ExecuteScalar();
                                    }
                                    else
                                    {
                                        string sql = "UPDATE  Billing_Profile SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [History] = ('" + his + "')";

                                        cmd = new OleDbCommand(sql, con);

                                        cmd.ExecuteScalar();
                                    }
                                }
                                else
                                {

                                    ii++;
                                    string gg = "H" + ii.ToString();
                                    his = gg;
                                }
                            }
                        }
                        Billexport = false;
                    }
                    if (Ldsyy)
                    {
                        string[] allinst = SplitDdtFields(lines1[i]);
                        while (lines1[i].Contains("Load Survey End"))
                        {


                        }
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[0] != "" && allinst1[1] != "$")
                                {
                                    IndexValue = "UPDATE  LoadSuervay_Up SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [LS_Index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                                else
                                {
                                    BillIndex++;
                                    IndexValue = "INSERT INTO LoadSuervay_Up ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    //string vll = "'N/A'";
                                    //IndexValue = "INSERT INTO LoadSuervay_Up ([Signal],[Maximum Demand - kW(I)],[MD kW - Date & Time (Import)],[MD, kVA (Import)],[MD kVA - Date & Time (Import)],[Index],[LS_Index]) VALUES(" + vll + "," + vll + "," + vll + "," + vll + "," + vll + "," + Indx + "," + BillIndex + ")";
                                    //cmd = new OleDbCommand(IndexValue, con);
                                    //cmd.ExecuteScalar();
                                }
                            }
                        }
                        Ldsyy = false;
                    }
                    if (Ldsyymax)
                    {
                        string[] allinst = SplitDdtFields(lines1[i]);
                        for (j = 0; j < allinst.Length; j++)
                        {
                            string[] allinst1 = allinst[j].Split('#');
                            if (allinst1.Length > 1 && allinst1[0] != "")
                            {
                                if (allinst1[1] != "ID" && allinst1.Length > 1 && allinst1[1] != "" && allinst1[0] != "" && allinst1[1] != "$")
                                {
                                    IndexValue = "UPDATE  LoadSuervayMAXMIN SET [" + allinst1[0] + "] =('" + allinst1[1] + "') WHERE [Index]=(" + Indx + ") and [LS_Index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                                else
                                {
                                    BillIndex++;
                                    IndexValue = "INSERT INTO LoadSuervayMAXMIN ([Index],[LS_Index]) VALUES(" + Indx + "," + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                }
                            }

                        }
                        Ldsyymax = false;
                    }
                }
                string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                DataTable dt = new DataTable();
                OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                da.Fill(dt);
                TreeNode tNode;
                if (treeView1.Nodes.Count >= 1)
                {
                    treeView1.Nodes[0].Nodes.Clear();
                }
                for (int y = 0; y < dt.Rows.Count; y++)
                {

                    string mtrno = dt.Rows[y][0].ToString() + " " + dt.Rows[y][1].ToString();
                    treeView1.Nodes[0].Nodes.Add(mtrno);

                }
                RecoverProgressBar.Value = 100;
                MessageBox.Show("Reports Recover Successfully");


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
                    //Phaser cP = new Phaser(reversephase, mtr, gg, ds.Tables["Billing1"].Rows[0][0].ToString(), ds.Tables["Billing1"].Rows[0][1].ToString(), ds.Tables["Billing1"].Rows[0][2].ToString(), ds.Tables["Billing1"].Rows[0][3].ToString(), ds.Tables["Billing1"].Rows[0][4].ToString(), ds.Tables["Billing1"].Rows[0][5].ToString(), ds.Tables["Billing1"].Rows[0][6].ToString(), ds.Tables["Billing1"].Rows[0][7].ToString(), ds.Tables["Billing1"].Rows[0][8].ToString(), ds.Tables["Billing1"].Rows[0][9].ToString(), ds.Tables["Billing1"].Rows[0][10].ToString(),reversephase);
                    //cP.Show();
                    //con.Close();

                }
                else if (treeView3.SelectedNode.Text == "Load Surevy Profile Graph")
                {
                    string mtrno = (treeView1.SelectedNode.Text.ToString());
                    LoadSurveyGraph grph = new LoadSurveyGraph(mtrno);
                    grph.Show();


                }
                else if (treeView3.SelectedNode.Text == "Daily Load Profile Graph")
                {
                    string mtrno = (treeView1.SelectedNode.Text.ToString());
                    DailyGraph grph = new DailyGraph(mtrno);
                    grph.Show();


                }
            }
        }

        private void treeView3_AfterSelect(object sender, TreeViewEventArgs e)
        {

        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void treeView1_Click(object sender, EventArgs e)
        {


        }

        private void treeView1_NodeMouseClick(object sender, TreeNodeMouseClickEventArgs e)
        {
            //con = new OleDbConnection(ConnectionString);
            //string g = (treeView1.SelectedNode.Text.ToString());

            //con.Open();
            TreeNode clicked = e.Node ?? treeView1.SelectedNode;
            if (clicked == null || clicked.Parent == null || clicked.Text == "All Meter")
                return;

            try
            {
                con = JetAccess.EnsureOpen(ConnectionString, con);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not open the report database. Close other BCS windows and try again.\n\n" + ex.Message, "Report View", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string g = clicked.Text;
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


                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                OleDbCommand cmd1 = new OleDbCommand(query, con);
                string checkindbill1 = (cmd1.ExecuteScalar().ToString());


                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                sql = "SELECT * FROM CMRIID WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "Cmri");
                if (ds.Tables["GeneralTbl"].Rows.Count >= 1 && ds.Tables[0].Rows[0][0].ToString() != "")
                {
                    listView1.Visible = true;
                    listView1.Items.Clear();
                    listView1.Columns.Clear();

                    string srl = ds.Tables["GeneralTbl"].Rows[0]["MeterSerialNo"].ToString();
                    string rtc = ds.Tables["GeneralTbl"].Rows[0]["Real Time Clock (Date and Time)"].ToString();
                    string make = ds.Tables["GeneralTbl"].Rows[0]["MeterDetail"].ToString();
                    string mtype = ds.Tables["GeneralTbl"].Rows[0]["METER TYPE"].ToString();
                    string modee = ds.Tables["Cmri"].Rows[0]["Cmriid"].ToString();

                    string mtdumprtc = ds.Tables["Cmri"].Rows[0]["DUMPTIME"].ToString();
                    header.Text = "Meter Info";


                    listView1.Columns.Add("Meter Info", 300);
                    listView1.Columns.Add("", 300);
                    listView1.Items.Add("Meter SerialNo").SubItems.AddRange(new string[] { srl });
                    listView1.Items.Add("Clock").SubItems.AddRange(new string[] { rtc });
                    listView1.Items.Add("Make").SubItems.AddRange(new string[] { make });
                    listView1.Items.Add("Meter Type").SubItems.AddRange(new string[] { mtype });
                    if (modee == "DIRECT-METER")
                    {
                        listView1.Items.Add("Downloading Mode").SubItems.AddRange(new string[] { modee });
                    }
                    else
                    {
                        listView1.Items.Add("MODE").SubItems.AddRange(new string[] { modee });
                    }

                    listView1.Items.Add("Dump Time").SubItems.AddRange(new string[] { mtdumprtc });

                }
            }
            con.Close();
        }

        private void treeView1_MouseClick(object sender, MouseEventArgs e)
        {

        }

        private void refreshToolStripMenuItem_Click(object sender, EventArgs e)
        {
            treeView2.Nodes.Clear();
            treeView1.Nodes.Clear();
            lastMeterNode = null;
            EnsureReportTrees();
            listView1.Items.Clear();
            this.Text = "Report_View  " + Login_Page.bcsversion + "  _ " + Login_Page.boardname;
            comboBox1.SelectedIndex = 0;
            comboBox4.SelectedIndex = 1;
            pictureBox1.Visible = false;

            label3.Text = dlsm.Login_Page.bcsver + "  " + "Logged in @ AEW";
            label4.Text = DateTime.Now.ToString("dd-MM-yyyy(hh-mm)");
            this.Location = new Point(0, 0);
            this.Size = Screen.PrimaryScreen.WorkingArea.Size;

            try
            {
                con = JetAccess.EnsureOpen(ConnectionString, con);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not open the report database. Close other BCS windows and try again.\n\n" + ex.Message, "Report View", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string board = dlsm.MDIParent1.boardd;
            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl  WHERE [RSDevice] = '" + board + "' order by [Index]";

            //string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            TreeNode tNode;

            EnsureReportTrees();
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
        public static string sort;
        private void comboBox4_SelectedIndexChanged(object sender, EventArgs e)
        {
            sort = comboBox4.SelectedItem.ToString();
            treeView2.Nodes.Clear();
        }
    }
}

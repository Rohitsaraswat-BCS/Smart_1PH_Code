using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing.Imaging;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO.Ports;
using System.Data.OleDb;
using System.Globalization;
using System.Windows.Forms.DataVisualization.Charting;
using System.IO.Ports;
using System.IO;
using System.Configuration;

namespace dlsm
{
    public partial class LoadSurveyGraph : Form
    {
        public LoadSurveyGraph( string mtrno)
        {
            serialnumber = mtrno;
            InitializeComponent();
        }
        string serialnumber = "";
      //  string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        OleDbConnection con;
        OleDbCommand cmd;
        string[] mtlist = new string[0];
        string[] checklength = new string[0];
        string[] MArray = new string[0];
        int hr = 0, min = 0, sec = 0, day = 0, month = 0, year = 0;
        public string rtc11(UInt32 g, string time)
        {
            string time1;
            int[] DaysInMonth = { 0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334, 365 };
            UInt32 mc, rd;
            int u8 = 0, Temp = 0;
            mc = g;

            sec = (int)(mc % 60);
            mc /= 60;

            hr = (int)((mc % 1440) / 60);
            min = (int)(mc % 60);

            rd = mc / 1440;

            year = 0;

            while (u8 == 0)
            {
                if (year % 4 == 0)
                {
                    if (rd >= 366)
                    {
                        year++;
                        rd -= 366;
                    }
                    else
                    {
                        u8 = 1;
                    }
                }
                else
                {
                    if (rd >= 365)
                    {
                        year++;
                        rd -= 365;
                    }
                    else
                    {
                        u8 = 1;
                    }
                }
            }

            rd++;

            if ((year % 4) == 0)
            {
                if (rd > DaysInMonth[2])
                {
                    rd--;
                    Temp = 1;
                }
            }
            for (int i1 = 0; i1 < 12; i1++)
            {
                if (rd > DaysInMonth[i1] && rd <= DaysInMonth[i1 + 1])
                {
                    month = i1 + 1;
                    day = (int)(rd - DaysInMonth[i1]);
                    if (month == 2)
                        day += Temp;
                }
            }
            time1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00");
            //  time1 = day.ToString("00") + "/" + month.ToString("00") + "/" + year.ToString("00") + "   " + hr.ToString("00") + ":" + min.ToString("00")+ ":" + sec.ToString("00");
            return time1;
        }
        string kwmdrtc = "000000000000";
        private void button1_Click(object sender, EventArgs e)
        {
            mtlist = new string[0];
            repat = false;
            con = new OleDbConnection(ConnectionString);
          //  if (comboBox3.SelectedIndex == 0)
                if (serialnumber != "")
            {
                chart1.Series[0].IsVisibleInLegend = false;
                chart1.Series[1].IsVisibleInLegend = false;
                chart1.Series[2].IsVisibleInLegend = false;
                if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                {
                   // chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                    chart1.Series[0].IsVisibleInLegend = true;
                    
                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                {
                   // chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                    chart1.Series[1].IsVisibleInLegend = true;
                }
                
                if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                {
                    chart1.Series[2].IsVisibleInLegend = true;
                }
            }
            if (comboBox3.SelectedIndex == 1)
            {
                chart1.Series[0].IsVisibleInLegend = false;
                chart1.Series[1].IsVisibleInLegend = false;
                chart1.Series[2].IsVisibleInLegend = false;
                if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                {

                    chart1.Series[0].IsVisibleInLegend = true;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                {
                    chart1.Series[1].IsVisibleInLegend = true;
                }

                if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                {
                    chart1.Series[2].IsVisibleInLegend = true;
                }
                //chart1.Series[0].Name = "Current Ir";
                //chart1.Series[1].Name = "Current Iy";
                //chart1.Series[2].Name = "Current Ib";
            }
            if (comboBox3.SelectedIndex == 2)
            {
                chart1.Series[0].Name = "Kwh";
                chart1.Series[1].Name = "Kvah";
                chart1.Series[2].Name = "";
            }
            if (radioButton3.Checked==true)
            {

                string g = serialnumber.ToString();
                string mtr = "";
                ////////////////////////
               string gg = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g.Split(' ', '\r');
                //////serial no 8/////
                //   mtr = g.Substring(0, 7);
                mtr = hh[0];
                // gg = g.Substring(9, 16);
                //////////////   for sec/////////
                //   gg = g.Substring(8, 19);

                if (hh[1] != "" && hh[2] != "")
                {
                    gg = hh[1] + " " + hh[2];
                }
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
               // OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct LsDate  from LoadSurvey WHERE Indx = " + checkindbill1 + " order by [LsDate]", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string [] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["DATEONLY"].ToString();
                 //   yy = yy.Substring(0, 10).ToString();
                    if (smrtc == "" || smrtc != yy)
                    {

                        DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy", null);
                        string ggy = "01/01/2000";
                        DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy", null);
                        var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;

                        Array.Resize(ref upmt, upmt.Length + 1);
                        upmt[upmt.Length - 1] = diffInSeconds.ToString();
                         Array.Resize(ref mtlist, mtlist.Length + 1);
                         mtlist[mtlist.Length - 1] = yy;
                        smrtc = yy;
                    }
                    else
                    {

                    }
                  
                   
                }
              
                con.Close();

                checklength = new string[0];
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                DataTable showSessiondt1 = new DataTable();
                string g1 = serialnumber;
             
                string mtr1 = "";
                ////////////////////////
                string gg1 = "";
             hh = new string[0];
                ar = new string[1] { " " };
              
                hh = g.Split(' ', '\r');
               
                mtr1 = hh[0];
               
                if (hh[1] != "" && hh[2] != "")
                {
                    gg1 = hh[1] + " " + hh[2];
                }
                string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string checkindbill2 = (cmd1.ExecuteScalar().ToString());

                string mtrsr = mtlist[0].ToString();

                string query2 = "Select [Index] from LoadSuervay where  [DATEONLY] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + mtrsr + "' ", con);
              
                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
              
                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };
              
                chart1.Visible = true;
                label2.Visible = true;
                button2.Visible = true;
                button3.Visible = true;
                int j = 0;
                // int gg = 0;
                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {
                    if (j < 12)
                    {
                        string stt = showSessiondt1.Rows[i][0].ToString().Substring(11,5).ToString();
                  
                        string kwh = showSessiondt1.Rows[i][1].ToString();
                        string kvah = showSessiondt1.Rows[i][2].ToString();
                        string voltR = showSessiondt1.Rows[i][3].ToString();
                        string voltY = showSessiondt1.Rows[i][4].ToString();
                        string voltB = showSessiondt1.Rows[i][5].ToString();
                        string currentR = showSessiondt1.Rows[i][6].ToString();
                        string currentY = showSessiondt1.Rows[i][7].ToString();
                        string currentB = showSessiondt1.Rows[i][8].ToString();
                      
                        if (comboBox3.SelectedIndex == 1)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                            {
                                chart1.Series[0].Name = "Current Ir";
                                chart1.Series[0].Points.AddXY(stt, currentR);
                                chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                chart1.Series[0].Points[j].Label = "(" + currentR + ")";
                              
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                            {
                                chart1.Series[1].Name = "Current Iy";
                                chart1.Series[1].Points.AddXY(stt, currentY);
                                chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                            }

                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                            {
                                chart1.Series[2].Name = "Current Ib";
                                chart1.Series[2].Points.AddXY(stt, currentB);
                                chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                            }
                            
                            
                     
                            Array.Resize(ref checklength, checklength.Length + 1);
                            checklength[checklength.Length - 1] = kwh;

                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                            //  chart1.Series[1].IsXValueIndexed = true;

                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                        }
                        else if (comboBox3.SelectedIndex == 2)
                        {
                            chart1.Series[0].Points.AddXY(stt, kwh);
                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                            chart1.Series[1].Points.AddXY(stt, kvah);
                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                            //chart1.Series[2].Points.AddXY(stt, currentB);
                            //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                            Array.Resize(ref checklength, checklength.Length + 1);
                            checklength[checklength.Length - 1] = kwh;

                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                            //  chart1.Series[1].IsXValueIndexed = true;

                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                        }
                        else if (comboBox3.SelectedIndex == 0)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                            {
                                chart1.Series[0].Name = "Voltage Vr";
                                chart1.Series[0].Points.AddXY(stt, voltR);
                                chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                            {
                                chart1.Series[1].Name = "Voltage Vy";
                                chart1.Series[1].Points.AddXY(stt, voltY);
                                chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                            }
                            //  chart1.Series[2].IsVisibleInLegend = false;
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                            {
                                chart1.Series[2].Name = "Voltage Vb";
                                chart1.Series[2].Points.AddXY(stt, voltB);
                                chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                            }
                            
                           
                           
                            Array.Resize(ref checklength, checklength.Length + 1);
                            checklength[checklength.Length - 1] = kwh;

                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                            //  chart1.Series[1].IsXValueIndexed = true;

                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                        }
                        
                     
                        j++;
                        label2.Text = mtrsr;
                    }
                    else if (j > 20)
                    {

                    }

                }
                con.Close();
            }
            if (comboBox2.Text == "Monthly")
            {
                string g = comboBox1.SelectedItem.ToString();
                string mtr1 = "";
                ////////////////////////
                string gg1 = "";
               string[] hh = new string[0];
              //  ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g.Split(' ', '\r');
                //////serial no 8/////
                //   mtr = g.Substring(0, 7);
                mtr1 = hh[0];
                // gg = g.Substring(9, 16);
                //////////////   for sec/////////
                //   gg = g.Substring(8, 19);

                if (hh[2] == "" && hh[3] != "")
                {
                    gg1 = hh[1] + "  " + hh[3];
                }
                string query = "Select [Indx] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //string sql = "SELECT * FROM LoadSurvey WHERE [Indx] = " + checkindbill1 + " order by [LdsyIndex]";
                //OleDbDataAdapter tempda = new OleDbDataAdapter(sql, con);
                //DataTable tempdt = new DataTable();
                //tempda.Fill(tempdt);
                //for (int w = 0; w < tempdt.Rows.Count; w++)
                //{
                //    string g2 = tempdt.Rows[w][0].ToString();
                //    g2 = g2.Substring(3, 2);
                //    if (w == 0)
                //    {
                //        Array.Resize(ref MArray, MArray.Length + 1);
                //        MArray[MArray.Length - 1] = g2;
                //    }
                //    else if (MArray[MArray.Length - 1] != g2)
                //    {
                //        Array.Resize(ref MArray, MArray.Length + 1);
                //        MArray[MArray.Length - 1] = g2;
                //    }
                //}
                //for (int r = 0; r < MArray.Length; r++)
                //{
                //    string MFGUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(Int32.Parse(MArray[r]));
                //    comboBox3.Items.Add(MFGUpdate);
                //}

                OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct LsDate  from LoadSurvey WHERE Indx = " + checkindbill1 + " and [Para6]='" + comboBox3.Text + "'", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                foreach (DataRow row in showSessiondt.Rows)
                {


                    Array.Resize(ref mtlist, mtlist.Length + 1);
                    mtlist[mtlist.Length - 1] = row["LsDate"].ToString();

                }
                con.Close();

                checklength = new string[0];
                chart1.Series[0].Points.Clear();
                DataTable showSessiondt1 = new DataTable();
             

                string mtrsr = mtlist[0].ToString();
                //  string query = "Select [Indx] from LoadSurvey where [Indx] = '" + checkindbill2 + "' ";
                //    con.Open();
                //    OleDbCommand cmd = new OleDbCommand(query, con);
                //   string checkindbill1 = (cmd.ExecuteScalar().ToString());
                con.Open();
                string query2 = "Select [Indx] from LoadSurvey where  [LsDate] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());
                //  if (checkindbill12 == checkindbill2)
                // {
                showSession = new OleDbDataAdapter("select  StartTime, EndTime ,[Para1],[Para2],[Para3] from LoadSurvey WHERE Indx = " + checkindbill1 + " AND [LsDate] = '" + mtrsr + "' ", con);
                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
                //  }
                // int[] yValues = { 10, 25, 100 }; // Here y values is related to display three month values
                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };
                //          chart1.Series[0].Points.DataBindXY(xValues, yValues);
                chart1.Visible = true;
                label2.Visible = true;
                button2.Visible = true;
              //  button3.Visible = true;
                int j = 0;
                // int gg = 0;
                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {
                    if (j < 12)
                    {
                        string st = showSessiondt1.Rows[i][1].ToString();
                        string kwh = showSessiondt1.Rows[i][2].ToString();
                        string volt = showSessiondt1.Rows[i][3].ToString();
                        string current = showSessiondt1.Rows[i][4].ToString();
                        chart1.Series[0].Points.AddXY(st, kwh);
                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                        chart1.Series[0].Points[j].Label = "(" + current + ")";
                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;
                        //chart1.Series[1].Points.AddXY(st, volt);
                        // chart1.Series[1].Points.AddXY(date, gn1);
                        //  chart1.ChartAreas[0].AxisX.Minimum = 0;
                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.Series[0]["PixelPointWidth"] = "5";
                        j++;
                        label2.Text = mtrsr;
                    }
                    else if (j > 20)
                    {

                    }

                }
                con.Close();
            }
        }
        string mtrrtc, mtrrtc1, cmmtr;
        private void LoadSurveyGraph_Load(object sender, EventArgs e)
        {
            radioButton1.Checked = true;
            //con = new OleDbConnection(ConnectionString);
            //string query = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            //DataTable dt = new DataTable();
            //OleDbDataAdapter da = new OleDbDataAdapter(query, con);
            //da.Fill(dt);
            //for (int i = 0; i < dt.Rows.Count; i++)
            //{
            //    mtrrtc = dt.Rows[i][0].ToString();
            //    mtrrtc1 = dt.Rows[i][1].ToString();
            //    cmmtr = mtrrtc + " " + mtrrtc1;
            //    comboBox1.Items.Add(cmmtr);

            //    // listBox3.Items.Add(dt.Rows[i][0]);
            //    if (comboBox1.Items.Count > 0)
            //        comboBox1.SelectedIndex = 0;
            //}
        }
        bool back = false;
        Int32 mtl = 0;
        bool repat = false;
        private void button2_Click(object sender, EventArgs e)
        {
            // chart1.Series[0].Points.Clear();
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat==false)
            {
                string g1 = comboBox1.SelectedItem.ToString();
                string mtr1 = "";
                ////////////////////////
                string gg1 = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g1.Split(' ', '\r');
                //////serial no 8/////
                //   mtr = g.Substring(0, 7);
                mtr1 = hh[0];
                // gg = g.Substring(9, 16);
                //////////////   for sec/////////
                //   gg = g.Substring(8, 19);

                if (hh[1] != "" && hh[2] != "")
                {
                    gg1 = hh[1] + " " + hh[2];
                }
                string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string checkindbill2 = (cmd1.ExecuteScalar().ToString());
                int t = chart1.Series[0].Points.Count;

                string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();
              //  string h = chart1.Series[0].Points[0].AxisLabel.ToString();
                int index = Array.IndexOf(mtlist, label2.Text);
                mtl = index;
                string g = mtlist[mtl].ToString();
                //  string g = comboBox1.SelectedItem.ToString();
                //  string mtr = g.Substring(0, 8);
                //////////////////////
                // string gg = g.Substring(9, 16);
                label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from LoadSuervay_ch where  [DATEONLY] = '" + g + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());
                //  if (checkindbill12 == checkindbill2)
                // {
              //  OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)] from LoadSuervay_ch WHERE Index = " + checkindbill2 + "AND [DATEONLY] = '" + g + "' ", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay_ch WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + g + "' ", con);
              
                showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                int indxx = 0;
                for (int i = 0; i < showSessiondt.Rows.Count; i++)
                {
                    if (showSessiondt.Rows[i][0].ToString().Substring(11,5) == h)
                    {
                        indxx = i;
                    }
                }
              if (h == "18:00"&&mtl+1==mtlist.Length)
                //    if ( mtl + 1 == mtlist.Length)
                {
                   // int hhe = mtl;
                    repat = true;

                }
                //  }
                // int[] yValues = { 10, 25, 100 }; // Here y values is related to display three month values
                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };
                //          chart1.Series[0].Points.DataBindXY(xValues, yValues);
               
                int j = 0;
                int last = 0;
                int all = 0;
                if (showSessiondt.Rows.Count > 12 && indxx + 1 < showSessiondt.Rows.Count)
                {
                    //
                    // int f = checklength.Length;
                    int f = 0;
                   
                    if (f < 48)
                    {
                       
                        all = indxx + 1;
                        if (last == 0 && showSessiondt.Rows.Count - all >= 12)
                        {
                            for (int i = all; i < all + 12; i++)
                            {
                                if (j < 24)
                                {
                                   
                                    string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                    //    string st = showSessiondt1.Rows[i][1].ToString();
                                    string kwh = showSessiondt.Rows[i][1].ToString();
                                    string kvah = showSessiondt.Rows[i][2].ToString();
                                    string voltR = showSessiondt.Rows[i][3].ToString();
                                    string voltY = showSessiondt.Rows[i][4].ToString();
                                    string voltB = showSessiondt.Rows[i][5].ToString();
                                    string currentR = showSessiondt.Rows[i][6].ToString();
                                    string currentY = showSessiondt.Rows[i][7].ToString();
                                    string currentB = showSessiondt.Rows[i][8].ToString();
                                    if (comboBox3.SelectedIndex == 1)
                                    {
                                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                        {
                                            chart1.Series[0].Name = "Current Ir";
                                            chart1.Series[0].Points.AddXY(stt, currentR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                        {
                                            chart1.Series[1].Name = "Current Iy";
                                            chart1.Series[1].Points.AddXY(stt, currentY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                        }

                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                        {
                                            chart1.Series[2].Name = "Current Ib";
                                            chart1.Series[2].Points.AddXY(stt, currentB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                    }
                                    else if (comboBox3.SelectedIndex == 2)
                                    {
                                        chart1.Series[0].Points.AddXY(stt, kwh);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                        chart1.Series[1].Points.AddXY(stt, kvah);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                        //chart1.Series[2].Points.AddXY(stt, currentB);
                                        //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                    }
                                    else if (comboBox3.SelectedIndex == 0)
                                    {
                                        if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                        {
                                            chart1.Series[0].Name = "Voltage Vr";
                                            chart1.Series[0].Points.AddXY(stt, voltR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                        {
                                            chart1.Series[1].Name = "Voltage Vy";
                                            chart1.Series[1].Points.AddXY(stt, voltY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                        }
                                        //  chart1.Series[2].IsVisibleInLegend = false;
                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                        {
                                            chart1.Series[2].Name = "Voltage Vb";
                                            chart1.Series[2].Points.AddXY(stt, voltB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                        }
                                        
                                       
                                      
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                    }
                                    if (back == false)
                                    {
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;
                                    }
                                    j++;
                                }
                            }
                        }
                        else
                        {
                            /////
                            //  int r = showSessiondt.Rows.Count - 12;
                            // for (int i = showSessiondt.Rows.Count - r + 1; i < showSessiondt.Rows.Count; i++)
                            for (int i = all; i < showSessiondt.Rows.Count; i++)
                            {
                                if (j < 24)
                                {
                                    string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                  
                                    string kwh = showSessiondt.Rows[i][1].ToString();
                                    string kvah = showSessiondt.Rows[i][2].ToString();
                                    string voltR = showSessiondt.Rows[i][3].ToString();
                                    string voltY = showSessiondt.Rows[i][4].ToString();
                                    string voltB = showSessiondt.Rows[i][5].ToString();
                                    string currentR = showSessiondt.Rows[i][6].ToString();
                                    string currentY = showSessiondt.Rows[i][7].ToString();
                                    string currentB = showSessiondt.Rows[i][8].ToString();
                                    if (comboBox3.SelectedIndex == 1)
                                    {
                                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                        {
                                            chart1.Series[0].Name = "Current Ir";
                                            chart1.Series[0].Points.AddXY(stt, currentR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                        {
                                            chart1.Series[1].Name = "Current Iy";
                                            chart1.Series[1].Points.AddXY(stt, currentY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                        }

                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                        {
                                            chart1.Series[2].Name = "Current Ib";
                                            chart1.Series[2].Points.AddXY(stt, currentB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                    }
                                          else if (comboBox3.SelectedIndex == 2)
                                    {
                                        chart1.Series[0].Points.AddXY(stt, kwh);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                        chart1.Series[1].Points.AddXY(stt, kvah);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                        //chart1.Series[2].Points.AddXY(stt, currentB);
                                        //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                    }

                                    else if (comboBox3.SelectedIndex == 0)
                                    {
                                        if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                        {
                                            chart1.Series[0].Name = "Voltage Vr";
                                            chart1.Series[0].Points.AddXY(stt, voltR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                        {
                                            chart1.Series[1].Name = "Voltage Vy";
                                            chart1.Series[1].Points.AddXY(stt, voltY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                        }
                                        //  chart1.Series[2].IsVisibleInLegend = false;
                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                        {
                                            chart1.Series[2].Name = "Voltage Vb";
                                            chart1.Series[2].Points.AddXY(stt, voltB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                    }
                                 
                                    j++;
                                }
                            }
                            
                        }
                    }
                    else
                    {

                        for (int i = f - 12; i < f; i++)
                        {
                            if (j < 24)
                            {
                                string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                               
                                string kwh = showSessiondt.Rows[i][1].ToString();
                                string kvah = showSessiondt.Rows[i][2].ToString();
                                string voltR = showSessiondt.Rows[i][3].ToString();
                                string voltY = showSessiondt.Rows[i][4].ToString();
                                string voltB = showSessiondt.Rows[i][5].ToString();
                                string currentR = showSessiondt.Rows[i][6].ToString();
                                string currentY = showSessiondt.Rows[i][7].ToString();
                                string currentB = showSessiondt.Rows[i][8].ToString();
                                if (comboBox3.SelectedIndex == 1)
                                {
                                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                    {
                                        chart1.Series[0].Name = "Current Ir";
                                        chart1.Series[0].Points.AddXY(stt, currentR);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                    {
                                        chart1.Series[1].Name = "Current Iy";
                                        chart1.Series[1].Points.AddXY(stt, currentY);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                    }

                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                    {
                                        chart1.Series[2].Name = "Current Ib";
                                        chart1.Series[2].Points.AddXY(stt, currentB);
                                        chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                    }
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                }
                                else if (comboBox3.SelectedIndex == 2)
                                {
                                    chart1.Series[0].Points.AddXY(stt, kwh);
                                    chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                    chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                    chart1.Series[1].Points.AddXY(stt, kvah);
                                    chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                    chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                    //chart1.Series[2].Points.AddXY(stt, currentB);
                                    //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                    //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                }

                                else if (comboBox3.SelectedIndex == 0)
                                {
                                    if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                    {
                                        chart1.Series[0].Name = "Voltage Vr";
                                        chart1.Series[0].Points.AddXY(stt, voltR);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                    {
                                        chart1.Series[1].Name = "Voltage Vy";
                                        chart1.Series[1].Points.AddXY(stt, voltY);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                    }
                                    //  chart1.Series[2].IsVisibleInLegend = false;
                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                    {
                                        chart1.Series[2].Name = "Voltage Vb";
                                        chart1.Series[2].Points.AddXY(stt, voltB);
                                        chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                    }
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                }
                               
                                Array.Resize(ref checklength, checklength.Length + 1);
                                checklength[checklength.Length - 1] = kwh;
                             
                               
                             
                                j++;
                            }
                        }
                        MessageBox.Show(" There is no more loadsurvey Data");
                    }
                }
                else
                {
                    if (indxx + 1 >=showSessiondt.Rows.Count)
                    {
                        //  MessageBox.Show(" There is no more loadsurvey Data");
                        g1 = comboBox1.SelectedItem.ToString();
                       mtr1 = "";
                        ////////////////////////
                         gg1 = "";
                         hh = new string[0];
                      //  string[] ar = new string[1] { " " };
                        // string hj = "12456789  01/01/17 17:15:20";
                        hh = g1.Split(' ', '\r');
                        //////serial no 8/////
                        //   mtr = g.Substring(0, 7);
                        mtr1 = hh[0];
                        // gg = g.Substring(9, 16);
                        //////////////   for sec/////////
                        //   gg = g.Substring(8, 19);

                        if (hh[1] != "" && hh[2] != "")
                        {
                            gg1 = hh[1] + " " + hh[2];
                        };
                        query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                        //   con.Open();
                        cmd1 = new OleDbCommand(query1, con);
                        checkindbill2 = (cmd1.ExecuteScalar().ToString());
                        //  int t = chart1.Series[0].Points.Count;

                        //  string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();
                        mtl = mtl + 1;
                        if (mtl < mtlist.Length)
                        {
                            g = mtlist[mtl].ToString();
                            //  string g = comboBox1.SelectedItem.ToString();
                            //  string mtr = g.Substring(0, 8);
                            //////////////////////
                            label2.Text = g;
                            // string gg = g.Substring(9, 16);
                            showSessiondt = new DataTable();
                            query2 = "Select [Index] from LoadSuervay_ch where  [DATEONLY] = '" + g + "' ";
                            //    con.Open();
                            cmd2 = new OleDbCommand(query2, con);
                            checkindbill12 = (cmd2.ExecuteScalar().ToString());
                            //  if (checkindbill12 == checkindbill2)
                            // {
                            showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay_ch WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + g + "' ", con);

                            showSessiondt = new DataTable();
                            showSession.Fill(showSessiondt);
                            if (showSessiondt.Rows.Count > 12)
                            {
                                for (int i = 0; i < 12; i++)
                                {
                                    if (j < 24)
                                    {
                                        string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                        //    string st = showSessiondt1.Rows[i][1].ToString();
                                        string kwh = showSessiondt.Rows[i][1].ToString();
                                        string kvah = showSessiondt.Rows[i][2].ToString();
                                        string voltR = showSessiondt.Rows[i][3].ToString();
                                        string voltY = showSessiondt.Rows[i][4].ToString();
                                        string voltB = showSessiondt.Rows[i][5].ToString();
                                        string currentR = showSessiondt.Rows[i][6].ToString();
                                        string currentY = showSessiondt.Rows[i][7].ToString();
                                        string currentB = showSessiondt.Rows[i][8].ToString();
                                        if (comboBox3.SelectedIndex == 1)
                                        {
                                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                            {
                                                chart1.Series[0].Name = "Current Ir";
                                                chart1.Series[0].Points.AddXY(stt, currentR);
                                                chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                            }
                                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                            {
                                                chart1.Series[1].Name = "Current Iy";
                                                chart1.Series[1].Points.AddXY(stt, currentY);
                                                chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                            }

                                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                            {
                                                chart1.Series[2].Name = "Current Ib";
                                                chart1.Series[2].Points.AddXY(stt, currentB);
                                                chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                            }
                                            Array.Resize(ref checklength, checklength.Length + 1);
                                            checklength[checklength.Length - 1] = kwh;

                                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                            //  chart1.Series[1].IsXValueIndexed = true;

                                            chart1.Series[0].ChartArea = "ChartArea1";
                                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                        }
                                        else if (comboBox3.SelectedIndex == 2)
                                        {
                                            chart1.Series[0].Points.AddXY(stt, kwh);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                            chart1.Series[1].Points.AddXY(stt, kvah);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                            //chart1.Series[2].Points.AddXY(stt, currentB);
                                            //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                            Array.Resize(ref checklength, checklength.Length + 1);
                                            checklength[checklength.Length - 1] = kwh;

                                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                            //  chart1.Series[1].IsXValueIndexed = true;

                                            chart1.Series[0].ChartArea = "ChartArea1";
                                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                        }

                                        else if (comboBox3.SelectedIndex == 0)
                                        {
                                            if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                            {
                                                chart1.Series[0].Name = "Voltage Vr";
                                                chart1.Series[0].Points.AddXY(stt, voltR);
                                                chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                            }
                                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                            {
                                                chart1.Series[1].Name = "Voltage Vy";
                                                chart1.Series[1].Points.AddXY(stt, voltY);
                                                chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                            }
                                            //  chart1.Series[2].IsVisibleInLegend = false;
                                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                            {
                                                chart1.Series[2].Name = "Voltage Vb";
                                                chart1.Series[2].Points.AddXY(stt, voltB);
                                                chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                            }
                                            Array.Resize(ref checklength, checklength.Length + 1);
                                            checklength[checklength.Length - 1] = kwh;

                                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                            //  chart1.Series[1].IsXValueIndexed = true;

                                            chart1.Series[0].ChartArea = "ChartArea1";
                                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                        }

                                        if (back == false)
                                        {
                                            Array.Resize(ref checklength, checklength.Length + 1);
                                            checklength[checklength.Length - 1] = kwh;
                                        }



                                        j++;
                                    }
                                }
                            }
                            else
                            {
                                for (int i = 0; i <= showSessiondt.Rows.Count - 1; i++)
                                {
                                    if (j < 24)
                                    {
                                        string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                        //    string st = showSessiondt1.Rows[i][1].ToString();
                                        string kwh = showSessiondt.Rows[i][1].ToString();
                                        string kvah = showSessiondt.Rows[i][2].ToString();
                                        string voltR = showSessiondt.Rows[i][3].ToString();
                                        string voltY = showSessiondt.Rows[i][4].ToString();
                                        string voltB = showSessiondt.Rows[i][5].ToString();
                                        string currentR = showSessiondt.Rows[i][6].ToString();
                                        string currentY = showSessiondt.Rows[i][7].ToString();
                                        string currentB = showSessiondt.Rows[i][8].ToString();
                                        if (comboBox3.SelectedIndex == 1)
                                        {
                                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                            {
                                                chart1.Series[0].Name = "Current Ir";
                                                chart1.Series[0].Points.AddXY(stt, currentR);
                                                chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                            }
                                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                            {
                                                chart1.Series[1].Name = "Current Iy";
                                                chart1.Series[1].Points.AddXY(stt, currentY);
                                                chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                            }

                                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                            {
                                                chart1.Series[2].Name = "Current Ib";
                                                chart1.Series[2].Points.AddXY(stt, currentB);
                                                chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                            }
                                            Array.Resize(ref checklength, checklength.Length + 1);
                                            checklength[checklength.Length - 1] = kwh;

                                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                            //  chart1.Series[1].IsXValueIndexed = true;

                                            chart1.Series[0].ChartArea = "ChartArea1";
                                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                        }
                                        else if (comboBox3.SelectedIndex == 2)
                                        {
                                            chart1.Series[0].Points.AddXY(stt, kwh);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                            chart1.Series[1].Points.AddXY(stt, kvah);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                            //chart1.Series[2].Points.AddXY(stt, currentB);
                                            //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                            Array.Resize(ref checklength, checklength.Length + 1);
                                            checklength[checklength.Length - 1] = kwh;

                                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                            //  chart1.Series[1].IsXValueIndexed = true;

                                            chart1.Series[0].ChartArea = "ChartArea1";
                                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                        }

                                        else if (comboBox3.SelectedIndex == 0)
                                        {
                                            if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                            {
                                                chart1.Series[0].Name = "Voltage Vr";
                                                chart1.Series[0].Points.AddXY(stt, voltR);
                                                chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                            }
                                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                            {
                                                chart1.Series[1].Name = "Voltage Vy";
                                                chart1.Series[1].Points.AddXY(stt, voltY);
                                                chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                            }
                                            //  chart1.Series[2].IsVisibleInLegend = false;
                                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                            {
                                                chart1.Series[2].Name = "Voltage Vb";
                                                chart1.Series[2].Points.AddXY(stt, voltB);
                                                chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                                chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                            }
                                            Array.Resize(ref checklength, checklength.Length + 1);
                                            checklength[checklength.Length - 1] = kwh;

                                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                            //  chart1.Series[1].IsXValueIndexed = true;

                                            chart1.Series[0].ChartArea = "ChartArea1";
                                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                        }

                                        if (back == false)
                                        {
                                            Array.Resize(ref checklength, checklength.Length + 1);
                                            checklength[checklength.Length - 1] = kwh;
                                        }



                                        j++;
                                    }
                                }
                            }
                        }
                        else
                        {
                            MessageBox.Show("There is no LoadSurvey Data");
                        }
                    }
                    else
                    {
                        for (int i = 0; i < showSessiondt.Rows.Count; i++)
                        {
                            if (j < 24)
                            {
                                string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                //    string st = showSessiondt1.Rows[i][1].ToString();
                                string kwh = showSessiondt.Rows[i][1].ToString();
                                string kvah = showSessiondt.Rows[i][2].ToString();
                                string voltR = showSessiondt.Rows[i][3].ToString();
                                string voltY = showSessiondt.Rows[i][4].ToString();
                                string voltB = showSessiondt.Rows[i][5].ToString();
                                string currentR = showSessiondt.Rows[i][6].ToString();
                                string currentY = showSessiondt.Rows[i][7].ToString();
                                string currentB = showSessiondt.Rows[i][8].ToString();
                                if (comboBox3.SelectedIndex == 1)
                                {
                                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                    {
                                        chart1.Series[0].Name = "Current Ir";
                                        chart1.Series[0].Points.AddXY(stt, currentR);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                    {
                                        chart1.Series[1].Name = "Current Iy";
                                        chart1.Series[1].Points.AddXY(stt, currentY);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                    }

                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                    {
                                        chart1.Series[2].Name = "Current Ib";
                                        chart1.Series[2].Points.AddXY(stt, currentB);
                                        chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                    }
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                }
                                else if (comboBox3.SelectedIndex == 2)
                                {
                                    chart1.Series[0].Points.AddXY(stt, kwh);
                                    chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                    chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                    chart1.Series[1].Points.AddXY(stt, kvah);
                                    chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                    chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                    //chart1.Series[2].Points.AddXY(stt, currentB);
                                    //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                    //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                }

                                else if (comboBox3.SelectedIndex == 0)
                                {
                                    if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                    {
                                        chart1.Series[0].Name = "Voltage Vr";
                                        chart1.Series[0].Points.AddXY(stt, voltR);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                    {
                                        chart1.Series[1].Name = "Voltage Vy";
                                        chart1.Series[1].Points.AddXY(stt, voltY);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                    }
                                    //  chart1.Series[2].IsVisibleInLegend = false;
                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                    {
                                        chart1.Series[2].Name = "Voltage Vb";
                                        chart1.Series[2].Points.AddXY(stt, voltB);
                                        chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                    }
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                }
                              
                               
                            
                                j++;
                            }
                        }
                    }
                    //MessageBox.Show(" There is no more loadsurvey Data");
                }
                back = false;
                con.Close();
            }
            else
            {
                MessageBox.Show(" There is no more loadsurvey Data");
            }

        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (mtl >= 0 || mtl < mtlist.Length)
            {
                string g1 = comboBox1.SelectedItem.ToString();
                string mtr1 = "";
                ////////////////////////
                string gg1 = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g1.Split(' ', '\r');
                //////serial no 8/////
                //   mtr = g.Substring(0, 7);
                mtr1 = hh[0];
                // gg = g.Substring(9, 16);
                //////////////   for sec/////////
                //   gg = g.Substring(8, 19);
                if (hh[1] != "" && hh[2] != "")
                {
                    gg1 = hh[1] + " " + hh[2];
                }
                string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string checkindbill2 = (cmd1.ExecuteScalar().ToString());
                int t = chart1.Series[0].Points.Count;

             //   string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();
                string h = chart1.Series[0].Points[0].AxisLabel.ToString();
                int index = Array.IndexOf(mtlist, label2.Text);
                string g = mtlist[mtl].ToString();
                //  string g = comboBox1.SelectedItem.ToString();
                //  string mtr = g.Substring(0, 8);
                //////////////////////
                // string gg = g.Substring(9, 16);
                label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from LoadSuervay_ch where  [DATEONLY] = '" + g + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());
                //  if (checkindbill12 == checkindbill2)
                // {
              //  OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)] from LoadSuervay_ch WHERE Index = " + checkindbill2 + "AND [DATEONLY] = '" + g + "' ", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay_ch WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + g + "' ", con);
              
                showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                int indxx = 0;
                for (int i = 0; i < showSessiondt.Rows.Count; i++)
                {
                    if (showSessiondt.Rows[i][0].ToString().Substring(11, 5) == h)
                    {
                        indxx = i;
                    }
                }

                //  }
                // int[] yValues = { 10, 25, 100 }; // Here y values is related to display three month values
                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };
                //          chart1.Series[0].Points.DataBindXY(xValues, yValues);

                int j = 0;
                int last = 0;
                int all = 0;
                int chc = 0;
                if (showSessiondt.Rows.Count > 12 && indxx + 1 <= showSessiondt.Rows.Count && indxx != 0 && indxx != 0)
                {
                    //
                    // int f = checklength.Length;
                    int f = 0;
                    //if (back == true)
                    //{
                    //    f = f - 12;
                    //}
                    if (f < 48)
                    {
                    
                        all = indxx;
                       // if (last == 0 && showSessiondt.Rows.Count - all >= 12)
                            if (last == 0 && showSessiondt.Rows.Count > all)
                        {
                            //for (int i = all-23; i < all-11; i++)
                                for (int i = all - 12; i < all; i++)
                            {
                                if (j < 24)
                                {
                                    //i = 12;

                                    string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                  
                                    string kwh = showSessiondt.Rows[i][1].ToString();
                                    string kvah = showSessiondt.Rows[i][2].ToString();
                                    string voltR = showSessiondt.Rows[i][3].ToString();
                                    string voltY = showSessiondt.Rows[i][4].ToString();
                                    string voltB = showSessiondt.Rows[i][5].ToString();
                                    string currentR = showSessiondt.Rows[i][6].ToString();
                                    string currentY = showSessiondt.Rows[i][7].ToString();
                                    string currentB = showSessiondt.Rows[i][8].ToString();
                                    if (comboBox3.SelectedIndex == 1)
                                    {
                                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                        {
                                            chart1.Series[0].Name = "Current Ir";
                                            chart1.Series[0].Points.AddXY(stt, currentR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                        {
                                            chart1.Series[1].Name = "Current Iy";
                                            chart1.Series[1].Points.AddXY(stt, currentY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                        }

                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                        {
                                            chart1.Series[2].Name = "Current Ib";
                                            chart1.Series[2].Points.AddXY(stt, currentB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                    }
                                    else if (comboBox3.SelectedIndex == 2)
                                    {
                                        chart1.Series[0].Points.AddXY(stt, kwh);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                        chart1.Series[1].Points.AddXY(stt, kvah);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                        //chart1.Series[2].Points.AddXY(stt, currentB);
                                        //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                    }

                                    else if (comboBox3.SelectedIndex == 0)
                                    {
                                        if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                        {
                                            chart1.Series[0].Name = "Voltage Vr";
                                            chart1.Series[0].Points.AddXY(stt, voltR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                        {
                                            chart1.Series[1].Name = "Voltage Vy";
                                            chart1.Series[1].Points.AddXY(stt, voltY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                        }
                                        //  chart1.Series[2].IsVisibleInLegend = false;
                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                        {
                                            chart1.Series[2].Name = "Voltage Vb";
                                            chart1.Series[2].Points.AddXY(stt, voltB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                        }
                                        //chart1.Series[0].Points.AddXY(stt, voltR);
                                        //chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                        //chart1.Series[1].Points.AddXY(stt, voltY);
                                        //chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                        //chart1.Series[2].Points.AddXY(stt, voltB);
                                        //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                    }
                                    if (back == false)
                                    {
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;
                                    }

                                 
                                    j++;
                                }
                            }
                        }
                        else
                        {
                            /////
                            //  int r = showSessiondt.Rows.Count - 12;
                            // for (int i = showSessiondt.Rows.Count - r + 1; i < showSessiondt.Rows.Count; i++)
                            for (int i = all - 22; i <= all - 11; i++)
                            {
                                if (j < 24)
                                {
                                    //i = 12;

                                    string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                    //    string st = showSessiondt1.Rows[i][1].ToString();
                                    string kwh = showSessiondt.Rows[i][1].ToString();
                                    string kvah = showSessiondt.Rows[i][2].ToString();
                                    string voltR = showSessiondt.Rows[i][3].ToString();
                                    string voltY = showSessiondt.Rows[i][4].ToString();
                                    string voltB = showSessiondt.Rows[i][5].ToString();
                                    string currentR = showSessiondt.Rows[i][6].ToString();
                                    string currentY = showSessiondt.Rows[i][7].ToString();
                                    string currentB = showSessiondt.Rows[i][8].ToString();
                                    if (comboBox3.SelectedIndex == 1)
                                    {
                                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                        {
                                            chart1.Series[0].Name = "Current Ir";
                                            chart1.Series[0].Points.AddXY(stt, currentR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                        {
                                            chart1.Series[1].Name = "Current Iy";
                                            chart1.Series[1].Points.AddXY(stt, currentY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                        }

                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                        {
                                            chart1.Series[2].Name = "Current Ib";
                                            chart1.Series[2].Points.AddXY(stt, currentB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                    }
                                    else if (comboBox3.SelectedIndex == 2)
                                    {
                                        chart1.Series[0].Points.AddXY(stt, kwh);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                        chart1.Series[1].Points.AddXY(stt, kvah);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                        //chart1.Series[2].Points.AddXY(stt, currentB);
                                        //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                    }

                                    else if (comboBox3.SelectedIndex == 0)
                                    {
                                        if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                        {
                                            chart1.Series[0].Name = "Voltage Vr";
                                            chart1.Series[0].Points.AddXY(stt, voltR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                        {
                                            chart1.Series[1].Name = "Voltage Vy";
                                            chart1.Series[1].Points.AddXY(stt, voltY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                        }
                                        //  chart1.Series[2].IsVisibleInLegend = false;
                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                        {
                                            chart1.Series[2].Name = "Voltage Vb";
                                            chart1.Series[2].Points.AddXY(stt, voltB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                    }
                                  
                                  
                                
                                    j++;
                                }
                            }
                            /////
                            // MessageBox.Show(" There is no more loadsurvey Data");
                        }
                    }
                    else
                    {

                        for (int i = f - 12; i < f; i++)
                        {
                            if (j < 24)
                            {
                                //i = 12;

                                string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                //    string st = showSessiondt1.Rows[i][1].ToString();
                                string kwh = showSessiondt.Rows[i][1].ToString();
                                string kvah = showSessiondt.Rows[i][2].ToString();
                                string voltR = showSessiondt.Rows[i][3].ToString();
                                string voltY = showSessiondt.Rows[i][4].ToString();
                                string voltB = showSessiondt.Rows[i][5].ToString();
                                string currentR = showSessiondt.Rows[i][6].ToString();
                                string currentY = showSessiondt.Rows[i][7].ToString();
                                string currentB = showSessiondt.Rows[i][8].ToString();
                                if (comboBox3.SelectedIndex == 1)
                                {
                                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                    {
                                        chart1.Series[0].Name = "Current Ir";
                                        chart1.Series[0].Points.AddXY(stt, currentR);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                    {
                                        chart1.Series[1].Name = "Current Iy";
                                        chart1.Series[1].Points.AddXY(stt, currentY);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                    }

                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                    {
                                        chart1.Series[2].Name = "Current Ib";
                                        chart1.Series[2].Points.AddXY(stt, currentB);
                                        chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                    }
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                }
                                else if (comboBox3.SelectedIndex == 2)
                                {
                                    chart1.Series[0].Points.AddXY(stt, kwh);
                                    chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                    chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                    chart1.Series[1].Points.AddXY(stt, kvah);
                                    chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                    chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                    //chart1.Series[2].Points.AddXY(stt, currentB);
                                    //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                    //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                }

                                else if (comboBox3.SelectedIndex == 0)
                                {
                                    if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                    {
                                        chart1.Series[0].Name = "Voltage Vr";
                                        chart1.Series[0].Points.AddXY(stt, voltR);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                    {
                                        chart1.Series[1].Name = "Voltage Vy";
                                        chart1.Series[1].Points.AddXY(stt, voltY);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                    }
                                    //  chart1.Series[2].IsVisibleInLegend = false;
                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                    {
                                        chart1.Series[2].Name = "Voltage Vb";
                                        chart1.Series[2].Points.AddXY(stt, voltB);
                                        chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                    }
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                }
                              

                                chart1.ChartAreas[0].AxisX.Interval = 1; 
 

                                chart1.Series[0].ChartArea = "ChartArea1";
                            
                                j++;
                            }
                        }
                        MessageBox.Show(" There is no more loadsurvey Data");
                        chart1.Visible = false;
                        label2.Visible = false;
                    }
                }
                else
                {
                    if (indxx + 1 <= showSessiondt.Rows.Count)
                    {
                        //  MessageBox.Show(" There is no more loadsurvey Data");
                        g1 = comboBox1.SelectedItem.ToString();
                         mtr1 = "";
                        ////////////////////////
                     gg1 = "";
                        hh = new string[0];
                       
                        // string hj = "12456789  01/01/17 17:15:20";
                        hh = g1.Split(' ', '\r');
                        //////serial no 8/////
                        //   mtr = g.Substring(0, 7);
                        mtr1 = hh[0];
                        // gg = g.Substring(9, 16);
                        //////////////   for sec/////////
                        //   gg = g.Substring(8, 19);

                        if (hh[1] != "" && hh[2] != "")
                        {
                            gg1 = hh[1] + " " + hh[2];
                        }
                        query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                        //   con.Open();
                        cmd1 = new OleDbCommand(query1, con);
                        checkindbill2 = (cmd1.ExecuteScalar().ToString());
                        //  int t = chart1.Series[0].Points.Count;

                        //  string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();
                        mtl = mtl - 1;
                        if(mtl>=0)
                        {
                        g = mtlist[mtl].ToString();
                        //  string g = comboBox1.SelectedItem.ToString();
                        //  string mtr = g.Substring(0, 8);
                        //////////////////////
                        label2.Text = g;
                        // string gg = g.Substring(9, 16);
                        showSessiondt = new DataTable();
                        query2 = "Select [Index] from LoadSuervay_ch where  [DATEONLY] = '" + g + "' ";
                        //    con.Open();
                        cmd2 = new OleDbCommand(query2, con);
                        checkindbill12 = (cmd2.ExecuteScalar().ToString());
                        //  if (checkindbill12 == checkindbill2)
                        // {
                        //showSession = new OleDbDataAdapter("select  StartTime, EndTime ,[Para1],[Para2],[Para3] from LoadSurvey_ch WHERE Indx = " + checkindbill2 + "AND [DATEONLY] = '" + g + "' ", con);
                        //showSessiondt = new DataTable();
                        showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay_ch WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + g + "' ", con);
              
                            showSessiondt = new DataTable();
                        showSession.Fill(showSessiondt);
                        if (showSessiondt.Rows.Count > 12)
                        {
                            if (showSessiondt.Rows.Count <= 47)
                            {
                                chc = showSessiondt.Rows.Count - 11;
                            }
                            if (showSessiondt.Rows.Count == 48)
                            {
                                chc = showSessiondt.Rows.Count - 12;
                            }
                            for (int i = chc; i < showSessiondt.Rows.Count; i++)
                            {
                                if (j < 24)
                                {

                                    string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                    //    string st = showSessiondt1.Rows[i][1].ToString();
                                    string kwh = showSessiondt.Rows[i][1].ToString();
                                    string kvah = showSessiondt.Rows[i][2].ToString();
                                    string voltR = showSessiondt.Rows[i][3].ToString();
                                    string voltY = showSessiondt.Rows[i][4].ToString();
                                    string voltB = showSessiondt.Rows[i][5].ToString();
                                    string currentR = showSessiondt.Rows[i][6].ToString();
                                    string currentY = showSessiondt.Rows[i][7].ToString();
                                    string currentB = showSessiondt.Rows[i][8].ToString();
                                    if (comboBox3.SelectedIndex == 1)
                                    {
                                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                        {
                                            chart1.Series[0].Name = "Current Ir";
                                            chart1.Series[0].Points.AddXY(stt, currentR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                        {
                                            chart1.Series[1].Name = "Current Iy";
                                            chart1.Series[1].Points.AddXY(stt, currentY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                        }

                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                        {
                                            chart1.Series[2].Name = "Current Ib";
                                            chart1.Series[2].Points.AddXY(stt, currentB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                    }
                                    else if (comboBox3.SelectedIndex == 2)
                                    {
                                        chart1.Series[0].Points.AddXY(stt, kwh);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                        chart1.Series[1].Points.AddXY(stt, kvah);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                        //chart1.Series[2].Points.AddXY(stt, currentB);
                                        //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                    }

                                    else if (comboBox3.SelectedIndex == 0)
                                    {
                                        if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                        {
                                            chart1.Series[0].Name = "Voltage Vr";
                                            chart1.Series[0].Points.AddXY(stt, voltR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                        {
                                            chart1.Series[1].Name = "Voltage Vy";
                                            chart1.Series[1].Points.AddXY(stt, voltY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                        }
                                        //  chart1.Series[2].IsVisibleInLegend = false;
                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                        {
                                            chart1.Series[2].Name = "Voltage Vb";
                                            chart1.Series[2].Points.AddXY(stt, voltB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                    }
                                    if (back == false)
                                    {
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;
                                    }

                                  
                             
                                    j++;
                                }
                            }
                        }

                        else
                        {
                            for (int i = 0; i <= showSessiondt.Rows.Count - 1; i++)
                            {
                                if (j < 24)
                                {
                                    //i = 12;
                                    string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                    //    string st = showSessiondt1.Rows[i][1].ToString();
                                    string kwh = showSessiondt.Rows[i][1].ToString();
                                    string kvah = showSessiondt.Rows[i][2].ToString();
                                    string voltR = showSessiondt.Rows[i][3].ToString();
                                    string voltY = showSessiondt.Rows[i][4].ToString();
                                    string voltB = showSessiondt.Rows[i][5].ToString();
                                    string currentR = showSessiondt.Rows[i][6].ToString();
                                    string currentY = showSessiondt.Rows[i][7].ToString();
                                    string currentB = showSessiondt.Rows[i][8].ToString();
                                    if (comboBox3.SelectedIndex == 1)
                                    {
                                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                        {
                                            chart1.Series[0].Name = "Current Ir";
                                            chart1.Series[0].Points.AddXY(stt, currentR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                        {
                                            chart1.Series[1].Name = "Current Iy";
                                            chart1.Series[1].Points.AddXY(stt, currentY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                        }

                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                        {
                                            chart1.Series[2].Name = "Current Ib";
                                            chart1.Series[2].Points.AddXY(stt, currentB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                    }
                                    else if (comboBox3.SelectedIndex == 2)
                                    {
                                        chart1.Series[0].Points.AddXY(stt, kwh);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                        chart1.Series[1].Points.AddXY(stt, kvah);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                        //chart1.Series[2].Points.AddXY(stt, currentB);
                                        //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                    }

                                    else if (comboBox3.SelectedIndex == 0)
                                    {
                                        if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                        {
                                            chart1.Series[0].Name = "Voltage Vr";
                                            chart1.Series[0].Points.AddXY(stt, voltR);
                                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                        {
                                            chart1.Series[1].Name = "Voltage Vy";
                                            chart1.Series[1].Points.AddXY(stt, voltY);
                                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                        }
                                        //  chart1.Series[2].IsVisibleInLegend = false;
                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                        {
                                            chart1.Series[2].Name = "Voltage Vb";
                                            chart1.Series[2].Points.AddXY(stt, voltB);
                                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                            chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                        }
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;

                                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                        //  chart1.Series[1].IsXValueIndexed = true;

                                        chart1.Series[0].ChartArea = "ChartArea1";
                                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                    }
                                    if (back == false)
                                    {
                                        Array.Resize(ref checklength, checklength.Length + 1);
                                        checklength[checklength.Length - 1] = kwh;
                                    }

                                   
                                
                                    j++;
                                }
                            }
                        }
                    }
                    else
                    {
                          MessageBox.Show(" There is no more loadsurvey Data");
                          mtl = 0;
                          chart1.Visible = false;
                          label2.Visible = false;
                    }
                    }
                    else
                    {
                        for (int i = 0; i < showSessiondt.Rows.Count; i++)
                        {
                            if (j < 24)
                            {

                                string stt = showSessiondt.Rows[i][0].ToString().Substring(11, 5).ToString();
                                //    string st = showSessiondt1.Rows[i][1].ToString();
                                string kwh = showSessiondt.Rows[i][1].ToString();
                                string kvah = showSessiondt.Rows[i][2].ToString();
                                string voltR = showSessiondt.Rows[i][3].ToString();
                                string voltY = showSessiondt.Rows[i][4].ToString();
                                string voltB = showSessiondt.Rows[i][5].ToString();
                                string currentR = showSessiondt.Rows[i][6].ToString();
                                string currentY = showSessiondt.Rows[i][7].ToString();
                                string currentB = showSessiondt.Rows[i][8].ToString();
                                if (comboBox3.SelectedIndex == 1)
                                {
                                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                    {
                                        chart1.Series[0].Name = "Current Ir";
                                        chart1.Series[0].Points.AddXY(stt, currentR);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                    {
                                        chart1.Series[1].Name = "Current Iy";
                                        chart1.Series[1].Points.AddXY(stt, currentY);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                                    }

                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                    {
                                        chart1.Series[2].Name = "Current Ib";
                                        chart1.Series[2].Points.AddXY(stt, currentB);
                                        chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                    }
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                                }
                                else if (comboBox3.SelectedIndex == 2)
                                {
                                    chart1.Series[0].Points.AddXY(stt, kwh);
                                    chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                    chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                                    chart1.Series[1].Points.AddXY(stt, kvah);
                                    chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                    chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                                    //chart1.Series[2].Points.AddXY(stt, currentB);
                                    //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                    //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                                }

                                else if (comboBox3.SelectedIndex == 0)
                                {
                                    if (checkBox1.Checked = true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                    {
                                        chart1.Series[0].Name = "Voltage Vr";
                                        chart1.Series[0].Points.AddXY(stt, voltR);
                                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                    {
                                        chart1.Series[1].Name = "Voltage Vy";
                                        chart1.Series[1].Points.AddXY(stt, voltY);
                                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                                    }
                                    //  chart1.Series[2].IsVisibleInLegend = false;
                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                    {
                                        chart1.Series[2].Name = "Voltage Vb";
                                        chart1.Series[2].Points.AddXY(stt, voltB);
                                        chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                                        chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                                    }
                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                                    //  chart1.Series[1].IsXValueIndexed = true;

                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                                }
                              
                             
                           
                                j++;
                            }
                        }
                    }
                   
                }
                back = false;
                con.Close();
            }
            else
            {
                MessageBox.Show(" There is no more loadsurvey Data");
            }
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox2.SelectedItem == "Daily")
            {
              //  label4.Visible = false;
               // comboBox3.Visible = false;
            }
            else if (comboBox2.SelectedItem == "Monthly")
            {
                label4.Text = "Select Month";
                label4.Visible = true;
                comboBox3.Visible = true;
                comboBox3.Items.Clear();
                string g = comboBox1.SelectedItem.ToString();
                string mtr = "";
                ////////////////////////
                string gg = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g.Split(' ', '\r');
                //////serial no 8/////
                //   mtr = g.Substring(0, 7);
                mtr = hh[0];
                // gg = g.Substring(9, 16);
                //////////////   for sec/////////
                //   gg = g.Substring(8, 19);

                if (hh[2] == "" && hh[3] != "")
                {
                    gg = hh[1] + "  " + hh[3];
                }
                string query = "Select [Indx] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct Para6  from LoadSurvey WHERE Indx = " + checkindbill1 + "", con);
                //DataTable showSessiondt = new DataTable();
                //showSession.Fill(showSessiondt);
                DataTable dd = new DataTable();
                string sql = "SELECT * FROM LoadSurvey WHERE [Indx] = " + checkindbill1 + " order by [LdsyIndex]";
                OleDbDataAdapter tempda = new OleDbDataAdapter(sql, con);
                DataTable tempdt = new DataTable();
                tempda.Fill(tempdt);
                for (int w = 0; w < tempdt.Rows.Count; w++)
                {
                    string g2 = tempdt.Rows[w][0].ToString();
                    g2 = g2.Substring(3, 2);
                    if (w == 0)
                    {
                        Array.Resize(ref MArray, MArray.Length + 1);
                        MArray[MArray.Length - 1] = g2;
                    }
                    else if (MArray[MArray.Length - 1] != g2)
                    {
                        Array.Resize(ref MArray, MArray.Length + 1);
                        MArray[MArray.Length - 1] = g2;
                    }
                }
                for (int r = 0; r < MArray.Length; r++)
                {
                    string MFGUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(Int32.Parse(MArray[r]));
                    comboBox3.Items.Add(MFGUpdate);
                }
                con.Close();
            }
        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox3.SelectedIndex == 0)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = true;
                checkBox1.Text = "1.0.32.27.0.255 (V-RN)";
                checkBox2.Text = "1.0.52.27.0.255 (V-YN)";
                checkBox3.Text = "1.0.72.27.0.255 (V-BN)";
            }
            if (comboBox3.SelectedIndex == 1)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = true;
                checkBox1.Text = "1.0.31.27.0.255 (I-R)";
                checkBox2.Text = "1.0.51.27.0.255 (I-Y)";
                checkBox3.Text = "1.0.71.27.0.255 (I-B)";
            }
            if (comboBox3.SelectedIndex == 2)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = true;
                checkBox4.Visible = true;
                checkBox1.Text = "1.0.1.8.0.255 (kWh)(I)";
                checkBox2.Text = "1.0.9.8.0.255 (kVAh)(I)";
                checkBox3.Text = "1.0.5.29.0.255 Kvarhlag(I)";
                checkBox4.Text = "1.0.8.29.0.255 Kvarhlead(I)";
            }
            if (comboBox3.SelectedIndex == 3)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = true;
                checkBox4.Visible = true;
                checkBox1.Text = "1.0.2.8.0.255 (kWh)(E)";
                checkBox2.Text = "1.0.10.8.0.255 (kVAh)(E)";
                checkBox3.Text = "1.0.7.29.0.255 Kvarhlag(E)";
                checkBox4.Text = "1.0.6.29.0.255 Kvarhlead(E)";
            }
            if (comboBox3.SelectedIndex == 4)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = false;
                checkBox4.Visible = false;
                checkBox1.Text = "Demand kW(I)";
                checkBox2.Text = "Demand Kva(I)";
               
            }
            if (comboBox3.SelectedIndex == 5)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = false;
                checkBox4.Visible = false;
                checkBox1.Text = "Demand kW(E)";
                checkBox2.Text = "Demand Kva(E)";

            }
            if (comboBox3.SelectedIndex == 6)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = true;
                checkBox1.Text = "1.0.33.27.0.255 (Pf-R)";
                checkBox2.Text = "1.0.53.27.0.255 (Pf-Y)";
                checkBox3.Text = "1.0.73.27.0.255 (Pf-B)";
            }
        }

        private void chart1_Move(object sender, EventArgs e)
        {
           // string gg = chart1.Series[0].Points.ToString();
        }

        private void chart1_CursorPositionChanged(object sender, System.Windows.Forms.DataVisualization.Charting.CursorEventArgs e)
        {
            string gg = chart1.Series[0].Points.ToString();
        }

        private void button4_Click(object sender, EventArgs e)
        {
            mtlist = new string[0];
            repat = false;
            if (comboBox3.SelectedIndex == 1)
            {
                chart1.Series[0].Name = "Current Ir";
                chart1.Series[1].Name = "Current Iy";
                chart1.Series[2].Name = "Current Ib";
            }
            if (comboBox3.SelectedIndex == 0)
            {
                chart1.Series[0].Name = "Voltage Vr";
                chart1.Series[1].Name = "Voltage Vy";
              //  chart1.Series[2].IsVisibleInLegend = false;
                chart1.Series[2].Name = "Voltage Vb";
            }
            if (comboBox3.SelectedIndex == 2)
            {
                chart1.Series[0].Name = "Kwh";
                chart1.Series[1].Name = "Kvah";
                chart1.Series[2].Name = "";
            }
            if (comboBox2.Text == "Daily")
            {
                string g = comboBox1.SelectedItem.ToString();
                string mtr = "";
                ////////////////////////
                string gg = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g.Split(' ', '\r');
                //////serial no 8/////
                //   mtr = g.Substring(0, 7);
                mtr = hh[0];
                // gg = g.Substring(9, 16);
                //////////////   for sec/////////
                //   gg = g.Substring(8, 19);

                if (hh[1] != "" && hh[2] != "")
                {
                    gg = hh[1] + " " + hh[2];
                }
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                // OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct LsDate  from LoadSurvey WHERE Indx = " + checkindbill1 + " order by [LsDate]", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay_ch WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string[] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["DATEONLY"].ToString();
                    //   yy = yy.Substring(0, 10).ToString();
                    if (smrtc == "" || smrtc != yy)
                    {

                        DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy", null);
                        string ggy = "01/01/2000";
                        DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy", null);
                        var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;

                        Array.Resize(ref upmt, upmt.Length + 1);
                        upmt[upmt.Length - 1] = diffInSeconds.ToString();
                        Array.Resize(ref mtlist, mtlist.Length + 1);
                        mtlist[mtlist.Length - 1] = yy;
                        smrtc = yy;
                    }
                    else
                    {

                    }


                }

                con.Close();

                checklength = new string[0];
                chart1.Series[0].Points.Clear();
                DataTable showSessiondt1 = new DataTable();
                string g1 = comboBox1.SelectedItem.ToString();

                string mtr1 = "";
                ////////////////////////
                string gg1 = "";
                hh = new string[0];
                ar = new string[1] { " " };

                hh = g.Split(' ', '\r');

                mtr1 = hh[0];

                if (hh[1] != "" && hh[2] != "")
                {
                    gg1 = hh[1] + " " + hh[2];
                }
                string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string checkindbill2 = (cmd1.ExecuteScalar().ToString());

                string mtrsr = mtlist[0].ToString();

                string query2 = "Select [Index] from LoadSuervay_ch where  [DATEONLY] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay_ch WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + mtrsr + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);

                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                chart1.Visible = true;
                label2.Visible = true;
                button2.Visible = true;
              //  button3.Visible = true;
                int j = 0;
                // int gg = 0;
                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {
                    if (j < 12)
                    {
                        string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();

                        string kwh = showSessiondt1.Rows[i][1].ToString();
                        string kvah = showSessiondt1.Rows[i][2].ToString();
                        string voltR = showSessiondt1.Rows[i][3].ToString();
                        string voltY = showSessiondt1.Rows[i][4].ToString();
                        string voltB = showSessiondt1.Rows[i][5].ToString();
                        string currentR = showSessiondt1.Rows[i][6].ToString();
                        string currentY = showSessiondt1.Rows[i][7].ToString();
                        string currentB = showSessiondt1.Rows[i][8].ToString();
                        if (comboBox3.SelectedIndex == 1)
                        {
                            chart1.Series[0].Points.AddXY(stt, currentR);
                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[0].Points[j].Label = "(" + currentR + ")";
                            chart1.Series[1].Points.AddXY(stt, currentY);
                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                            chart1.Series[2].Points.AddXY(stt, currentB);
                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                            Array.Resize(ref checklength, checklength.Length + 1);
                            checklength[checklength.Length - 1] = kwh;

                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                            //  chart1.Series[1].IsXValueIndexed = true;

                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                        }
                        else if (comboBox3.SelectedIndex == 2)
                        {
                            chart1.Series[0].Points.AddXY(stt, kwh);
                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                            chart1.Series[1].Points.AddXY(stt, kvah);
                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                            //chart1.Series[2].Points.AddXY(stt, currentB);
                            //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                            Array.Resize(ref checklength, checklength.Length + 1);
                            checklength[checklength.Length - 1] = kwh;

                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                            //  chart1.Series[1].IsXValueIndexed = true;

                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                        }
                        else if (comboBox3.SelectedIndex == 0)
                        {
                            //chart1.Series.Add("duck");

                            //chart1.Series["duck"].SetDefault(true);
                            //chart1.Series["duck"].Enabled = true;
                         //   mych.Visible = true;
                            chart1.Series[0].Points.AddXY(stt, voltR);
                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                            chart1.Series[1].Points.AddXY(stt, voltY);
                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                       
                           // chart1.Series[2].Points.AddXY(stt, voltB);
                            //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            //chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                            Array.Resize(ref checklength, checklength.Length + 1);
                            checklength[checklength.Length - 1] = kwh;

                            chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                            //  chart1.Series[1].IsXValueIndexed = true;

                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                        }


                        j++;
                        label2.Text = mtrsr;
                    }
                    else if (j > 20)
                    {

                    }

                }
                con.Close();
            }
            if (comboBox2.Text == "Monthly")
            {
                string g = comboBox1.SelectedItem.ToString();
                string mtr1 = "";
                ////////////////////////
                string gg1 = "";
                string[] hh = new string[0];
                //  ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g.Split(' ', '\r');
                //////serial no 8/////
                //   mtr = g.Substring(0, 7);
                mtr1 = hh[0];
                // gg = g.Substring(9, 16);
                //////////////   for sec/////////
                //   gg = g.Substring(8, 19);

                if (hh[2] == "" && hh[3] != "")
                {
                    gg1 = hh[1] + "  " + hh[3];
                }
                string query = "Select [Indx] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct LsDate  from LoadSurvey WHERE Indx = " + checkindbill1 + " and [Para6]='" + comboBox3.Text + "'", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                foreach (DataRow row in showSessiondt.Rows)
                {


                    Array.Resize(ref mtlist, mtlist.Length + 1);
                    mtlist[mtlist.Length - 1] = row["LsDate"].ToString();

                }
                con.Close();

                checklength = new string[0];
                chart1.Series[0].Points.Clear();
                DataTable showSessiondt1 = new DataTable();
                string mtrsr = mtlist[0].ToString();
                //  string query = "Select [Indx] from LoadSurvey where [Indx] = '" + checkindbill2 + "' ";
                //    con.Open();
                //    OleDbCommand cmd = new OleDbCommand(query, con);
                //   string checkindbill1 = (cmd.ExecuteScalar().ToString());
                con.Open();
                string query2 = "Select [Indx] from LoadSurvey where  [LsDate] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());
                //  if (checkindbill12 == checkindbill2)
                // {
                showSession = new OleDbDataAdapter("select  StartTime, EndTime ,[Para1],[Para2],[Para3] from LoadSurvey WHERE Indx = " + checkindbill1 + " AND [LsDate] = '" + mtrsr + "' ", con);
                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
                //  }
                // int[] yValues = { 10, 25, 100 }; // Here y values is related to display three month values
                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };
                // chart1.Series[0].Points.DataBindXY(xValues, yValues);
                chart1.Visible = true;
                label2.Visible = true;
                button2.Visible = true;
               // button3.Visible = true;
                int j = 0;
                // int gg = 0;
                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {
                    if (j < 12)
                    {
                        string st = showSessiondt1.Rows[i][1].ToString();
                        string kwh = showSessiondt1.Rows[i][2].ToString();
                        string volt = showSessiondt1.Rows[i][3].ToString();
                        string current = showSessiondt1.Rows[i][4].ToString();
                        chart1.Series[0].Points.AddXY(st, kwh);
                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                        chart1.Series[0].Points[j].Label = "(" + current + ")";
                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;
                        //chart1.Series[1].Points.AddXY(st, volt);
                        // chart1.Series[1].Points.AddXY(date, gn1);
                        //  chart1.ChartAreas[0].AxisX.Minimum = 0;
                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.Series[0]["PixelPointWidth"] = "5";
                        j++;
                        label2.Text = mtrsr;
                    }
                    else if (j > 20)
                    {

                    }

                }
                con.Close();
            }
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void radioButton2_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton2.Checked == true)
            {
                radioButton1.Checked = false;
            }
            if (radioButton1.Checked == true)
            {
                radioButton2.Checked = false;
            }
        }

        private void radioButton3_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton3.Checked == true)
            {
                radioButton4.Checked = false;
                radioButton5.Checked = false;
                radioButton6.Checked = false;
                comboBox4.Text = "";
                comboBox5.Text = "";
                comboBox6.Text = "";
                comboBox4.Items.Clear();
                comboBox5.Items.Clear();
                comboBox6.Items.Clear();
                comboBox4.Visible = false;
                dateTimePicker1.Visible = false;
                comboBox5.Visible = false;
                comboBox6.Visible = false;
               
            }
            //if(
        }

        private void radioButton4_CheckedChanged(object sender, EventArgs e)
        {
            mtlist = new string[0];
            if (radioButton4.Checked == true)
            {
                con = new OleDbConnection(ConnectionString);
                radioButton3.Checked = false;
                radioButton5.Checked = false;
                radioButton6.Checked = false;
                dateTimePicker1.Visible = false;
                comboBox5.Visible = false;
                comboBox6.Visible = false;
                comboBox4.Visible = true;
              
                comboBox5.Items.Clear();
                comboBox6.Items.Clear();
                string g = serialnumber.ToString();
                string mtr = "";
                ////////////////////////
                string gg = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g.Split(' ', '\r');
               
                mtr = hh[0];
            

                if (hh[1] != "" && hh[2] != "")
                {
                    gg = hh[1] + " " + hh[2];
                }
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                // OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct LsDate  from LoadSurvey WHERE Indx = " + checkindbill1 + " order by [LsDate]", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                con.Close();
                string[] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["DATEONLY"].ToString();
                    //   yy = yy.Substring(0, 10).ToString();
                    if (smrtc == "" || smrtc != yy ||yy!="")
                    {

                        Int64 seconds = Convert.ToInt64(yy);
                        DateTime date3, date2;
                        date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                        date2 = date2.AddSeconds(seconds);
                        string lastdate = date2.ToShortDateString();
                        lastdate = lastdate.Replace('-', '/');
                        Int32 MfgMonth = Convert.ToInt32(date2.Month.ToString());
                        Int32 MfgYear = Convert.ToInt32(date2.Year.ToString());
                        string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                      string  Mfg = MFGMonthValToUpdate+" "+ MfgYear;
                      Int32 indd = Array.IndexOf(mtlist, Mfg);
                      //  Array.Resize(ref upmt, upmt.Length + 1);
                     //   upmt[upmt.Length - 1] = diffInSeconds.ToString();
                        
                        if (indd == -1)
                        {
                            Array.Resize(ref mtlist, mtlist.Length + 1);
                            mtlist[mtlist.Length - 1] = Mfg;
                            comboBox4.Items.Add(Mfg);
                        }
                        smrtc = yy;
                    }
                    else
                    {

                    }


                }
            }
        }

        private void radioButton5_CheckedChanged(object sender, EventArgs e)
        {
            mtlist = new string[0];
            if (radioButton5.Checked == true)
            {
                con = new OleDbConnection(ConnectionString);
                con.Open();
                radioButton4.Checked = false;
                radioButton6.Checked = false;
                radioButton3.Checked = false;
                comboBox4.Items.Clear();
                comboBox4.Visible = false;
                dateTimePicker1.Visible = false;
                comboBox5.Visible = true;
                comboBox6.Visible = true;
                string g = serialnumber.ToString();
                string mtr = "";
                ////////////////////////
                string gg = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };
                // string hj = "12456789  01/01/17 17:15:20";
                hh = g.Split(' ', '\r');

                mtr = hh[0];


                if (hh[1] != "" && hh[2] != "")
                {
                    gg = hh[1] + " " + hh[2];
                }
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
               
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                // OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct LsDate  from LoadSurvey WHERE Indx = " + checkindbill1 + " order by [LsDate]", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
              
                string[] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["DATEONLY"].ToString();
                    //   yy = yy.Substring(0, 10).ToString();
                    if (smrtc == "" || smrtc != yy)
                    {

                        Int64 seconds = Convert.ToInt64(yy);
                        DateTime date3, date2;
                        date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                        date2 = date2.AddSeconds(seconds);
                        string lastdate = date2.ToShortDateString();
                        lastdate = lastdate.Replace('-', '/');
                        Int32 MfgMonth = Convert.ToInt32(date2.Month.ToString());
                        Int32 MfgYear = Convert.ToInt32(date2.Year.ToString());
                        string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                        string Mfg = MFGMonthValToUpdate+" "+ MfgYear;
                        Int32 indd = Array.IndexOf(mtlist, Mfg);
                        //  Array.Resize(ref upmt, upmt.Length + 1);
                        //   upmt[upmt.Length - 1] = diffInSeconds.ToString();

                        if (indd == -1)
                        {
                            Array.Resize(ref mtlist, mtlist.Length + 1);
                            mtlist[mtlist.Length - 1] = Mfg;
                            comboBox5.Items.Add(Mfg);
                        }
                        smrtc = yy;
                    }
                    else
                    {

                    }


                }
                if (comboBox5.Items.Count > 0)
                {
                    //comboBox6.Items.Add("Week1");
                    //comboBox6.Items.Add("Week2");
                    //comboBox6.Items.Add("Week3");
                    //comboBox6.Items.Add("Week4");
                }
                con.Close();
            }
        }
        ToolTip tt = null;
        Point tl = Point.Empty;
        Point? prevPosition = null;
        ToolTip tooltip = new ToolTip();
        //void chart1_MouseMove(object sender, MouseEventArgs e)
        //{
        //    var pos = e.Location;
        //    if (prevPosition.HasValue && pos == prevPosition.Value)
        //        return;
        //    tooltip.RemoveAll();
        //    prevPosition = pos;
        //    var results = chart1.HitTest(pos.X, pos.Y, false,
        //                                    ChartElementType.DataPoint);
        //    foreach (var result in results)
        //    {
        //        if (result.ChartElementType == ChartElementType.DataPoint)
        //        {
        //            var prop = result.Object as DataPoint;
        //            if (prop != null)
        //            {
        //                var pointXPixel = result.ChartArea.AxisX.ValueToPixelPosition(prop.XValue);
        //                var pointYPixel = result.ChartArea.AxisY.ValueToPixelPosition(prop.YValues[0]);

        //                // check if the cursor is really close to the point (2 pixels around the point)
        //                if (Math.Abs(pos.X - pointXPixel) < 2 &&
        //                    Math.Abs(pos.Y - pointYPixel) < 2)
        //                {
        //                    tooltip.Show("X=" + prop.XValue + ", Y=" + prop.YValues[0], this.chart1,
        //                                    pos.X, pos.Y - 15);
        //                }
        //            }
        //        }
        //    }
        //}
        private void chart1_MouseMove(object sender, MouseEventArgs e)
        {
            label11.Text = "";
            label12.Text = "";
            label13.Text = "";

            int coordinate = e.Y;
            if (coordinate < 0)
                coordinate = 0;
            if (coordinate > chart1.Size.Height - 1)
                coordinate = chart1.Size.Height - 1;
            int coordinateX = e.X;

            // Calculate new Y and X value from current cursor position
            double yValue = chart1.ChartAreas["ChartArea1"].AxisY.PixelPositionToValue(coordinate);
            double xValue = chart1.ChartAreas["ChartArea1"].AxisX.PixelPositionToValue(coordinateX);
            string hh = (xValue).ToString("0.00");
            string[] hhh = new string[0];
            string[] ar = new string[1] { " " };

            hhh = hh.Split('.', '\r');
            hh = hh.Substring(hh.Length - 3, 3);
            Int32 points = chart1.Series[0].Points.Count;
            if (Convert.ToInt32(hhh[0]) >= 0 && Convert.ToInt32(hhh[0]) < points)
            {
            //var pos = e.Location;
            //if (prevPosition.HasValue && pos == prevPosition.Value)
            //    return;
            //tooltip.RemoveAll();
            //prevPosition = pos;
            //var results = chart1.HitTest(pos.X, pos.Y, false,
            //                                ChartElementType.DataPoint);
            //var results = chart1.(pos.X, pos.Y, false,
            //                                ChartElementType.DataPoint);
            //foreach (var result in results)
            //{
            //    if (result.ChartElementType == ChartElementType.DataPoint)
            //    {
            //        var prop = result.Object as DataPoint;
            //        if (prop != null)
            //        {
                        int j = Convert.ToInt32(hhh[0]);
                       // int j = result.PointIndex;
                        label10.Text = chart1.Series[0].Points[j].AxisLabel.ToString();
                        label9.Text = label2.Text;
                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                        {

                            label11.Text = "(VR)-         " + chart1.Series[0].Points[j].YValues[0].ToString() + " " + "V";
                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                        {
                            label12.Text = "(VY)-        " + chart1.Series[1].Points[j].YValues[0].ToString() + " " + "V";
                        }
                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                        {
                            label13.Text = "(VB)-         " + chart1.Series[2].Points[j].YValues[0].ToString() + " " + "V";
                        }

                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                        {
                            label11.Text = "(I-R)-         " + chart1.Series[0].Points[j].YValues[0].ToString() + " " + "A";
                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                        {
                            label12.Text = "(I-Y)-          " + chart1.Series[1].Points[j].YValues[0].ToString() + " " + "A";
                        }
                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                        {
                            label13.Text = "(I-B)-          " + chart1.Series[2].Points[j].YValues[0].ToString() + " " + "A";
                        }

                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)")
                        {
                            label12.Text = "(Kwh)-          " + chart1.Series[0].Points[j].YValues[0].ToString() + " " + "";

                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)")
                        {

                            label13.Text = "(kVAh)-          " + chart1.Series[1].Points[j].YValues[0].ToString() + " " + "";
                        }
                    }
                
            
        }
            /////*******************1*******************************
            //ChartArea ca = chart1.ChartAreas[0];

            //HitTestResult result1 = chart1.HitTest(e.X, e.Y);
            //if (result1.ChartElementType == ChartElementType.DataPoint)
            //{
            //    this.Cursor = Cursors.Hand;
            //    label9.Text = chart1.Series[0].Points[result1.PointIndex].YValues[0].ToString();


            //    Axis ax = ca.AxisX;
            //    Axis ay = ca.AxisY;
            //    double x = ax.PixelPositionToValue(e.X);

            //    double y = ay.GetPosition(e.X);
            //    label10.Text = y.ToString();

            //}
            //else
            //{
            //    this.Cursor = Cursors.Default;
            //}
           //*****************2***********************
            //if (tt == null) tt = new ToolTip();

            //ChartArea ca = chart1.ChartAreas[0];

            //if (InnerPlotPositionClientRectangle(chart1, ca).Contains(e.Location))
            //{
            //    var pos = e.Location;
            //    Axis ax = ca.AxisX;
            //    Axis ay = ca.AxisY;
               
            //    double x = ax.PixelPositionToValue(pos.X);
            //    double y = ay.PixelPositionToValue(e.Y);
             
            //    string s = DateTime.FromOADate(x).ToShortDateString();
            //    if (e.Location != tl)
            //        tt.SetToolTip(chart1, string.Format("X={0} ; {1:0.00}", x, y));
            //    tl = e.Location;
            //}
            //else tt.Hide(chart1);
            //////***********************3*******************
          //  tt = new ToolTip();
          //  HitTestResult result = chart1.HitTest(e.X, e.Y);
        
          //if (result.ChartElementType == ChartElementType.DataPoint)
          //  {
          //      label9.Text = label2.Text;
          //     label10.Text = chart1.Series[0].Points[result.PointIndex].AxisLabel.ToString();
          //      if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
          //      {
                   
          //          label11.Text = chart1.Series[0].Points[result.PointIndex].YValues[0].ToString() + " " + "V";
          //      }
          //      if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
          //      {
          //          label12.Text = chart1.Series[1].Points[result.PointIndex].YValues[0].ToString() + " " + "V";
          //      }
          //      if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
          //      {
          //          label13.Text = chart1.Series[2].Points[result.PointIndex].YValues[0].ToString() + " " + "V";
          //      }

          //      if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
          //      {
          //          label11.Text = chart1.Series[0].Points[result.PointIndex].YValues[0].ToString() + " " + "A";
          //      }
          //      if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
          //      {
          //          label12.Text = chart1.Series[1].Points[result.PointIndex].YValues[0].ToString() + " " + "A";
          //      }
          //      if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
          //      {
          //          label13.Text = chart1.Series[2].Points[result.PointIndex].YValues[0].ToString() + " " + "A";
          //      }
          //    //  tt.SetToolTip(chart1, string.Format("X={0} ; Z={1}", label9.Text, label10.Text));
          //      //   tl = e.Location;
          //      //label9.Text = chart1.Series[2].Points[result.PointIndex].AxisLabel.ToString();   //this line is not right,i dont konw why,other is ok...
          //      //label10.Text = chart1.Series[0].Points[result.PointIndex].AxisLabel.ToString();
          //      //label11.Text = chart1.Series[1].Points[result.PointIndex].AxisLabel.ToString();
          //      //label12.Text = chart1.Series[2].Points[result.PointIndex].AxisLabel.ToString();

          //  }
          //  else
          //  {
          //      label9.Text = "";
          //      label10.Text = "";
          //      label11.Text = "";
          //      label12.Text = "";
          //      label13.Text = "";
          //  }
    //  }
        RectangleF ChartAreaClientRectangle(Chart chart, ChartArea ca)
        {
            RectangleF rf = ca.Position.ToRectangleF();
            float pw = chart.ClientSize.Width / 100f;
            float ph = chart.ClientSize.Height / 100f;
            return new RectangleF(pw * rf.X, ph * rf.Y, pw * rf.Width, ph * rf.Height);
        }
        RectangleF InnerPlotPositionClientRectangle(Chart chart, ChartArea ca)
        {
            RectangleF rf1 = ca.InnerPlotPosition.ToRectangleF();
            RectangleF rf2 = ChartAreaClientRectangle(chart, ca);
            float pw = rf2.Width / 100f;
            float ph = rf2.Height / 100f;
            return new RectangleF(rf2.X + pw * rf1.X, rf2.Y + ph * rf1.Y, pw * rf1.Width, ph * rf1.Height);
        }
        private void button5_Click(object sender, EventArgs e)
        {
            //if (!checkBox1.Checked && !checkBox2.Checked && !checkBox3.Checked && !checkBox4.Checked)
            //{
                label2.Text = "Date";

                mtlist = new string[0];
                repat = false;
                con = new OleDbConnection(ConnectionString);
                if (comboBox3.SelectedIndex == 0 && serialnumber != "")
                {
                    label4.Visible = true;
                    label4.Text = "Load Survey Voltage Graph";
                    chart1.Series[0].IsVisibleInLegend = false;
                    chart1.Series[1].IsVisibleInLegend = false;
                    chart1.Series[2].IsVisibleInLegend = false;
                    ChartArea ca = chart1.ChartAreas[0];
                    ca.AxisY.Title = "Voltage";
                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.Red;
                        }
                        else
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.Red;
                        }

                    }
                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Yellow;
                        }
                        else
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Yellow;
                        }
                    }

                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[2].IsVisibleInLegend = true;
                            chart1.Series[2].Color = Color.Blue;
                        }
                        else
                        {
                            chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[2].IsVisibleInLegend = true;
                            chart1.Series[2].Color = Color.Blue;
                        }

                    }
                }
                if (comboBox3.SelectedIndex == 1)
                {
                    label4.Visible = true;
                    label4.Text = "Load Survey Current Graph";
                    chart1.Series[0].IsVisibleInLegend = false;
                    chart1.Series[1].IsVisibleInLegend = false;
                    chart1.Series[2].IsVisibleInLegend = false;
                    ChartArea ca = chart1.ChartAreas[0];
                    ca.AxisY.Title = "Current";
                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.Red;
                        }
                        else
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.Red;
                        }

                    }
                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Yellow;
                        }
                        else
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Yellow;
                        }

                    }

                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[2].IsVisibleInLegend = true;
                            chart1.Series[2].Color = Color.Blue;
                        }
                        else
                        {
                            chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[2].IsVisibleInLegend = true;
                            chart1.Series[2].Color = Color.Blue;
                        }
                    }

                }

                if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                {
                    label4.Visible = true;
                    label4.Text = "Load Survey Energy Graph";
                    chart1.Series[0].IsVisibleInLegend = false;
                    chart1.Series[1].IsVisibleInLegend = false;
                    chart1.Series[2].IsVisibleInLegend = false;
                    ChartArea ca = chart1.ChartAreas[0];
                    ca.AxisY.Title = "Energy";
                    if ((checkBox1.Checked == true && checkBox1.Text == "1.0.1.29.0.255 (kWh)(I)") || checkBox1.Checked == true && checkBox1.Text == "1.0.2.29.0.255 (kWh)(E)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.SlateGray;
                        }
                        else
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.SlateGray;
                        }

                    }
                    if ((checkBox2.Checked == true && checkBox2.Text == "1.0.9.29.0.255 (kVAh)(I)") || checkBox2.Checked == true && checkBox2.Text == "1.0.10.29.0.255 (kVAh)(E)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Tan;
                        }
                        else
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Tan;
                        }

                    }
                    if ((checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)") || checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[2].IsVisibleInLegend = true;
                            chart1.Series[2].Color = Color.CornflowerBlue;
                        }
                        else
                        {
                            chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[2].IsVisibleInLegend = true;
                            chart1.Series[2].Color = Color.CornflowerBlue;
                        }

                    }
                    if ((checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)") || checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[3].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[3].IsVisibleInLegend = true;
                            chart1.Series[3].Color = Color.DarkBlue;
                        }
                        else
                        {
                            chart1.Series[3].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[3].IsVisibleInLegend = true;
                            chart1.Series[3].Color = Color.DarkBlue;
                        }

                    }
                }
                if (comboBox3.SelectedIndex == 4 || comboBox3.SelectedIndex == 5)
                {
                    label4.Visible = true;
                    label4.Text = "Load Survey Demand Graph";
                    chart1.Series[0].IsVisibleInLegend = false;
                    chart1.Series[1].IsVisibleInLegend = false;
                    chart1.Series[2].IsVisibleInLegend = false;
                    ChartArea ca = chart1.ChartAreas[0];
                    ca.AxisY.Title = "Demand";
                    if ((checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)") || checkBox1.Checked == true && checkBox1.Text == "Demand Kva(I)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.SlateGray;
                        }
                        else
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.SlateGray;
                        }

                    }
                    if ((checkBox2.Checked == true && checkBox2.Text == "Demand kW(E)") || checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Tan;
                        }
                        else
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Tan;
                        }

                    }


                }
                ////daily////
                if (radioButton3.Checked == true)
                {

                    string g = serialnumber.ToString();
                    string mtr = "";

                    string gg = "";
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[1] != "" && hh[2] != "")
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    con.Open();
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                    OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + " ORDER BY [DATEONLY] DESC", con);

                    DataTable showSessiondt = new DataTable();
                    showSession.Fill(showSessiondt);
                    string[] upmt = new string[0];
                    string smrtc = "";
                    foreach (DataRow row in showSessiondt.Rows)
                    {
                        string yy = row["DATEONLY"].ToString();

                        if ((smrtc == "" || smrtc != yy) && yy != "")
                        {
                            Array.Resize(ref mtlist, mtlist.Length + 1);
                            mtlist[mtlist.Length - 1] = yy;
                            smrtc = yy;
                        }
                        else
                        {

                        }


                    }

                    con.Close();

                    checklength = new string[0];
                    chart1.Series[0].Points.Clear();
                    chart1.Series[1].Points.Clear();
                    chart1.Series[2].Points.Clear();
                    DataTable showSessiondt1 = new DataTable();
                    string g1 = serialnumber;

                    string mtr1 = "";
                    ////////////////////////
                    string gg1 = "";
                    hh = new string[0];
                    ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr1 = hh[0];

                    if (hh[1] != "" && hh[2] != "")
                    {
                        gg1 = hh[1] + " " + hh[2];
                    }
                    string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                    con.Open();
                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string checkindbill2 = (cmd1.ExecuteScalar().ToString());

                    string mtrsr = mtlist[0].ToString();
                    string query2 = "Select [Index] from LoadSuervay where  [DATEONLY] = " + mtrsr + " ";

                    OleDbCommand cmd2 = new OleDbCommand(query2, con);
                    string checkindbill12 = (cmd2.ExecuteScalar().ToString());


                    //  showSession = new OleDbDataAdapter("select  (RTC),(BlockKwh),(BlockKvah),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlag),(BlockenergyKvarhlead) from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = " + mtrsr + " ", con);
                    showSession = new OleDbDataAdapter("select  (RTC),(BlockKwhI),(BlockKwhE),(BlockKvahI),(BlockKvahE),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlagI),(BlockenergyKvarhleadI),(BlockenergyKvarhleadE),(BlockenergyKvarhlagE),(kWI),(kWE),(KvaI),(KvaE) from LoadSuervay WHERE [Index] = " + checkindbill2 + " AND [DATEONLY] = " + mtrsr + " ", con);

                    showSessiondt1 = new DataTable();
                    showSession.Fill(showSessiondt1);

                    string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                    chart1.Visible = true;
                    label2.Visible = true;
                    button2.Visible = true;
                    // button3.Visible = true;
                    int j = 0;

                    for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                    {
                        string stt = showSessiondt1.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(11, 5).ToString();
                        string date = showSessiondt1.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0, 10).ToString();
                        string kwhI = showSessiondt1.Rows[i]["BlockKwhI"].ToString();
                        string kwhE = showSessiondt1.Rows[i]["BlockKwhE"].ToString();
                        string kvahI = showSessiondt1.Rows[i]["BlockKvahI"].ToString();
                        string kvahE = showSessiondt1.Rows[i]["BlockKvahE"].ToString();
                        string voltR = showSessiondt1.Rows[i]["AvgVOLTAGEVr"].ToString();
                        string voltY = showSessiondt1.Rows[i]["AvgVOLTAGEVy"].ToString();
                        string voltB = showSessiondt1.Rows[i]["AvgVOLTAGEVb"].ToString();
                        string currentR = showSessiondt1.Rows[i]["AvgCURRENTIr"].ToString();
                        string currentY = showSessiondt1.Rows[i]["AvgCURRENTIy"].ToString();
                        string currentB = showSessiondt1.Rows[i]["AvgCURRENTIb"].ToString();
                        string kvarhlagI = showSessiondt1.Rows[i]["BlockenergyKvarhlagI"].ToString();
                        string kvarhlagE = showSessiondt1.Rows[i]["BlockenergyKvarhlagE"].ToString();
                        string kvarhleadI = showSessiondt1.Rows[i]["BlockenergyKvarhleadI"].ToString();
                        string kvarhleadE = showSessiondt1.Rows[i]["BlockenergyKvarhleadE"].ToString();
                        string kwI = showSessiondt1.Rows[i]["kWI"].ToString();
                        string kwE = showSessiondt1.Rows[i]["kWE"].ToString();
                        string kvaI = showSessiondt1.Rows[i]["KvaI"].ToString();
                        string kvaE = showSessiondt1.Rows[i]["KvaE"].ToString();
                        if (comboBox3.SelectedIndex == 1)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                            {
                                chart1.Series[0].Name = "Current Ir";
                                chart1.Series[0].Points.AddXY(stt, currentR);



                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                            {
                                chart1.Series[1].Name = "Current Iy";
                                chart1.Series[1].Points.AddXY(stt, currentY);

                            }

                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                            {
                                chart1.Series[2].Name = "Current Ib";
                                chart1.Series[2].Points.AddXY(stt, currentB);

                            }


                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                        }

                        else if (comboBox3.SelectedIndex == 0)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                            {
                                chart1.Series[0].Name = "Voltage Vr";

                                chart1.Series[0].Points.AddXY(stt, voltR);


                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                            {
                                chart1.Series[1].Name = "Voltage Vy";

                                chart1.Series[1].Points.AddXY(stt, voltY);


                            }

                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                            {
                                chart1.Series[2].Name = "Voltage Vb";

                                chart1.Series[2].Points.AddXY(stt, voltB);


                            }


                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 4)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)")
                            {
                                chart1.Series[0].Name = "Demand kW(I)";

                                chart1.Series[0].Points.AddXY(stt, kwI);


                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(I)")
                            {
                                chart1.Series[1].Name = "Demand Kva(I)";

                                chart1.Series[1].Points.AddXY(stt, kvaI);


                            }

                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 5)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(E)")
                            {
                                chart1.Series[0].Name = "Demand kW(E)";

                                chart1.Series[0].Points.AddXY(stt, kwE);


                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                            {
                                chart1.Series[1].Name = "Demand Kva(E)";

                                chart1.Series[1].Points.AddXY(stt, kvaE);


                            }

                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                            {
                                chart1.Series[0].Name = "Energy (kWh)";

                                chart1.Series[0].Points.AddXY(stt, kwhI);

                            }
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[0].Name = "Energy (kWh)";

                                chart1.Series[0].Points.AddXY(stt, kwhE);
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                            {
                                chart1.Series[1].Name = "Energy (kVAh)";

                                chart1.Series[1].Points.AddXY(stt, kvahI);

                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[1].Name = "Energy (kVAh)";

                                chart1.Series[1].Points.AddXY(stt, kvahE);

                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)")
                            {
                                chart1.Series[2].Name = "Energy (Kvarhlag)";

                                chart1.Series[2].Points.AddXY(stt, kvarhlagI);

                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                            {
                                chart1.Series[2].Name = "Energy (Kvarhlag)";

                                chart1.Series[2].Points.AddXY(stt, kvarhlagE);

                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)")
                            {
                                chart1.Series[3].Name = "Energy (Kvarhlead)";

                                chart1.Series[3].Points.AddXY(stt, kvarhlagI);

                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                            {
                                chart1.Series[3].Name = "Energy (Kvarhlead)";

                                chart1.Series[3].Points.AddXY(stt, kvarhlagE);

                            }
                            chart1.ChartAreas[0].AxisX.Interval = 1;


                            chart1.Series[0].ChartArea = "ChartArea1";

                        }


                        Int64 seconds = Convert.ToInt64(mtrsr);
                        DateTime date3, date2;
                        date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                        date2 = date2.AddSeconds(seconds);
                        string lastdate = date2.ToShortDateString();
                        lastdate = lastdate.Replace('-', '/');
                        // label2.Text = mtrsr;
                        label2.Text = lastdate;


                    }
                    con.Close();
                }
                ////datewise///
                else if (radioButton6.Checked == true)
                {

                    string g = serialnumber.ToString();
                    string mtr = "";

                    string gg = "";
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[1] != "" && hh[2] != "")
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                    label2.Text = dateTimePicker1.Value.ToShortDateString();
                    TimeSpan tt = new DateTime(Convert.ToInt32(label2.Text.Substring(6, 4)), Convert.ToInt32(label2.Text.Substring(3, 2)), Convert.ToInt32(label2.Text.Substring(0, 2)), 0, 0, 0) - new DateTime(2000, 1, 1, 0, 0, 0);
                    Int32 seconds = (Int32)(tt.TotalSeconds);

                    DateTime date3, date2;
                    date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                    date2 = date2.AddSeconds(seconds);
                    string lastdate = date2.ToShortDateString();
                    lastdate = lastdate.Replace('-', '/');

                    label2.Text = lastdate;
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    con.Open();
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());

                    OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + " AND [DATEONLY] = " + seconds + "", con);

                    DataTable showSessiondt = new DataTable();
                    showSession.Fill(showSessiondt);
                    string[] upmt = new string[0];
                    string smrtc = "";
                    foreach (DataRow row in showSessiondt.Rows)
                    {
                        string yy = row["DATEONLY"].ToString();

                        if ((smrtc == "" || smrtc != yy) && yy != "")
                        {
                            Array.Resize(ref mtlist, mtlist.Length + 1);
                            mtlist[mtlist.Length - 1] = yy;
                            smrtc = yy;
                        }
                        else
                        {

                        }


                    }

                    con.Close();

                    checklength = new string[0];
                    chart1.Series[0].Points.Clear();
                    chart1.Series[1].Points.Clear();
                    chart1.Series[2].Points.Clear();
                    DataTable showSessiondt1 = new DataTable();
                    string g1 = serialnumber;

                    string mtr1 = "";

                    string gg1 = "";
                    hh = new string[0];
                    ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr1 = hh[0];

                    if (hh[1] != "" && hh[2] != "")
                    {
                        gg1 = hh[1] + " " + hh[2];
                    }
                    string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                    con.Open();
                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string checkindbill2 = (cmd1.ExecuteScalar().ToString());

                    string mtrsr = mtlist[0].ToString();
                    string query2 = "Select [Index] from LoadSuervay where  [DATEONLY] = " + mtrsr + " ";

                    OleDbCommand cmd2 = new OleDbCommand(query2, con);
                    string checkindbill12 = (cmd2.ExecuteScalar().ToString());


                    showSession = new OleDbDataAdapter("select  (RTC),(BlockKwhI),(BlockKwhE),(BlockKvahI),(BlockKvahE),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlagI),(BlockenergyKvarhleadI),(BlockenergyKvarhlagE),(BlockenergyKvarhleadE),(kWI),(kWE),(KvaI),(KvaE) from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = " + mtrsr + " ", con);

                    showSessiondt1 = new DataTable();
                    showSession.Fill(showSessiondt1);

                    string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                    chart1.Visible = true;
                    label2.Visible = true;
                    button2.Visible = true;
                    //  button3.Visible = true;
                    int j = 0;

                    for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                    {

                        string stt = showSessiondt1.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(11, 5).ToString();
                        string date = showSessiondt1.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0, 10).ToString();
                        string kwhI = showSessiondt1.Rows[i]["BlockKwhI"].ToString();
                        string kwhE = showSessiondt1.Rows[i]["BlockKwhE"].ToString();
                        string kvahI = showSessiondt1.Rows[i]["BlockKvahI"].ToString();
                        string kvahE = showSessiondt1.Rows[i]["BlockKvahE"].ToString();
                        string voltR = showSessiondt1.Rows[i]["AvgVOLTAGEVr"].ToString();
                        string voltY = showSessiondt1.Rows[i]["AvgVOLTAGEVy"].ToString();
                        string voltB = showSessiondt1.Rows[i]["AvgVOLTAGEVb"].ToString();
                        string currentR = showSessiondt1.Rows[i]["AvgCURRENTIr"].ToString();
                        string currentY = showSessiondt1.Rows[i]["AvgCURRENTIy"].ToString();
                        string currentB = showSessiondt1.Rows[i]["AvgCURRENTIb"].ToString();
                        string kvarhlagI = showSessiondt1.Rows[i]["BlockenergyKvarhlagI"].ToString();
                        string kvarhlagE = showSessiondt1.Rows[i]["BlockenergyKvarhlagE"].ToString();
                        string kvarhleadI = showSessiondt1.Rows[i]["BlockenergyKvarhleadI"].ToString();
                        string kvarhleadE = showSessiondt1.Rows[i]["BlockenergyKvarhleadE"].ToString();
                        string kwI = showSessiondt1.Rows[i]["kWI"].ToString();
                        string kwE = showSessiondt1.Rows[i]["kWE"].ToString();
                        string kvaI = showSessiondt1.Rows[i]["KvaI"].ToString();
                        string kvaE = showSessiondt1.Rows[i]["KvaE"].ToString();
                        if (comboBox3.SelectedIndex == 1)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                            {
                                chart1.Series[0].Name = "Current Ir";
                                chart1.Series[0].Points.AddXY(stt, currentR);



                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                            {
                                chart1.Series[1].Name = "Current Iy";
                                chart1.Series[1].Points.AddXY(stt, currentY);

                            }

                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                            {
                                chart1.Series[2].Name = "Current Ib";
                                chart1.Series[2].Points.AddXY(stt, currentB);

                            }


                            chart1.ChartAreas[0].AxisX.Interval = 1;


                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                        }

                        else if (comboBox3.SelectedIndex == 0)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                            {
                                chart1.Series[0].Name = "Voltage Vr";

                                chart1.Series[0].Points.AddXY(stt, voltR);

                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                            {
                                chart1.Series[1].Name = "Voltage Vy";

                                chart1.Series[1].Points.AddXY(stt, voltY);


                            }

                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                            {
                                chart1.Series[2].Name = "Voltage Vb";

                                chart1.Series[2].Points.AddXY(stt, voltB);


                            }



                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 4)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)")
                            {
                                chart1.Series[0].Name = "Demand kW(I)";

                                chart1.Series[0].Points.AddXY(stt, kwI);


                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(I)")
                            {
                                chart1.Series[1].Name = "Demand Kva(I)";

                                chart1.Series[1].Points.AddXY(stt, kvaI);


                            }

                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 5)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(E)")
                            {
                                chart1.Series[0].Name = "Demand kW(E)";

                                chart1.Series[0].Points.AddXY(stt, kwE);


                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                            {
                                chart1.Series[1].Name = "Demand Kva(E)";

                                chart1.Series[1].Points.AddXY(stt, kvaE);


                            }

                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                            {
                                chart1.Series[0].Name = "Energy (kWh)";

                                chart1.Series[0].Points.AddXY(stt, kwhI);

                            }
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[0].Name = "Energy (kWh)";

                                chart1.Series[0].Points.AddXY(stt, kwhE);
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                            {
                                chart1.Series[1].Name = "Energy (kVAh)";

                                chart1.Series[1].Points.AddXY(stt, kvahI);

                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[1].Name = "Energy (kVAh)";

                                chart1.Series[1].Points.AddXY(stt, kvahE);

                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)")
                            {
                                chart1.Series[2].Name = "Energy (Kvarhlag)";

                                chart1.Series[2].Points.AddXY(stt, kvarhlagI);

                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                            {
                                chart1.Series[2].Name = "Energy (Kvarhlag)";

                                chart1.Series[2].Points.AddXY(stt, kvarhlagE);

                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)")
                            {
                                chart1.Series[3].Name = "Energy (Kvarhlead)";

                                chart1.Series[3].Points.AddXY(stt, kvarhlagI);

                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                            {
                                chart1.Series[3].Name = "Energy (Kvarhlead)";

                                chart1.Series[3].Points.AddXY(stt, kvarhlagE);

                            }
                            chart1.ChartAreas[0].AxisX.Interval = 1;


                            chart1.Series[0].ChartArea = "ChartArea1";

                        }

                    }
                    con.Close();
                }
                /////montly///
                else if (radioButton4.Checked == true)
                {

                    string g = serialnumber.ToString();
                    string mtr = "";

                    string gg = "";
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];

                    if (hh[1] != "" && hh[2] != "")
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    con.Open();
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                    OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + " order by [DATEONLY] DESC", con);

                    DataTable showSessiondt = new DataTable();
                    showSession.Fill(showSessiondt);
                    string[] upmt = new string[0];
                    string smrtc = "";
                    foreach (DataRow row in showSessiondt.Rows)
                    {
                        string yy = row["DATEONLY"].ToString();

                        if ((smrtc == "" || smrtc != yy) && yy != "")
                        {
                            Int64 seconds = Convert.ToInt64(yy);
                            DateTime date3, date2;
                            date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                            date2 = date2.AddSeconds(seconds);
                            string lastdate = date2.ToShortDateString();
                            lastdate = lastdate.Replace('-', '/');
                            Int32 MfgMonth = Convert.ToInt32(lastdate.Substring(3, 2).ToString());
                            Int32 MfgYear = Convert.ToInt32(lastdate.Substring(6, 4).ToString());
                            string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                            string Mfg = MFGMonthValToUpdate + " " + MfgYear;

                            if (Mfg == comboBox4.SelectedItem.ToString())
                            {
                                Array.Resize(ref mtlist, mtlist.Length + 1);
                                mtlist[mtlist.Length - 1] = yy;
                            }
                            smrtc = yy;
                        }
                        else
                        {

                        }


                    }

                    con.Close();

                    checklength = new string[0];
                    chart1.Series[0].Points.Clear();
                    chart1.Series[1].Points.Clear();
                    chart1.Series[2].Points.Clear();
                    DataTable showSessiondt1 = new DataTable();
                    string g1 = serialnumber;

                    string mtr1 = "";

                    string gg1 = "";
                    hh = new string[0];
                    ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr1 = hh[0];

                    if (hh[1] != "" && hh[2] != "")
                    {
                        gg1 = hh[1] + " " + hh[2];
                    }
                    string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                    con.Open();
                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string checkindbill2 = (cmd1.ExecuteScalar().ToString());

                    string mtrsr = mtlist[0].ToString();

                    string query2 = "Select [Index] from LoadSuervay where  [DATEONLY] = " + mtrsr + " ";

                    OleDbCommand cmd2 = new OleDbCommand(query2, con);
                    string checkindbill12 = (cmd2.ExecuteScalar().ToString());


                    showSession = new OleDbDataAdapter("select  (RTC),(BlockKwhI),(BlockKwhE),(BlockKvahI),(BlockKvahE),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlagI),(BlockenergyKvarhleadI),(BlockenergyKvarhlagE),(BlockenergyKvarhleadE),(kWI),(kWE),(KvaI),(KvaE) from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = " + mtrsr + " ", con);

                    showSessiondt1 = new DataTable();
                    showSession.Fill(showSessiondt1);

                    string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                    chart1.Visible = true;
                    label2.Visible = true;
                    button2.Visible = true;
                    //  button3.Visible = true;
                    int j = 0;

                    for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                    {

                        string stt = showSessiondt1.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(11, 5).ToString();
                        string date = showSessiondt1.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0, 10).ToString();
                        string kwhI = showSessiondt1.Rows[i]["BlockKwhI"].ToString();
                        string kwhE = showSessiondt1.Rows[i]["BlockKwhE"].ToString();
                        string kvahI = showSessiondt1.Rows[i]["BlockKvahI"].ToString();
                        string kvahE = showSessiondt1.Rows[i]["BlockKvahE"].ToString();
                        string voltR = showSessiondt1.Rows[i]["AvgVOLTAGEVr"].ToString();
                        string voltY = showSessiondt1.Rows[i]["AvgVOLTAGEVy"].ToString();
                        string voltB = showSessiondt1.Rows[i]["AvgVOLTAGEVb"].ToString();
                        string currentR = showSessiondt1.Rows[i]["AvgCURRENTIr"].ToString();
                        string currentY = showSessiondt1.Rows[i]["AvgCURRENTIy"].ToString();
                        string currentB = showSessiondt1.Rows[i]["AvgCURRENTIb"].ToString();
                        string kvarhlagI = showSessiondt1.Rows[i]["BlockenergyKvarhlagI"].ToString();
                        string kvarhlagE = showSessiondt1.Rows[i]["BlockenergyKvarhlagE"].ToString();
                        string kvarhleadI = showSessiondt1.Rows[i]["BlockenergyKvarhleadI"].ToString();
                        string kvarhleadE = showSessiondt1.Rows[i]["BlockenergyKvarhleadE"].ToString();
                        string kwI = showSessiondt1.Rows[i]["kWI"].ToString();
                        string kwE = showSessiondt1.Rows[i]["kWE"].ToString();
                        string kvaI = showSessiondt1.Rows[i]["KvaI"].ToString();
                        string kvaE = showSessiondt1.Rows[i]["KvaE"].ToString();
                        if (comboBox3.SelectedIndex == 1)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                            {
                                chart1.Series[0].Name = "Current Ir";
                                chart1.Series[0].Points.AddXY(stt, currentR);

                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                            {
                                chart1.Series[1].Name = "Current Iy";
                                chart1.Series[1].Points.AddXY(stt, currentY);

                            }

                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                            {
                                chart1.Series[2].Name = "Current Ib";
                                chart1.Series[2].Points.AddXY(stt, currentB);

                            }



                            chart1.ChartAreas[0].AxisX.Interval = 1;


                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                        }
                        else if (comboBox3.SelectedIndex == 4)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)")
                            {
                                chart1.Series[0].Name = "Demand kW(I)";

                                chart1.Series[0].Points.AddXY(stt, kwI);


                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(I)")
                            {
                                chart1.Series[1].Name = "Demand Kva(I)";

                                chart1.Series[1].Points.AddXY(stt, kvaI);


                            }

                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 5)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(E)")
                            {
                                chart1.Series[0].Name = "Demand kW(E)";

                                chart1.Series[0].Points.AddXY(stt, kwE);


                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                            {
                                chart1.Series[1].Name = "Demand Kva(E)";

                                chart1.Series[1].Points.AddXY(stt, kvaE);


                            }

                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                            {
                                chart1.Series[0].Name = "Energy (kWh)";

                                chart1.Series[0].Points.AddXY(stt, kwhI);

                            }
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[0].Name = "Energy (kWh)";

                                chart1.Series[0].Points.AddXY(stt, kwhE);
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                            {
                                chart1.Series[1].Name = "Energy (kVAh)";

                                chart1.Series[1].Points.AddXY(stt, kvahI);

                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[1].Name = "Energy (kVAh)";

                                chart1.Series[1].Points.AddXY(stt, kvahE);

                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)")
                            {
                                chart1.Series[2].Name = "Energy (Kvarhlag)";

                                chart1.Series[2].Points.AddXY(stt, kvarhlagI);

                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                            {
                                chart1.Series[2].Name = "Energy (Kvarhlag)";

                                chart1.Series[2].Points.AddXY(stt, kvarhlagE);

                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)")
                            {
                                chart1.Series[3].Name = "Energy (Kvarhlead)";

                                chart1.Series[3].Points.AddXY(stt, kvarhlagI);

                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                            {
                                chart1.Series[3].Name = "Energy (Kvarhlead)";

                                chart1.Series[3].Points.AddXY(stt, kvarhlagE);

                            }
                            chart1.ChartAreas[0].AxisX.Interval = 1;


                            chart1.Series[0].ChartArea = "ChartArea1";

                        }
                        else if (comboBox3.SelectedIndex == 0)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                            {
                                chart1.Series[0].Name = "Voltage Vr";

                                chart1.Series[0].Points.AddXY(stt, voltR);

                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                            {
                                chart1.Series[1].Name = "Voltage Vy";

                                chart1.Series[1].Points.AddXY(stt, voltY);


                            }

                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                            {
                                chart1.Series[2].Name = "Voltage Vb";

                                chart1.Series[2].Points.AddXY(stt, voltB);


                            }



                            chart1.ChartAreas[0].AxisX.Interval = 1;

                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                        }



                        Int64 seconds = Convert.ToInt64(mtrsr);
                        DateTime date3, date2;
                        date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                        date2 = date2.AddSeconds(seconds);
                        string lastdate = date2.ToShortDateString();
                        lastdate = lastdate.Replace('-', '/');

                        label2.Text = lastdate;


                    }
                    con.Close();
                }
                ///week///
                else if (radioButton5.Checked == true)
                {
                    if (weeksdate.Length > 1)
                    {
                        Array.Resize(ref mtlist, weeksdate.Length);
                        Array.Copy(weeksdate, mtlist, weeksdate.Length);
                        string g = serialnumber.ToString();
                        string mtr = "";

                        string gg = "";
                        string[] hh = new string[0];
                        string[] ar = new string[1] { " " };

                        hh = g.Split(' ', '\r');

                        mtr = hh[0];

                        if (hh[1] != "" && hh[2] != "")
                        {
                            gg = hh[1] + " " + hh[2];
                        }
                        string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                        con.Open();
                        OleDbCommand cmd = new OleDbCommand(query, con);
                        string checkindbill1 = (cmd.ExecuteScalar().ToString());
                        OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + " order by [DATEONLY] DESC", con);

                        DataTable showSessiondt = new DataTable();
                        showSession.Fill(showSessiondt);
                        string[] upmt = new string[0];
                        string smrtc = "";
                        //  foreach (DataRow row in showSessiondt.Rows)
                        //  {
                        //string yy = row["DATEONLY"].ToString();

                        //if ((smrtc == "" || smrtc != yy) && yy != "")
                        //{
                        //    Int64 seconds = Convert.ToInt64(yy);
                        //    DateTime date3, date2;
                        //    date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                        //    date2 = date2.AddSeconds(seconds);
                        //    string lastdate = date2.ToShortDateString();
                        //    lastdate = lastdate.Replace('-', '/');
                        //    Int32 MfgMonth = Convert.ToInt32(lastdate.Substring(3, 2).ToString());
                        //    Int32 MfgYear = Convert.ToInt32(lastdate.Substring(6, 4).ToString());
                        //    string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                        //    string Mfg = MFGMonthValToUpdate + MfgYear;

                        //    if (Mfg == comboBox5.SelectedItem.ToString())
                        //    {
                        //        Array.Resize(ref mtlist, mtlist.Length + 1);
                        //        mtlist[mtlist.Length - 1] = yy;
                        //    }
                        //    smrtc = yy;
                        //}
                        //else
                        //{

                        //}


                        //  }

                        con.Close();

                        checklength = new string[0];
                        chart1.Series[0].Points.Clear();
                        chart1.Series[1].Points.Clear();
                        chart1.Series[2].Points.Clear();
                        DataTable showSessiondt1 = new DataTable();
                        string g1 = serialnumber;

                        string mtr1 = "";

                        string gg1 = "";
                        hh = new string[0];
                        ar = new string[1] { " " };

                        hh = g.Split(' ', '\r');

                        mtr1 = hh[0];

                        if (hh[1] != "" && hh[2] != "")
                        {
                            gg1 = hh[1] + " " + hh[2];
                        }
                        string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                        con.Open();
                        OleDbCommand cmd1 = new OleDbCommand(query1, con);
                        string checkindbill2 = (cmd1.ExecuteScalar().ToString());

                        string mtrsr = mtlist[0].ToString();

                        string query2 = "Select [Index] from LoadSuervay where  [DATEONLY] = " + mtrsr + " ";

                        OleDbCommand cmd2 = new OleDbCommand(query2, con);
                        string checkindbill12 = (cmd2.ExecuteScalar().ToString());


                        showSession = new OleDbDataAdapter("select  (RTC),(BlockKwhI),(BlockKwhE),(BlockKvahI),(BlockKvahE),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlagI),(BlockenergyKvarhleadI),(BlockenergyKvarhlagE),(BlockenergyKvarhleadE),(kWI),(kWE),(KvaI),(KvaE) from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = " + mtrsr + " ", con);

                        showSessiondt1 = new DataTable();
                        showSession.Fill(showSessiondt1);

                        string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                        chart1.Visible = true;
                        label2.Visible = true;
                        button2.Visible = true;
                        //  button3.Visible = true;
                        int j = 0;

                        for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                        {

                            string stt = showSessiondt1.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(11, 5).ToString();
                            string date = showSessiondt1.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0, 10).ToString();
                            string kwhI = showSessiondt1.Rows[i]["BlockKwhI"].ToString();
                            string kwhE = showSessiondt1.Rows[i]["BlockKwhE"].ToString();
                            string kvahI = showSessiondt1.Rows[i]["BlockKvahI"].ToString();
                            string kvahE = showSessiondt1.Rows[i]["BlockKvahE"].ToString();
                            string voltR = showSessiondt1.Rows[i]["AvgVOLTAGEVr"].ToString();
                            string voltY = showSessiondt1.Rows[i]["AvgVOLTAGEVy"].ToString();
                            string voltB = showSessiondt1.Rows[i]["AvgVOLTAGEVb"].ToString();
                            string currentR = showSessiondt1.Rows[i]["AvgCURRENTIr"].ToString();
                            string currentY = showSessiondt1.Rows[i]["AvgCURRENTIy"].ToString();
                            string currentB = showSessiondt1.Rows[i]["AvgCURRENTIb"].ToString();
                            string kvarhlagI = showSessiondt1.Rows[i]["BlockenergyKvarhlagI"].ToString();
                            string kvarhlagE = showSessiondt1.Rows[i]["BlockenergyKvarhlagE"].ToString();
                            string kvarhleadI = showSessiondt1.Rows[i]["BlockenergyKvarhleadI"].ToString();
                            string kvarhleadE = showSessiondt1.Rows[i]["BlockenergyKvarhleadE"].ToString();

                            string kwI = showSessiondt1.Rows[i]["kWI"].ToString();
                            string kwE = showSessiondt1.Rows[i]["kWE"].ToString();
                            string kvaI = showSessiondt1.Rows[i]["KvaI"].ToString();
                            string kvaE = showSessiondt1.Rows[i]["KvaE"].ToString();
                            if (comboBox3.SelectedIndex == 1)
                            {
                                if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                                {
                                    chart1.Series[0].Name = "Current Ir";
                                    chart1.Series[0].Points.AddXY(stt, currentR);

                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                                {
                                    chart1.Series[1].Name = "Current Iy";
                                    chart1.Series[1].Points.AddXY(stt, currentY);

                                }

                                if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                                {
                                    chart1.Series[2].Name = "Current Ib";
                                    chart1.Series[2].Points.AddXY(stt, currentB);

                                }



                                chart1.ChartAreas[0].AxisX.Interval = 1;


                                chart1.Series[0].ChartArea = "ChartArea1";
                                chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                            }
                            else if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                            {

                                if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                                {
                                    chart1.Series[0].Name = "Energy (kWh)";

                                    chart1.Series[0].Points.AddXY(stt, kwhI);

                                }
                                if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                                {
                                    chart1.Series[0].Name = "Energy (kWh)";

                                    chart1.Series[0].Points.AddXY(stt, kwhE);
                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                                {
                                    chart1.Series[1].Name = "Energy (kVAh)";

                                    chart1.Series[1].Points.AddXY(stt, kvahI);

                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                                {
                                    chart1.Series[1].Name = "Energy (kVAh)";

                                    chart1.Series[1].Points.AddXY(stt, kvahE);

                                }
                                if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)")
                                {
                                    chart1.Series[2].Name = "Energy (Kvarhlag)";

                                    chart1.Series[2].Points.AddXY(stt, kvarhlagI);

                                }
                                if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                                {
                                    chart1.Series[2].Name = "Energy (Kvarhlag)";

                                    chart1.Series[2].Points.AddXY(stt, kvarhlagE);

                                }
                                if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)")
                                {
                                    chart1.Series[3].Name = "Energy (Kvarhlead)";

                                    chart1.Series[3].Points.AddXY(stt, kvarhlagI);

                                }
                                if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                                {
                                    chart1.Series[3].Name = "Energy (Kvarhlead)";

                                    chart1.Series[3].Points.AddXY(stt, kvarhlagE);

                                }
                                chart1.ChartAreas[0].AxisX.Interval = 1;


                                chart1.Series[0].ChartArea = "ChartArea1";

                            }
                            else if (comboBox3.SelectedIndex == 4)
                            {

                                if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)")
                                {
                                    chart1.Series[0].Name = "Demand kW(I)";

                                    chart1.Series[0].Points.AddXY(stt, kwI);


                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(I)")
                                {
                                    chart1.Series[1].Name = "Demand Kva(I)";

                                    chart1.Series[1].Points.AddXY(stt, kvaI);


                                }

                                chart1.ChartAreas[0].AxisX.Interval = 1;

                                chart1.Series[0].ChartArea = "ChartArea1";

                            }
                            else if (comboBox3.SelectedIndex == 5)
                            {

                                if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(E)")
                                {
                                    chart1.Series[0].Name = "Demand kW(E)";

                                    chart1.Series[0].Points.AddXY(stt, kwE);


                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                                {
                                    chart1.Series[1].Name = "Demand Kva(E)";

                                    chart1.Series[1].Points.AddXY(stt, kvaE);


                                }

                                chart1.ChartAreas[0].AxisX.Interval = 1;

                                chart1.Series[0].ChartArea = "ChartArea1";

                            }
                            else if (comboBox3.SelectedIndex == 0)
                            {

                                if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                                {
                                    chart1.Series[0].Name = "Voltage Vr";

                                    chart1.Series[0].Points.AddXY(stt, voltR);

                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                                {
                                    chart1.Series[1].Name = "Voltage Vy";

                                    chart1.Series[1].Points.AddXY(stt, voltY);


                                }

                                if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                                {
                                    chart1.Series[2].Name = "Voltage Vb";

                                    chart1.Series[2].Points.AddXY(stt, voltB);


                                }



                                chart1.ChartAreas[0].AxisX.Interval = 1;

                                chart1.Series[0].ChartArea = "ChartArea1";
                                chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                            }



                            Int64 seconds = Convert.ToInt64(mtrsr);
                            DateTime date3, date2;
                            date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                            date2 = date2.AddSeconds(seconds);
                            string lastdate = date2.ToShortDateString();
                            lastdate = lastdate.Replace('-', '/');

                            label2.Text = lastdate;


                        }
                        con.Close();
                    }
                    else
                    {
                        MessageBox.Show("There is no Load survey Data in this Week....");
                    }
                }

          //  }
           // else
           // {
           //     MessageBox.Show("Plz select only three parameters......");
           // }
        }
         DataTable showSessiondt1 = new DataTable();
        private void button6_Click(object sender, EventArgs e)
        {
            chart1.Series[0].IsVisibleInLegend = false;
            chart1.Series[1].IsVisibleInLegend = false;
            chart1.Series[2].IsVisibleInLegend = false;
            if (comboBox3.SelectedIndex == 0)
            {
                label4.Visible = true;
                label4.Text = "Load Survey Voltage Graph";
            if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
            {
                if (radioButton2.Checked == true)
                {
                    chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                    chart1.Series[0].IsVisibleInLegend = true;
                    chart1.Series[0].Color = Color.Red;
                }
                else
                {
                    chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                    chart1.Series[0].IsVisibleInLegend = true;
                    chart1.Series[0].Color = Color.Red;
                }

            }
            if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
            {
                if (radioButton2.Checked == true)
                {
                    chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                    chart1.Series[1].IsVisibleInLegend = true;
                    chart1.Series[1].Color = Color.Yellow;
                }
                else
                {
                    chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                    chart1.Series[1].IsVisibleInLegend = true;
                    chart1.Series[1].Color = Color.Yellow;
                }
            }

            if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
            {
                if (radioButton2.Checked == true)
                {
                    chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                    chart1.Series[2].IsVisibleInLegend = true;
                    chart1.Series[2].Color = Color.Blue;
                }
                else
                {
                    chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                    chart1.Series[2].IsVisibleInLegend = true;
                    chart1.Series[2].Color = Color.Blue;
                }
            }
            if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
            {
                label4.Visible = true;
                label4.Text = "Load Survey Energy Graph";
                chart1.Series[0].IsVisibleInLegend = false;
                chart1.Series[1].IsVisibleInLegend = false;
                chart1.Series[2].IsVisibleInLegend = false;
                ChartArea ca = chart1.ChartAreas[0];
                ca.AxisY.Title = "Energy";
                if ((checkBox1.Checked == true && checkBox1.Text == "1.0.1.29.0.255 (kWh)(I)") || checkBox1.Checked == true && checkBox1.Text == "1.0.2.29.0.255 (kWh)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[0].IsVisibleInLegend = true;
                        chart1.Series[0].Color = Color.SlateGray;
                    }
                    else
                    {
                        chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[0].IsVisibleInLegend = true;
                        chart1.Series[0].Color = Color.SlateGray;
                    }

                }
                if (comboBox3.SelectedIndex == 4 || comboBox3.SelectedIndex == 5)
                {
                    label4.Visible = true;
                    label4.Text = "Load Survey Demand Graph";
                    chart1.Series[0].IsVisibleInLegend = false;
                    chart1.Series[1].IsVisibleInLegend = false;
                    chart1.Series[2].IsVisibleInLegend = false;
                    ca = chart1.ChartAreas[0];
                    ca.AxisY.Title = "Demand";
                    if ((checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)") || checkBox1.Checked == true && checkBox1.Text == "Demand Kva(I)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.SlateGray;
                        }
                        else
                        {
                            chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Color = Color.SlateGray;
                        }

                    }
                    if ((checkBox2.Checked == true && checkBox2.Text == "Demand kW(E)") || checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                    {
                        if (radioButton2.Checked == true)
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Tan;
                        }
                        else
                        {
                            chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Color = Color.Tan;
                        }

                    }


                }
                if ((checkBox2.Checked == true && checkBox2.Text == "1.0.9.29.0.255 (kVAh)(I)") || checkBox2.Checked == true && checkBox2.Text == "1.0.10.29.0.255 (kVAh)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[1].IsVisibleInLegend = true;
                        chart1.Series[1].Color = Color.Tan;
                    }
                    else
                    {
                        chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[1].IsVisibleInLegend = true;
                        chart1.Series[1].Color = Color.Tan;
                    }

                }
                if ((checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)") || checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[2].IsVisibleInLegend = true;
                        chart1.Series[2].Color = Color.CornflowerBlue;
                    }
                    else
                    {
                        chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[2].IsVisibleInLegend = true;
                        chart1.Series[2].Color = Color.CornflowerBlue;
                    }

                }
                if ((checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)") || checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[3].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[3].IsVisibleInLegend = true;
                        chart1.Series[3].Color = Color.DarkBlue;
                    }
                    else
                    {
                        chart1.Series[3].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[3].IsVisibleInLegend = true;
                        chart1.Series[3].Color = Color.DarkBlue;
                    }

                }
            }
        }
            mtl = mtl + 1;
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat == false)
            {
                string mtrsr = mtlist[mtl].ToString();
                 Int64 seco = Convert.ToInt64(mtrsr);
                DateTime date3, date2;
                date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                date2 = date2.AddSeconds(seco);
                string lastdate = date2.ToShortDateString();
                lastdate = lastdate.Replace('-', '/');
              //  label2.Text = mtlist[mtl].ToString();
                label2.Text = lastdate.ToString();
                string g1 = serialnumber.ToString();
                string mtr1 = "";

                string gg1 = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };

                hh = g1.Split(' ', '\r');

                mtr1 = hh[0];

                if (hh[1] != "" && hh[2] != "")
                {
                    gg1 = hh[1] + " " + hh[2];
                }
                string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string checkindbill2 = (cmd1.ExecuteScalar().ToString());
                int t = chart1.Series[0].Points.Count;

              //  string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();
                TimeSpan tt = new DateTime(Convert.ToInt32(label2.Text.Substring(6, 4)), Convert.ToInt32(label2.Text.Substring(3, 2)), Convert.ToInt32(label2.Text.Substring(0, 2)), 0, 0, 0) - new DateTime(2000, 1, 1, 0, 0, 0);
                Int32 seconds = (Int32)(tt.TotalSeconds);
                string sc = seconds.ToString();
                int index = Array.IndexOf(mtlist, sc);
                mtl = index;
                string g = mtlist[mtl].ToString();
               // Int64 seconds = Convert.ToInt64(mtrsr);
               // DateTime date3, date2;
                date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                date2 = date2.AddSeconds(seconds);
                 lastdate = date2.ToShortDateString();
                lastdate = lastdate.Replace('-', '/');
                // label2.Text = mtrsr;
                label2.Text = lastdate;
               // label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from LoadSuervay where  [DATEONLY] = " + g + " ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

            //    OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + g + "' ", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  (RTC),(BlockKwhI),(BlockKwhE),(BlockKvahI),(BlockKvahE),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlagI),(BlockenergyKvarhleadI),(BlockenergyKvarhlagE),(BlockenergyKvarhleadE),(kWI),(kWE),(KvaI),(KvaE) from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = " + g + " ", con);
            
                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                con.Close();
                int indxx = 0;
                for (int i = 0; i < showSessiondt.Rows.Count; i++)
                {
                    // if (j < 12)
                    // {
                    string stt = showSessiondt.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0, 10).ToString();
                    string kwhI = showSessiondt.Rows[i]["BlockKwhI"].ToString();
                    string kwhE = showSessiondt.Rows[i]["BlockKwhE"].ToString();
                    string kvahI = showSessiondt.Rows[i]["BlockKvahI"].ToString();
                    string kvahE = showSessiondt.Rows[i]["BlockKvahE"].ToString();
                    string voltR = showSessiondt.Rows[i]["AvgVOLTAGEVr"].ToString();
                    string voltY = showSessiondt.Rows[i]["AvgVOLTAGEVy"].ToString();
                    string voltB = showSessiondt.Rows[i]["AvgVOLTAGEVb"].ToString();
                    string currentR = showSessiondt.Rows[i]["AvgCURRENTIr"].ToString();
                    string currentY = showSessiondt.Rows[i]["AvgCURRENTIy"].ToString();
                    string currentB = showSessiondt.Rows[i]["AvgCURRENTIb"].ToString();
                    string kvarhlagI = showSessiondt.Rows[i]["BlockenergyKvarhlagI"].ToString();
                    string kvarhlagE = showSessiondt.Rows[i]["BlockenergyKvarhlagE"].ToString();
                    string kvarhleadI = showSessiondt.Rows[i]["BlockenergyKvarhleadI"].ToString();
                    string kvarhleadE = showSessiondt.Rows[i]["BlockenergyKvarhleadE"].ToString();


                    string kwI = showSessiondt.Rows[i]["kWI"].ToString();
                    string kwE = showSessiondt.Rows[i]["kWE"].ToString();
                    string kvaI = showSessiondt.Rows[i]["KvaI"].ToString();
                    string kvaE = showSessiondt.Rows[i]["KvaE"].ToString();
                    if (comboBox3.SelectedIndex == 1)
                    {
                        label4.Visible = true;
                        label4.Text = "Load Survey Current Graph";
                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[0].IsVisibleInLegend = true;
                                chart1.Series[0].Color = Color.Red;
                            }
                            else
                            {
                                chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[0].IsVisibleInLegend = true;
                                chart1.Series[0].Color = Color.Red;
                            }
                            chart1.Series[0].Name = "Current Ir";
                            chart1.Series[0].Points.AddXY(stt, currentR);
                            // chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            // chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[1].IsVisibleInLegend = true;
                                chart1.Series[1].Color = Color.Yellow;
                            }
                            else
                            {
                                chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[1].IsVisibleInLegend = true;
                                chart1.Series[1].Color = Color.Yellow;
                            }
                            chart1.Series[1].Name = "Current Iy";
                            chart1.Series[1].Points.AddXY(stt, currentY);
                            // chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            // chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                        }

                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[2].IsVisibleInLegend = true;
                                chart1.Series[2].Color = Color.Blue;
                            }
                            else
                            {
                                chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[2].IsVisibleInLegend = true;
                                chart1.Series[2].Color = Color.Blue;
                            }
                            chart1.Series[2].Name = "Current Ib";
                            chart1.Series[2].Points.AddXY(stt, currentB);
                            //   chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            //  chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                        }



                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                    }
                    else if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                    {

                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                        {
                            chart1.Series[0].Name = "Energy (kWh)";

                            chart1.Series[0].Points.AddXY(stt, kwhI);

                        }
                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                        {
                            chart1.Series[0].Name = "Energy (kWh)";

                            chart1.Series[0].Points.AddXY(stt, kwhE);
                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                        {
                            chart1.Series[1].Name = "Energy (kVAh)";

                            chart1.Series[1].Points.AddXY(stt, kvahI);

                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                        {
                            chart1.Series[1].Name = "Energy (kVAh)";

                            chart1.Series[1].Points.AddXY(stt, kvahE);

                        }
                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)")
                        {
                            chart1.Series[2].Name = "Energy (Kvarhlag)";

                            chart1.Series[2].Points.AddXY(stt, kvarhlagI);

                        }
                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                        {
                            chart1.Series[2].Name = "Energy (Kvarhlag)";

                            chart1.Series[2].Points.AddXY(stt, kvarhlagE);

                        }
                        if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)")
                        {
                            chart1.Series[3].Name = "Energy (Kvarhlead)";

                            chart1.Series[3].Points.AddXY(stt, kvarhlagI);

                        }
                        if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                        {
                            chart1.Series[3].Name = "Energy (Kvarhlead)";

                            chart1.Series[3].Points.AddXY(stt, kvarhlagE);

                        }
                        chart1.ChartAreas[0].AxisX.Interval = 1;


                        chart1.Series[0].ChartArea = "ChartArea1";

                    }
                    else if (comboBox3.SelectedIndex == 4)
                    {

                        if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)")
                        {
                            chart1.Series[0].Name = "Demand kW(I)";

                            chart1.Series[0].Points.AddXY(stt, kwI);


                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(I)")
                        {
                            chart1.Series[1].Name = "Demand Kva(I)";

                            chart1.Series[1].Points.AddXY(stt, kvaI);


                        }

                        chart1.ChartAreas[0].AxisX.Interval = 1;

                        chart1.Series[0].ChartArea = "ChartArea1";

                    }
                    else if (comboBox3.SelectedIndex == 5)
                    {

                        if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(E)")
                        {
                            chart1.Series[0].Name = "Demand kW(E)";

                            chart1.Series[0].Points.AddXY(stt, kwE);


                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                        {
                            chart1.Series[1].Name = "Demand Kva(E)";

                            chart1.Series[1].Points.AddXY(stt, kvaE);


                        }

                        chart1.ChartAreas[0].AxisX.Interval = 1;

                        chart1.Series[0].ChartArea = "ChartArea1";

                    }
                    else if (comboBox3.SelectedIndex == 0)
                    {
                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                        {
                            chart1.Series[0].Name = "Voltage Vr";
                            chart1.Series[0].Points.AddXY(stt, voltR);
                            //   chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            //   chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                        {
                            chart1.Series[1].Name = "Voltage Vy";
                            chart1.Series[1].Points.AddXY(stt, voltY);
                            //  chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            //  chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                        }
                        //  chart1.Series[2].IsVisibleInLegend = false;
                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                        {
                            chart1.Series[2].Name = "Voltage Vb";
                            chart1.Series[2].Points.AddXY(stt, voltB);
                            //  chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            //  chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                        }


                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                     //   chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                    }


                    //  j++;
                    //  label2.Text = mtr1;

                }
            }
            else
            {
                mtl = mtl - 1;
                MessageBox.Show("There is no more LoadSurvey Data");
            }
        }

        private void button7_Click(object sender, EventArgs e)
        {
            chart1.Series[0].IsVisibleInLegend = false;
            chart1.Series[1].IsVisibleInLegend = false;
            chart1.Series[2].IsVisibleInLegend = false;
            
            mtl = mtl-1;
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat == false)
            {
                string mtrsr = mtlist[mtl].ToString();
                Int64 seco = Convert.ToInt64(mtrsr);
                DateTime date3, date2;
                date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                date2 = date2.AddSeconds(seco);
                string lastdate = date2.ToShortDateString();
                lastdate = lastdate.Replace('-', '/');
                //  label2.Text = mtlist[mtl].ToString();
                label2.Text = lastdate.ToString();
                string g1 = serialnumber.ToString();
                string mtr1 = "";

                string gg1 = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };

                hh = g1.Split(' ', '\r');

                mtr1 = hh[0];

                if (hh[1] != "" && hh[2] != "")
                {
                    gg1 = hh[1] + " " + hh[2];
                }
                string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string checkindbill2 = (cmd1.ExecuteScalar().ToString());
                int t = chart1.Series[0].Points.Count;

              //  string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();
                TimeSpan tt = new DateTime(Convert.ToInt32(label2.Text.Substring(6, 4)), Convert.ToInt32(label2.Text.Substring(3, 2)), Convert.ToInt32(label2.Text.Substring(0, 2)), 0, 0, 0) - new DateTime(2000, 1, 1, 0, 0, 0);
                Int32 seconds = (Int32)(tt.TotalSeconds);
                string sc = seconds.ToString();
                int index = Array.IndexOf(mtlist, sc);
              //  int index = Array.IndexOf(mtlist, label2.Text);
                mtl = index;
                string g = mtlist[mtl].ToString();
              //  DateTime date3, date2;
                date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                date2 = date2.AddSeconds(seconds);
              lastdate = date2.ToShortDateString();
                lastdate = lastdate.Replace('-', '/');
                // label2.Text = mtrsr;
                label2.Text = lastdate;
             //   label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from LoadSuervay where  [DATEONLY] = " + g + " ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

               // OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + g + "' ", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  (RTC),(BlockKwhI),(BlockKwhE),(BlockKvahI),(BlockKvahE),(AvgVOLTAGEVr),(AvgVOLTAGEVy),(AvgVOLTAGEVb),(AvgCURRENTIr),(AvgCURRENTIy),(AvgCURRENTIb),(BlockenergyKvarhlagI),(BlockenergyKvarhleadI),(BlockenergyKvarhlagE),(BlockenergyKvarhleadE),(kWI),(kWE),(KvaI),(KvaE) from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = " + g + " ", con);
            
                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                con.Close();
                int indxx = 0;
                for (int i = 0; i < showSessiondt.Rows.Count; i++)
                {
                    // if (j < 12)
                    // {
                    string stt = showSessiondt.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt.Rows[i]["Real Time Clock (Date and Time)"].ToString().Substring(0, 10).ToString();
                    string kwhI = showSessiondt.Rows[i]["BlockKwhI"].ToString();
                    string kwhE = showSessiondt.Rows[i]["BlockKwhE"].ToString();
                    string kvahI = showSessiondt.Rows[i]["BlockKvahI"].ToString();
                    string kvahE = showSessiondt.Rows[i]["BlockKvahE"].ToString();
                    string voltR = showSessiondt.Rows[i]["AvgVOLTAGEVr"].ToString();
                    string voltY = showSessiondt.Rows[i]["AvgVOLTAGEVy"].ToString();
                    string voltB = showSessiondt.Rows[i]["AvgVOLTAGEVb"].ToString();
                    string currentR = showSessiondt.Rows[i]["AvgCURRENTIr"].ToString();
                    string currentY = showSessiondt.Rows[i]["AvgCURRENTIy"].ToString();
                    string currentB = showSessiondt.Rows[i]["AvgCURRENTIb"].ToString();
                    string kvarhlagI = showSessiondt.Rows[i]["BlockenergyKvarhlagI"].ToString();
                    string kvarhlagE = showSessiondt.Rows[i]["BlockenergyKvarhlagE"].ToString();
                    string kvarhleadI = showSessiondt.Rows[i]["BlockenergyKvarhleadI"].ToString();
                    string kvarhleadE = showSessiondt.Rows[i]["BlockenergyKvarhleadE"].ToString();
                    string kwI = showSessiondt.Rows[i]["kWI"].ToString();
                    string kwE = showSessiondt.Rows[i]["kWE"].ToString();
                    string kvaI = showSessiondt.Rows[i]["KvaI"].ToString();
                    string kvaE = showSessiondt.Rows[i]["KvaE"].ToString();
                    if (comboBox3.SelectedIndex == 1)
                    {
                          
                label4.Visible = true;
                label4.Text = "Load Survey Current Graph";
                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                        {
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Name = "Current Ir";
                            chart1.Series[0].Points.AddXY(stt, currentR);
                            // chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            // chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                        {
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Name = "Current Iy";
                            chart1.Series[1].Points.AddXY(stt, currentY);
                            // chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            // chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                        }

                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                        {
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[2].Name = "Current Ib";
                            chart1.Series[2].Points.AddXY(stt, currentB);
                            //   chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            //  chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                        }


                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                    }
                    else if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                    {
                        if ((checkBox1.Checked == true && checkBox1.Text == "1.0.1.29.0.255 (kWh)(I)") || checkBox1.Checked == true && checkBox1.Text == "1.0.2.29.0.255 (kWh)(E)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[0].IsVisibleInLegend = true;
                                chart1.Series[0].Color = Color.SlateGray;
                            }
                            else
                            {
                                chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[0].IsVisibleInLegend = true;
                                chart1.Series[0].Color = Color.SlateGray;
                            }

                        }
                        if ((checkBox2.Checked == true && checkBox2.Text == "1.0.9.29.0.255 (kVAh)(I)") || checkBox2.Checked == true && checkBox2.Text == "1.0.10.29.0.255 (kVAh)(E)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[1].IsVisibleInLegend = true;
                                chart1.Series[1].Color = Color.Tan;
                            }
                            else
                            {
                                chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[1].IsVisibleInLegend = true;
                                chart1.Series[1].Color = Color.Tan;
                            }

                        }
                        if ((checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)") || checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[2].IsVisibleInLegend = true;
                                chart1.Series[2].Color = Color.CornflowerBlue;
                            }
                            else
                            {
                                chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[2].IsVisibleInLegend = true;
                                chart1.Series[2].Color = Color.CornflowerBlue;
                            }

                        }
                        if ((checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)") || checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[3].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[3].IsVisibleInLegend = true;
                                chart1.Series[3].Color = Color.DarkBlue;
                            }
                            else
                            {
                                chart1.Series[3].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[3].IsVisibleInLegend = true;
                                chart1.Series[3].Color = Color.DarkBlue;
                            }

                        }
                        if (comboBox3.SelectedIndex == 4 || comboBox3.SelectedIndex == 5)
                        {
                            label4.Visible = true;
                            label4.Text = "Load Survey Demand Graph";
                            chart1.Series[0].IsVisibleInLegend = false;
                            chart1.Series[1].IsVisibleInLegend = false;
                            chart1.Series[2].IsVisibleInLegend = false;
                            ChartArea ca = chart1.ChartAreas[0];
                            ca.AxisY.Title = "Demand";
                            if ((checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)") || checkBox1.Checked == true && checkBox1.Text == "Demand Kva(I)")
                            {
                                if (radioButton2.Checked == true)
                                {
                                    chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                    chart1.Series[0].IsVisibleInLegend = true;
                                    chart1.Series[0].Color = Color.SlateGray;
                                }
                                else
                                {
                                    chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                    chart1.Series[0].IsVisibleInLegend = true;
                                    chart1.Series[0].Color = Color.SlateGray;
                                }

                            }
                            if ((checkBox2.Checked == true && checkBox2.Text == "Demand kW(E)") || checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                            {
                                if (radioButton2.Checked == true)
                                {
                                    chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                    chart1.Series[1].IsVisibleInLegend = true;
                                    chart1.Series[1].Color = Color.Tan;
                                }
                                else
                                {
                                    chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                    chart1.Series[1].IsVisibleInLegend = true;
                                    chart1.Series[1].Color = Color.Tan;
                                }

                            }

                            else if (comboBox3.SelectedIndex == 4)
                            {

                                if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(I)")
                                {
                                    chart1.Series[0].Name = "Demand kW(I)";

                                    chart1.Series[0].Points.AddXY(stt, kwI);


                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(I)")
                                {
                                    chart1.Series[1].Name = "Demand Kva(I)";

                                    chart1.Series[1].Points.AddXY(stt, kvaI);


                                }

                                chart1.ChartAreas[0].AxisX.Interval = 1;

                                chart1.Series[0].ChartArea = "ChartArea1";

                            }
                            else if (comboBox3.SelectedIndex == 5)
                            {

                                if (checkBox1.Checked == true && checkBox1.Text == "Demand kW(E)")
                                {
                                    chart1.Series[0].Name = "Demand kW(E)";

                                    chart1.Series[0].Points.AddXY(stt, kwE);


                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva(E)")
                                {
                                    chart1.Series[1].Name = "Demand Kva(E)";

                                    chart1.Series[1].Points.AddXY(stt, kvaE);


                                }

                                chart1.ChartAreas[0].AxisX.Interval = 1;

                                chart1.Series[0].ChartArea = "ChartArea1";

                            }

                        }

                        else if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                        {

                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                            {
                                chart1.Series[0].Name = "Energy (kWh)";

                                chart1.Series[0].Points.AddXY(stt, kwhI);

                            }
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[0].Name = "Energy (kWh)";

                                chart1.Series[0].Points.AddXY(stt, kwhE);
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                            {
                                chart1.Series[1].Name = "Energy (kVAh)";

                                chart1.Series[1].Points.AddXY(stt, kvahI);

                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[1].Name = "Energy (kVAh)";

                                chart1.Series[1].Points.AddXY(stt, kvahE);

                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.29.0.255 Kvarhlag(I)")
                            {
                                chart1.Series[2].Name = "Energy (Kvarhlag)";

                                chart1.Series[2].Points.AddXY(stt, kvarhlagI);

                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.29.0.255 Kvarhlag(E)")
                            {
                                chart1.Series[2].Name = "Energy (Kvarhlag)";

                                chart1.Series[2].Points.AddXY(stt, kvarhlagE);

                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.29.0.255 Kvarhlead(I)")
                            {
                                chart1.Series[3].Name = "Energy (Kvarhlead)";

                                chart1.Series[3].Points.AddXY(stt, kvarhlagI);

                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.29.0.255 Kvarhlead(E)")
                            {
                                chart1.Series[3].Name = "Energy (Kvarhlead)";

                                chart1.Series[3].Points.AddXY(stt, kvarhlagE);

                            }
                            chart1.ChartAreas[0].AxisX.Interval = 1;


                            chart1.Series[0].ChartArea = "ChartArea1";

                        }

                    }
                    else if (comboBox3.SelectedIndex == 0)
                    {
                         
                label4.Visible = true;
                label4.Text = "Load Survey Voltage Graph";
                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                        {
                            chart1.Series[0].IsVisibleInLegend = true;
                            chart1.Series[0].Name = "Voltage Vr";
                            chart1.Series[0].Points.AddXY(stt, voltR);
                            //   chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            //   chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                        {
                            chart1.Series[1].IsVisibleInLegend = true;
                            chart1.Series[1].Name = "Voltage Vy";
                            chart1.Series[1].Points.AddXY(stt, voltY);
                            //  chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            //  chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                        }
                        //  chart1.Series[2].IsVisibleInLegend = false;
                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                        {
                            chart1.Series[2].IsVisibleInLegend = true;
                            chart1.Series[2].Name = "Voltage Vb";
                            chart1.Series[2].Points.AddXY(stt, voltB);
                            //  chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            //  chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                        }



                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                       

                        chart1.Series[0].ChartArea = "ChartArea1";
                      //  chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                    }


                }
            }
            else
            {
              //  mtl = mtl - 1;
                mtl = 0;
                MessageBox.Show("There is no more LoadSurvey Data");
            }
        }

        private void button8_Click(object sender, EventArgs e)
        {
            mtlist = new string[0];
            repat = false;
            con = new OleDbConnection(ConnectionString);
            if (comboBox3.SelectedIndex == 0 && serialnumber != "")
            //if (serialnumber != "")
            {
                chart1.Series[0].IsVisibleInLegend = false;
                chart1.Series[1].IsVisibleInLegend = false;
                chart1.Series[2].IsVisibleInLegend = false;

                if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[0].IsVisibleInLegend = true;
                    }
                    else
                    {
                        chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[0].IsVisibleInLegend = true;
                    }

                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                {
                    if (radioButton2.Checked == true)
                    {

                        chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[1].IsVisibleInLegend = true;
                    }
                    else
                    {
                        chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[1].IsVisibleInLegend = true;
                    }
                }

                if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[2].IsVisibleInLegend = true;
                    }
                    else
                    {
                        chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[2].IsVisibleInLegend = true;
                    }

                }
            }
            if (comboBox3.SelectedIndex == 1)
            {
                chart1.Series[0].IsVisibleInLegend = false;
                chart1.Series[1].IsVisibleInLegend = false;
                chart1.Series[2].IsVisibleInLegend = false;
                if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[0].IsVisibleInLegend = true;
                    }
                    else
                    {
                        chart1.Series[0].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[0].IsVisibleInLegend = true;
                    }

                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[1].IsVisibleInLegend = true;
                    }
                    else
                    {
                        chart1.Series[1].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[1].IsVisibleInLegend = true;
                    }

                }

                if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[2].IsVisibleInLegend = true;
                    }
                    else
                    {
                        chart1.Series[2].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[2].IsVisibleInLegend = true;
                    }
                }

            }
            if (comboBox3.SelectedIndex == 2)
            {
                chart1.Series[0].Name = "Kwh";
                chart1.Series[1].Name = "Kvah";
                chart1.Series[2].Name = "";
            }
            if (radioButton4.Checked == true)
            {

                string g = serialnumber.ToString();
                string mtr = "";
                ////////////////////////
                string gg = "";
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };

                hh = g.Split(' ', '\r');

                mtr = hh[0];

                if (hh[1] != "" && hh[2] != "")
                {
                    gg = hh[1] + " " + hh[2];
                }
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                // OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct LsDate  from LoadSurvey WHERE Indx = " + checkindbill1 + " order by [LsDate]", con);
                OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string[] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["DATEONLY"].ToString();
                    //   yy = yy.Substring(0, 10).ToString();
                    if ((smrtc == "" || smrtc != yy) && yy != "")
                    {

                        DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy", null);
                        string ggy = "01/01/2000";
                        DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy", null);
                        var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;

                        Array.Resize(ref upmt, upmt.Length + 1);
                        upmt[upmt.Length - 1] = diffInSeconds.ToString();
                       
                        Array.Resize(ref mtlist, mtlist.Length + 1);
                        mtlist[mtlist.Length - 1] = yy;
                        smrtc = yy;
                    }
                    else
                    {

                    }


                }

                con.Close();

                checklength = new string[0];
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                DataTable showSessiondt1 = new DataTable();
                string g1 = serialnumber;

                string mtr1 = "";
                ////////////////////////
                string gg1 = "";
                hh = new string[0];
                ar = new string[1] { " " };

                hh = g.Split(' ', '\r');

                mtr1 = hh[0];

                if (hh[1] != "" && hh[2] != "")
                {
                    gg1 = hh[1] + " " + hh[2];
                }
                string query1 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg1 + "'";
                con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string checkindbill2 = (cmd1.ExecuteScalar().ToString());

                string mtrsr = mtlist[0].ToString();

                string query2 = "Select [Index] from LoadSuervay where  [DATEONLY] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());
                showSessiondt1 = new DataTable();
                for (int ii = 0; ii < mtlist.Length; ii++)
                {
                    mtrsr = mtlist[ii].ToString();
                    showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Block Kwh],[Block Kvah],[Avg VOLTAGE(Vr)],[Avg VOLTAGE(Vy)],[Avg VOLTAGE(Vb)],[Avg CURRENT(Ir)],[Avg CURRENT(Iy)],[Avg CURRENT(Ib)] from LoadSuervay WHERE Index = " + checkindbill2 + " AND [DATEONLY] = '" + mtrsr + "' ", con);
                    showSession.Fill(showSessiondt1);
                    DataRow dt11row = showSessiondt1.NewRow();
                    dt11row["Real Time Clock (Date and Time)"] = mtrsr+" "+"--:--";
                    showSessiondt1.Rows.Add(dt11row.ItemArray);

                }
                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                chart1.Visible = true;
                label2.Visible = true;
                button2.Visible = true;
              //  button3.Visible = true;
                int j = 0;
                // int gg = 0;
                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {
                    // if (j < 12)
                    // {
                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string voltR = showSessiondt1.Rows[i][3].ToString();
                    string voltY = showSessiondt1.Rows[i][4].ToString();
                    string voltB = showSessiondt1.Rows[i][5].ToString();
                    string currentR = showSessiondt1.Rows[i][6].ToString();
                    string currentY = showSessiondt1.Rows[i][7].ToString();
                    string currentB = showSessiondt1.Rows[i][8].ToString();

                    if (comboBox3.SelectedIndex == 1)
                    {
                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.31.27.0.255 (I-R)")
                        {
                            chart1.Series[0].Name = "Current Ir";
                            chart1.Series[0].Points.AddXY(stt, currentR);

                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[0].Points[j].Label = "(" + currentR + ")";

                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.51.27.0.255 (I-Y)")
                        {
                            chart1.Series[1].Name = "Current Iy";
                            chart1.Series[1].Points.AddXY(stt, currentY);
                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[1].Points[j].Label = "(" + currentY + ")";
                        }

                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.71.27.0.255 (I-B)")
                        {
                            chart1.Series[2].Name = "Current Ib";
                            chart1.Series[2].Points.AddXY(stt, currentB);
                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                        }



                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Current A";
                    }
                    else if (comboBox3.SelectedIndex == 2)
                    {
                        chart1.Series[0].Points.AddXY(stt, kwh);
                        chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                        chart1.Series[0].Points[j].Label = "(" + kwh + ")";
                        chart1.Series[1].Points.AddXY(stt, kvah);
                        chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                        chart1.Series[1].Points[j].Label = "(" + kvah + ")";
                        //chart1.Series[2].Points.AddXY(stt, currentB);
                        //chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                        //chart1.Series[2].Points[j].Label = "(" + currentB + ")";
                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy ";
                    }
                    else if (comboBox3.SelectedIndex == 0)
                    {
                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.32.27.0.255 (V-RN)")
                        {
                            chart1.Series[0].Name = "Voltage Vr";
                            if (stt == "--:--" && date != "")
                            {
                                chart1.Series[0].Points.AddXY(date, voltR);
                            }
                            else
                            {
                                chart1.Series[0].Points.AddXY(stt, voltR);
                            }
                            chart1.Series[0].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[0].Points[j].Label = "(" + voltR + ")";
                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.52.27.0.255 (V-YN)")
                        {
                            chart1.Series[1].Name = "Voltage Vy";
                            if (stt == "" && date != "")
                            {
                                chart1.Series[1].Points.AddXY(date, voltR);
                            }
                            else
                            {
                                chart1.Series[1].Points.AddXY(stt, voltY);
                            }
                            chart1.Series[1].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[1].Points[j].Label = "(" + voltY + ")";
                        }
                      
                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.72.27.0.255 (V-BN)")
                        {
                            chart1.Series[2].Name = "Voltage Vb";
                            if (stt == "" && date != "")
                            {
                                chart1.Series[2].Points.AddXY(date, voltR);
                            }
                            else
                            {
                                chart1.Series[2].Points.AddXY(stt, voltB);
                            }
                            chart1.Series[2].Points[j].LabelForeColor = Color.Green;
                            chart1.Series[2].Points[j].Label = "(" + voltB + ")";
                        }



                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                      
                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Voltage(V)";
                    }


                
                    label2.Text = mtrsr;
           
                }
                con.Close();
            }
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void label3_Click(object sender, EventArgs e)
        {

        }

        private void button9_Click(object sender, EventArgs e)
        {
            string foldername1 = "DLMSGraph";
            string root = @"C:\AEWBCS\" + foldername1;

            if (!Directory.Exists(@"C:\AEWBCS\" + foldername1))
            {
                Directory.CreateDirectory(@"C:\AEWBCS\" + foldername1);
            }
            try
            {
                //C:\AEWBCS\DLSMRP
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.InitialDirectory = @"c:\AEWBCS\DLMSGraph";
                sfd.Filter = "All files (*.*)|*.*|All files (*.*)|*.*";
                sfd.FilterIndex = 2;
                sfd.RestoreDirectory = true;
                string fname = "ld";
                sfd.FileName = @"C:\AEWBCS\DLMSGraph\ld";
                //   if (sfd.ShowDialog() == DialogResult.OK)
                fname = sfd.FileName + ".png";
                string login = "";
                string passWd = "";
                chart1.SaveImage(fname, ImageFormat.Png);
                string mtrnoo = serialnumber;
                string reporttype = "Load Survey Graph";
                string reportprivew = "show";
                string[] reports = new string[0];
                string[] hh = new string[0];
                string gg = "";
                string[] ar = new string[1] { " " };

                hh = mtrnoo.Split(' ', '\r');

                string mtr = hh[0];
                if (hh[2] == "")
                {
                    gg = hh[1] + "  " + hh[3];
                }
                else
                {
                    gg = hh[1] + " " + hh[2];
                }
                con = new OleDbConnection(ConnectionString);
                con.Open();
              string  dbQuery = "DELETE * FROM loadsurveygraph";///loadSurvaeygraph
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "' AND [MeterSerialNo]= '"+mtr+"'";

                OleDbCommand cmd1 = new OleDbCommand(query, con);
                string BillIndex = (cmd1.ExecuteScalar().ToString());

                

              string  IndexValue = "INSERT INTO loadsurveygraph ([SERIAL NO],[Real Time Clock (Date and Time)],[Voltage],[Index]) VALUES('" + mtr + "','" + gg + "','" + fname + "'," + BillIndex + ")";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteScalar();
                con.Close();
                Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                bb.Show();

            }
            catch (Exception e1)
            { MessageBox.Show(e1.Message); }
        }

        private void button10_Click(object sender, EventArgs e)
        {
            string reportype = "loadSurvey";
            Gridview hh = new Gridview(serialnumber, reportype);
            hh.Show();
        }

        private void radioButton6_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton6.Checked)
            {
                dateTimePicker1.Visible = true;
                radioButton4.Checked = false;
                radioButton5.Checked = false;
                radioButton3.Checked = false;
                comboBox4.Text = "";
                comboBox5.Text = "";
                comboBox6.Text = "";
                comboBox4.Items.Clear();
                comboBox5.Items.Clear();
                comboBox6.Items.Clear();
              
                comboBox4.Visible = false;
                comboBox5.Visible = false;
                comboBox6.Visible = false;
                
            }
        }

        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {
            comboBox6.Items.Clear();
            if (comboBox5.SelectedIndex != -1)
            {
                string months = comboBox5.SelectedItem.ToString();
                string[] monthsplit = new string[0];
                monthsplit = months.Split(' ', '\r');
                int iMonthNo = Convert.ToDateTime("01-" + monthsplit[0] + "-2011").Month;
                Int32 yy = Convert.ToInt32(monthsplit[1]);
                Int32 div = yy%4;
                //if (div == 0)
                //{
                //}
                if (iMonthNo == 1 || iMonthNo == 3 || iMonthNo == 5 || iMonthNo == 7 || iMonthNo == 8 || iMonthNo == 10 || iMonthNo == 12)
                {
                    comboBox6.Items.Add("Week1 1-7");
                    comboBox6.Items.Add("Week2 8-15");
                    comboBox6.Items.Add("Week3 16-23");
                    comboBox6.Items.Add("Week4 24-31");
                }
                if (iMonthNo == 4 || iMonthNo == 6 || iMonthNo == 9 || iMonthNo == 11)
                {
                    comboBox6.Items.Add("Week1 1-7");
                    comboBox6.Items.Add("Week2 8-14");
                    comboBox6.Items.Add("Week3 15-22");
                    comboBox6.Items.Add("Week4 23-30");
                }
                if (iMonthNo == 2&&div==0)
                {
                    comboBox6.Items.Add("Week1 1-7");
                    comboBox6.Items.Add("Week2 8-14");
                    comboBox6.Items.Add("Week3 15-21");
                    comboBox6.Items.Add("Week4 22-29");
                }
                if (iMonthNo == 2 && div != 0)
                {
                    comboBox6.Items.Add("Week1 1-7");
                    comboBox6.Items.Add("Week2 8-14");
                    comboBox6.Items.Add("Week3 15-21");
                    comboBox6.Items.Add("Week4 22-28");
                }
            }
        }
        string [] weeksdate = new string[0];
        private void comboBox6_SelectedIndexChanged(object sender, EventArgs e)
        {
          //  mtlist = new string[0];
               string[] weeks = new string[0];
               string[] subweeks = new string[0];
               weeks = comboBox6.SelectedItem.ToString().Split(' ', '\r');
               subweeks = weeks[1].ToString().Split('-', '\r');
            string g = serialnumber.ToString();
            string mtr = "";

            string gg = "";
            string[] hh = new string[0];
            string[] ar = new string[1] { " " };

            hh = g.Split(' ', '\r');

            mtr = hh[0];

            if (hh[1] != "" && hh[2] != "")
            {
                gg = hh[1] + " " + hh[2];
            }
            string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
            con.Open();
            OleDbCommand cmd = new OleDbCommand(query, con);
            string checkindbill1 = (cmd.ExecuteScalar().ToString());
            OleDbDataAdapter showSession = new OleDbDataAdapter("select  distinct DATEONLY  from LoadSuervay WHERE Index = " + checkindbill1 + " order by [DATEONLY] DESC", con);

            DataTable showSessiondt = new DataTable();
            showSession.Fill(showSessiondt);
            string[] upmt = new string[0];
            string smrtc = "";
            foreach (DataRow row in showSessiondt.Rows)
            {
                string yy = row["DATEONLY"].ToString();

                if ((smrtc == "" || smrtc != yy) && yy != "")
                {
                    Int64 seconds = Convert.ToInt64(yy);
                    DateTime date3, date2;
                    date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                    date2 = date2.AddSeconds(seconds);
                    string lastdate = date2.ToShortDateString();
                    lastdate = lastdate.Replace('-', '/');
                    Int32 Mfgdate = Convert.ToInt32(lastdate.Substring(0, 2).ToString());
                    Int32 MfgMonth = Convert.ToInt32(lastdate.Substring(3, 2).ToString());
                    Int32 MfgYear = Convert.ToInt32(lastdate.Substring(6, 4).ToString());
                    string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                    string Mfg = MFGMonthValToUpdate+" " + MfgYear;

                    if (Mfg == comboBox5.SelectedItem.ToString() && Mfgdate >= Convert.ToInt32(subweeks[0]) && Mfgdate <= Convert.ToInt32(subweeks[1]))
                    {
                        Array.Resize(ref weeksdate, weeksdate.Length + 1);
                        weeksdate[weeksdate.Length - 1] = yy;
                    }
                    smrtc = yy;
                }
                else
                {

                }


            }
        }
     
     
    }

}

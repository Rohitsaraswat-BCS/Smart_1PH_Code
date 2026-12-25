using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO.Ports;
using System.IO;
using System.Data.OleDb;
using System.Globalization;
using System.Windows.Forms.DataVisualization.Charting;
using System.Drawing.Imaging;
using System.Configuration;


namespace dlsm
{
    public partial class DailyGraph : Form
    {
        public DailyGraph( string mtrno)
        {
            serialnumber = mtrno;
            InitializeComponent();
        }
        string serialnumber = "";
      //  string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        // string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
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
                checkBox4.Visible = true;
                checkBox1.Text = "1.0.1.8.0.255 (kWh)(I)";
                checkBox2.Text = "1.0.9.8.0.255 (kVAh)(I)";
                checkBox3.Text = "1.0.5.8.0.255 (kVArh Lag)(I)";
                checkBox4.Text = "1.0.8.8.0.255 (kVArh Lead)(I)";
            }
            if (comboBox3.SelectedIndex == 1)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = false;
                checkBox4.Visible = false;
                checkBox1.Text = "Demand Kw (I)";
                checkBox2.Text = "Demand Kva (I)";
                
            }
            if (comboBox3.SelectedIndex == 2)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = true;
                checkBox4.Visible = true;
                checkBox1.Text = "1.0.2.8.0.255 (kWh)(E)";
                checkBox2.Text = "1.0.10.8.0.255 (kVAh)(E)";
                checkBox3.Text = "1.0.7.8.0.255 (kVArh Lag)(E)";
                checkBox4.Text = "1.0.6.8.0.255 (kVArh Lead)(E)";
            }
            if (comboBox3.SelectedIndex == 3)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = false;
                checkBox4.Visible = false;
                checkBox1.Text = "Demand Kw (E)";
               
                checkBox2.Text = "Demand Kva (E)";

            }
            if (comboBox3.SelectedIndex == 2)
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = false;
                checkBox4.Visible = false;
                checkBox1.Text = "0.128.175.128.128.255";
                checkBox2.Text = "0.128.176.128.128.255";
                checkBox3.Text = "";
                checkBox4.Text = "";
            }
            //if (comboBox3.SelectedIndex == 1)
            //{
            //    checkBox1.Visible = true;
            //    checkBox2.Visible = true;
            //    checkBox3.Visible = true;
            //    checkBox1.Text = "1.0.31.27.0.255 (I-R)";
            //    checkBox2.Text = "1.0.51.27.0.255 (I-Y)";
            //    checkBox3.Text = "1.0.71.27.0.255 (I-B)";
            //}
        }

        private void chart1_Move(object sender, EventArgs e)
        {
           // string gg = chart1.Series[0].Points.ToString();
        }

        private void chart1_CursorPositionChanged(object sender, System.Windows.Forms.DataVisualization.Charting.CursorEventArgs e)
        {
            string gg = chart1.Series[0].Points.ToString();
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
                //radioButton4.Checked = false;
                //radioButton4.Checked = false;
                radioButton4.Checked = false;
                radioButton5.Checked = false;
                radioButton6.Checked = false;
                dateTimePicker1.Visible = false;
                comboBox5.Text = "";
                comboBox6.Text = "";
                comboBox4.Text = "";
                comboBox5.Items.Clear();
                comboBox6.Items.Clear();
                comboBox4.Items.Clear();
                comboBox5.Visible = false;
                comboBox6.Visible = false;
                comboBox4.Visible = false;
                
            }
            //if(
        }

        private void radioButton4_CheckedChanged(object sender, EventArgs e)
        {
            //if (radioButton4.Checked == true)
            //{
            //    //radioButton3.Checked = false;
            //    //radioButton5.Checked = false;
            //}
        }

        private void radioButton5_CheckedChanged(object sender, EventArgs e)
        {
            //if (radioButton5.Checked == true)
            //{
            //    radioButton4.Checked = false;
            //    radioButton3.Checked = false;
            //}
        }
        ToolTip tt = null;
        Point tl = Point.Empty;
        private void chart1_MouseMove(object sender, MouseEventArgs e)
        {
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
                int j = Convert.ToInt32(hhh[0]);
                label10.Text = chart1.Series[0].Points[j].AxisLabel.ToString();
                label9.Text = label2.Text;
                 if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)")
                 {

                     label11.Text =  "kWh-    "+chart1.Series[0].Points[j].YValues[0].ToString();
                 }
                 if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)")
                 {
                     label12.Text = "kVAh-     "+chart1.Series[1].Points[j].YValues[0].ToString();
                 }
                 if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)")
                 {
                     label13.Text = "kVArh Lag-  "+chart1.Series[2].Points[j].YValues[0].ToString();
                 }

                 if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.8.0.255 (kVArh Lead)")
                 {
                     label14.Text = "kVArh Lead-  "+chart1.Series[3].Points[j].YValues[0].ToString();
                 }
            }
            /////*******************1*******************************
            //ChartArea ca = chart1.ChartAreas[0];

            //HitTestResult result = chart1.HitTest(e.X, e.Y);
            //if (result.ChartElementType == ChartElementType.DataPoint)
            //{
            //    this.Cursor = Cursors.Hand;
            //    label9.Text = chart1.Series[0].Points[result.PointIndex].YValues[0].ToString();
               
               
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
           // tt = new ToolTip();
        //    HitTestResult result = chart1.HitTest(e.X, e.Y);
          
           //if (result.ChartElementType == ChartElementType.DataPoint)
           // {
           //     label9.Text = label2.Text;
           //     label10.Text = chart1.Series[0].Points[result.PointIndex].AxisLabel.ToString();
           //     if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)")
           //     {
                   
           //         label11.Text = chart1.Series[0].Points[result.PointIndex].YValues[0].ToString();
           //     }
           //     if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)")
           //     {
           //         label12.Text = chart1.Series[1].Points[result.PointIndex].YValues[0].ToString();
           //     }
           //     if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)")
           //     {
           //         label13.Text = chart1.Series[2].Points[result.PointIndex].YValues[0].ToString();
           //     }

           //     if (checkBox1.Checked == true && checkBox1.Text == "1.0.8.8.0.255 (kVArh Lead)")
           //     {
           //         label14.Text = chart1.Series[0].Points[result.PointIndex].YValues[0].ToString();
           //     }
               
              //  tt.SetToolTip(chart1, string.Format("X={0} ; Z={1}", label9.Text, label10.Text));
                //   tl = e.Location;
                //label9.Text = chart1.Series[2].Points[result.PointIndex].AxisLabel.ToString();   //this line is not right,i dont konw why,other is ok...
                //label10.Text = chart1.Series[0].Points[result.PointIndex].AxisLabel.ToString();
                //label11.Text = chart1.Series[1].Points[result.PointIndex].AxisLabel.ToString();
                //label12.Text = chart1.Series[2].Points[result.PointIndex].AxisLabel.ToString();

            //}
            //else
            //{
            //    label9.Text = "";
            //    label10.Text = "";
            //    label11.Text = "";
            //    label12.Text = "";
            //    label13.Text = "";
            //}
        }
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
        public void exportkwh()
        {
            label2.Text = "DATE";
            label4.Visible = true;
            label4.Text = "Day Load Graph";
            Int32 evt = 0;
            mtlist = new string[0];
            repat = false;
            con = new OleDbConnection(ConnectionString);
            if (comboBox3.SelectedIndex == 0 && serialnumber != "")
            {
                chart1.Series[0].IsVisibleInLegend = false;
                chart1.Series[1].IsVisibleInLegend = false;
                chart1.Series[2].IsVisibleInLegend = false;
                chart1.Series[3].IsVisibleInLegend = false;

                if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;

                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }

                if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;

                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }







                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

                if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    evt++;
                }
                if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    evt++;
                }

            }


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

                OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + " ORDER BY Timesec DESC", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string[] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["Real Time Clock (Date and Time)"].ToString();
                    string yyy = yy.Substring(0, 10).ToString();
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
                chart1.Series[3].Points.Clear();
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

                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);

                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                chart1.Visible = true;
                label2.Visible = true;

                int j = 0;

                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {

                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string kwE = showSessiondt1.Rows[i]["Maxkwhexport"].ToString();
                    string kvaE = showSessiondt1.Rows[i]["Maxkvahexport"].ToString();

                    if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                    {
                        if ((comboBox3.SelectedIndex == 2 && kwE == "-.--") || (comboBox3.SelectedIndex == 3 && kvaE == "-.--"))
                        {
                            MessageBox.Show("There is no Demand Data...");
                        }
                        for (Int32 et = 0; et <= evt; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[et].Name = "kWh";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[et].Name = "kVAh";

                                chart1.Series[et].Points.AddXY(stt, kvah);


                                et++;
                            }

                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                            {
                                chart1.Series[et].Name = "Demand Kva (E)";

                                chart1.Series[et].Points.AddXY(stt, kvaE);


                                et++;
                            }



                            if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                            {
                                chart1.Series[et].Name = "Demand Kw (E)";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwE);


                                et++;
                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lag";

                                chart1.Series[et].Points.AddXY(stt, kvarhlag);


                                et++;
                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lead";

                                chart1.Series[et].Points.AddXY(stt, kvarhlead);


                                et++;
                            }
                        }

                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1;


                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                    }

                    label2.Text = mtrsr;


                }
                con.Close();
            }
            else if (radioButton4.Checked == true)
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

                OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + " ORDER BY Timesec DESC", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string[] upmt = new string[0];
                string smrtc = "";
                // string dtt = dateTimePicker1.Value.ToShortDateString() + " " + "00:00";

                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["Real Time Clock (Date and Time)"].ToString();

                    if ((smrtc == "" || smrtc != yy) && yy != "")
                    {

                        Int32 MfgMonth = Convert.ToInt32(yy.Substring(3, 2).ToString());
                        Int32 MfgYear = Convert.ToInt32(yy.Substring(6, 4).ToString());
                        string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                        string Mfg = MFGMonthValToUpdate + " " + MfgYear;

                        if (Mfg == comboBox4.SelectedItem.ToString())
                        {
                            Array.Resize(ref mtlist, mtlist.Length + 1);
                            mtlist[mtlist.Length - 1] = yy;
                        }
                        smrtc = yy;
                    }

                }

                con.Close();

                checklength = new string[0];
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                chart1.Series[3].Points.Clear();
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

                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);

                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                chart1.Visible = true;
                label2.Visible = true;

                int j = 0;

                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {

                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();


                    string kwE = showSessiondt1.Rows[i]["Maxkwhexport"].ToString();
                    string kvaE = showSessiondt1.Rows[i]["Maxkvahexport"].ToString();

                    if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                    {
                        if ((comboBox3.SelectedIndex == 2 && kwE == "-.--") || (comboBox3.SelectedIndex == 3 && kvaE == "-.--"))
                        {
                            MessageBox.Show("There is no Demand Data...");
                        }
                        for (Int32 et = 0; et < evt; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[et].Name = "kWh";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                            {
                                chart1.Series[et].Name = "Demand Kva (E)";

                                chart1.Series[et].Points.AddXY(stt, kvaE);


                                et++;
                            }



                            if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                            {
                                chart1.Series[et].Name = "Demand Kw (E)";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwE);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[et].Name = "kVAh";

                                chart1.Series[et].Points.AddXY(stt, kvah);

                                et++;
                            }

                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lag";

                                chart1.Series[et].Points.AddXY(stt, kvarhlag);


                                et++;
                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lead";

                                chart1.Series[et].Points.AddXY(stt, kvarhlead);


                                et++;
                            }
                        }

                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1;


                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                    }

                    label2.Text = mtrsr;


                }
                con.Close();
            }
            else if (radioButton5.Checked == true)
            {
                if (weeksdate.Length > 1)
                {
                    Array.Resize(ref mtlist, weeksdate.Length);
                    Array.Copy(weeksdate, mtlist, weeksdate.Length);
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

                    OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + "", con);
                    DataTable showSessiondt = new DataTable();
                    showSession.Fill(showSessiondt);
                    string[] upmt = new string[0];
                    string smrtc = "";


                    con.Close();

                    checklength = new string[0];
                    chart1.Series[0].Points.Clear();
                    chart1.Series[1].Points.Clear();
                    chart1.Series[2].Points.Clear();
                    chart1.Series[3].Points.Clear();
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

                    string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                    //    con.Open();
                    OleDbCommand cmd2 = new OleDbCommand(query2, con);
                    string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                    showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                    showSessiondt1 = new DataTable();
                    showSession.Fill(showSessiondt1);

                    string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                    chart1.Visible = true;
                    label2.Visible = true;

                    int j = 0;

                    for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                    {

                        string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                        string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                        string kwh = showSessiondt1.Rows[i][1].ToString();
                        string kvah = showSessiondt1.Rows[i][2].ToString();
                        string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                        string kvarhlead = showSessiondt1.Rows[i][4].ToString();

                        string kwE = showSessiondt1.Rows[i]["Maxkwhexport"].ToString();
                        string kvaE = showSessiondt1.Rows[i]["Maxkvahexport"].ToString();
                        if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                        {
                            if ((comboBox3.SelectedIndex == 2 && kwE == "-.--") || (comboBox3.SelectedIndex == 3 && kvaE == "-.--"))
                            {
                                MessageBox.Show("There is no Demand Data...");
                            }
                            for (Int32 et = 0; et < evt; et++)
                            {
                                if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                                {
                                    chart1.Series[et].Name = "kWh";

                                    chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                    et++;
                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                                {
                                    chart1.Series[et].Name = "kVAh";

                                    chart1.Series[et].Points.AddXY(stt, kvah);

                                    et++;
                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                                {
                                    chart1.Series[et].Name = "Demand Kva (E)";

                                    chart1.Series[et].Points.AddXY(stt, kvaE);


                                    et++;
                                }



                                if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                                {
                                    chart1.Series[et].Name = "Demand Kw (E)";

                                    chart1.Series[et].Points.AddXY(date + " " + stt, kwE);


                                    et++;
                                }
                                if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                                {
                                    chart1.Series[et].Name = "kVArh Lag";

                                    chart1.Series[et].Points.AddXY(stt, kvarhlag);


                                    et++;
                                }
                                if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                                {
                                    chart1.Series[et].Name = "kVArh Lead";

                                    chart1.Series[et].Points.AddXY(stt, kvarhlead);


                                    et++;
                                }
                            }

                            Array.Resize(ref checklength, checklength.Length + 1);
                            checklength[checklength.Length - 1] = kwh;

                            chart1.ChartAreas[0].AxisX.Interval = 1;


                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                        }

                        label2.Text = mtrsr;


                    }
                    con.Close();
                }
                else
                {
                    MessageBox.Show("There is no DayLoad data in this Week...");
                }
            }
            else if (radioButton6.Checked == true)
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

                OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string[] upmt = new string[0];
                string smrtc = "";
                string dtt = dateTimePicker1.Value.ToShortDateString() + " " + "00:00";

                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["Real Time Clock (Date and Time)"].ToString();
                    string yyy = yy.Substring(0, 10).ToString();
                    if ((smrtc == "" || smrtc != yy) && yy != "" && dtt == yy)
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
                chart1.Series[3].Points.Clear();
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

                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);

                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                chart1.Visible = true;
                label2.Visible = true;

                int j = 0;

                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {

                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();

                    string kwE = showSessiondt1.Rows[i]["Maxkwhexport"].ToString();
                    string kvaE = showSessiondt1.Rows[i]["Maxkvahexport"].ToString();
                    if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                    {
                        if ((comboBox3.SelectedIndex == 2 && kwE == "-.--") || (comboBox3.SelectedIndex == 3 && kvaE == "-.--"))
                        {
                            MessageBox.Show("There is no Demand Data...");
                        }
                        for (Int32 et = 0; et < evt; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[et].Name = "kWh";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[et].Name = "kVAh";

                                chart1.Series[et].Points.AddXY(stt, kvah);

                                et++;
                            }

                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                            {
                                chart1.Series[et].Name = "Demand Kva (E)";

                                chart1.Series[et].Points.AddXY(stt, kvaE);


                                et++;
                            }



                            if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                            {
                                chart1.Series[et].Name = "Demand Kw (E)";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwE);


                                et++;
                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lag";

                                chart1.Series[et].Points.AddXY(stt, kvarhlag);


                                et++;
                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lead";

                                chart1.Series[et].Points.AddXY(stt, kvarhlead);


                                et++;
                            }
                        }

                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1;


                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                    }

                    label2.Text = mtrsr;


                }
                con.Close();
            }
        }
        public void nosupplyload()
        {
            label2.Text = "DATE";
            label4.Visible = true;
            label4.Text = "Day Load Graph";
            Int32 evt = 0;
            mtlist = new string[0];
            repat = false;
            con = new OleDbConnection(ConnectionString);
            if (comboBox3.SelectedIndex == 2 && serialnumber != "")
            {
                chart1.Series[0].IsVisibleInLegend = false;
                chart1.Series[1].IsVisibleInLegend = false;
                chart1.Series[2].IsVisibleInLegend = false;
                chart1.Series[3].IsVisibleInLegend = false;

                if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;

                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

                
             

            }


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

                OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + " ORDER BY Timesec DESC", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string[] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["Real Time Clock (Date and Time)"].ToString();
                    string yyy = yy.Substring(0, 10).ToString();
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
                chart1.Series[3].Points.Clear();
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

                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[No Supply],[No Load] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);

                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                chart1.Visible = true;
                label2.Visible = true;

                int j = 0;

                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {

                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string nosupply = showSessiondt1.Rows[i][5].ToString();
                    string noload = showSessiondt1.Rows[i][6].ToString();
                    if (comboBox3.SelectedIndex == 2)
                    {
                        for (Int32 et = 0; et <= evt; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                            {
                                chart1.Series[et].Name = "No Supply";

                                chart1.Series[et].Points.AddXY(date + " " + stt, nosupply);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                            {
                                chart1.Series[et].Name = "No Load";

                                chart1.Series[et].Points.AddXY(stt, noload);


                                et++;
                            }

                           
                           
                        }


                        chart1.ChartAreas[0].AxisX.Interval = 1;


                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Supply/Load";
                    }

                    label2.Text = mtrsr;


                }
                con.Close();
            }
            else if (radioButton4.Checked == true)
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

                OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + " ORDER BY Timesec DESC", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string[] upmt = new string[0];
                string smrtc = "";
                // string dtt = dateTimePicker1.Value.ToShortDateString() + " " + "00:00";

                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["Real Time Clock (Date and Time)"].ToString();

                    if ((smrtc == "" || smrtc != yy) && yy != "")
                    {

                        Int32 MfgMonth = Convert.ToInt32(yy.Substring(3, 2).ToString());
                        Int32 MfgYear = Convert.ToInt32(yy.Substring(6, 4).ToString());
                        string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                        string Mfg = MFGMonthValToUpdate + " " + MfgYear;

                        if (Mfg == comboBox4.SelectedItem.ToString())
                        {
                            Array.Resize(ref mtlist, mtlist.Length + 1);
                            mtlist[mtlist.Length - 1] = yy;
                        }
                        smrtc = yy;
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

                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[No Supply],[No Load] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);

                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                chart1.Visible = true;
                label2.Visible = true;

                int j = 0;

                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {

                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string nosupply = showSessiondt1.Rows[i][5].ToString();
                    string noload = showSessiondt1.Rows[i][6].ToString();
                    if (comboBox3.SelectedIndex == 2)
                    {
                        for (Int32 et = 0; et < evt; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                            {
                                chart1.Series[et].Name = "No Supply";

                                chart1.Series[et].Points.AddXY(date + " " + stt, nosupply);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                            {
                                chart1.Series[et].Name = "No Load";

                                chart1.Series[et].Points.AddXY(stt, noload);

                                et++;
                            }

                        }


                        chart1.ChartAreas[0].AxisX.Interval = 1;


                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Supply/Load";
                    }

                    label2.Text = mtrsr;


                }
                con.Close();
            }
            else if (radioButton5.Checked == true)
            {
                if (weeksdate.Length > 1)
                {
                    Array.Resize(ref mtlist, weeksdate.Length);
                    Array.Copy(weeksdate, mtlist, weeksdate.Length);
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

                    OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + "", con);
                    DataTable showSessiondt = new DataTable();
                    showSession.Fill(showSessiondt);
                    string[] upmt = new string[0];
                    string smrtc = "";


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

                    string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                    //    con.Open();
                    OleDbCommand cmd2 = new OleDbCommand(query2, con);
                    string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                    showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[No Supply],[No Load] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                    showSessiondt1 = new DataTable();
                    showSession.Fill(showSessiondt1);

                    string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                    chart1.Visible = true;
                    label2.Visible = true;

                    int j = 0;

                    for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                    {

                        string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                        string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                        string kwh = showSessiondt1.Rows[i][1].ToString();
                        string kvah = showSessiondt1.Rows[i][2].ToString();
                        string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                        string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                        string nosupply = showSessiondt1.Rows[i][5].ToString();
                        string noload = showSessiondt1.Rows[i][6].ToString();
                        if (comboBox3.SelectedIndex == 2)
                        {
                            for (Int32 et = 0; et < evt; et++)
                            {
                                if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                                {
                                    chart1.Series[et].Name = "No Supply";

                                    chart1.Series[et].Points.AddXY(date + " " + stt, nosupply);


                                    et++;
                                }
                                if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                                {
                                    chart1.Series[et].Name = "No Load";

                                    chart1.Series[et].Points.AddXY(stt, noload);

                                    et++;
                                }

                             
                            }

                          

                            chart1.ChartAreas[0].AxisX.Interval = 1;


                            chart1.Series[0].ChartArea = "ChartArea1";
                            chart1.ChartAreas["ChartArea1"].AxisY.Title = "Supply/Load";
                        }

                        label2.Text = mtrsr;


                    }
                    con.Close();
                }
                else
                {
                    MessageBox.Show("There is no DayLoad data in this Week...");
                }
            }
            else if (radioButton6.Checked == true)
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

                OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                string[] upmt = new string[0];
                string smrtc = "";
                string dtt = dateTimePicker1.Value.ToShortDateString() + " " + "00:00";

                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["Real Time Clock (Date and Time)"].ToString();
                    string yyy = yy.Substring(0, 10).ToString();
                    if ((smrtc == "" || smrtc != yy) && yy != "" && dtt == yy)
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

                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                //    con.Open();
                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[No Supply],[No Load] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);

                string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                chart1.Visible = true;
                label2.Visible = true;

                int j = 0;

                for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                {

                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string nosupply = showSessiondt1.Rows[i][5].ToString();
                    string noload = showSessiondt1.Rows[i][6].ToString();
                    if (comboBox3.SelectedIndex == 2)
                    {
                        for (Int32 et = 0; et < evt; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                            {
                                chart1.Series[et].Name = "No Supply";

                                chart1.Series[et].Points.AddXY(date + " " + stt, nosupply);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                            {
                                chart1.Series[et].Name = "No Load";

                                chart1.Series[et].Points.AddXY(stt, noload);

                                et++;
                            }

                          
                        }


                        chart1.ChartAreas[0].AxisX.Interval = 1;


                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Supply/Load";
                    }

                    label2.Text = mtrsr;


                }
                con.Close();
            }
        }
        public void onsupply()
        {
            label2.Text = "DATE";
            label4.Visible = true;
            label4.Text = "Day Load Graph";
            Int32 evt = 0;
            mtlist = new string[0];
            repat = false;
            con = new OleDbConnection(ConnectionString);
            if (comboBox3.SelectedIndex == 2 && serialnumber != "")
            {
                chart1.Series[0].IsVisibleInLegend = false;
                chart1.Series[1].IsVisibleInLegend = false;
                chart1.Series[2].IsVisibleInLegend = false;
                chart1.Series[3].IsVisibleInLegend = false;

                if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;

                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

              
                

            }
        }
        private void button5_Click(object sender, EventArgs e)
        {
         //   if (!checkBox1.Checked && !checkBox2.Checked && !checkBox3.Checked && !checkBox4.Checked)
        //    {
                if (comboBox3.SelectedIndex == 0 || comboBox3.SelectedIndex == 1)
                {
                    label2.Text = "DATE";
                    label4.Visible = true;
                    label4.Text = "Day Load Graph";
                    Int32 evt = 0;
                    mtlist = new string[0];
                    repat = false;
                    con = new OleDbConnection(ConnectionString);
                    if (comboBox3.SelectedIndex == 0 && serialnumber != "")
                    {
                        chart1.Series[0].IsVisibleInLegend = false;
                        chart1.Series[1].IsVisibleInLegend = false;
                        chart1.Series[2].IsVisibleInLegend = false;
                        chart1.Series[3].IsVisibleInLegend = false;

                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DarkSlateGray;

                            }
                            else
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DarkSlateGray;
                            }
                            evt++;
                        }
                        if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DarkSlateGray;

                            }
                            else
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DarkSlateGray;
                            }
                            evt++;
                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DeepSkyBlue;
                            }
                            else
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DeepSkyBlue;
                            }
                            evt++;
                        }
                        if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DeepSkyBlue;
                            }
                            else
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DeepSkyBlue;
                            }
                            evt++;
                        }
                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.Crimson;
                            }
                            else
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.Crimson;
                            }
                            evt++;
                        }
                        if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                        {
                            if (radioButton2.Checked == true)
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DarkMagenta;
                            }
                            else
                            {
                                chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                                chart1.Series[evt].IsVisibleInLegend = true;
                                chart1.Series[evt].Color = Color.DarkMagenta;
                            }
                            evt++;
                        }

                    }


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

                        OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + " ORDER BY Timesec DESC", con);
                        DataTable showSessiondt = new DataTable();
                        showSession.Fill(showSessiondt);
                        string[] upmt = new string[0];
                        string smrtc = "";
                        foreach (DataRow row in showSessiondt.Rows)
                        {
                            string yy = row["Real Time Clock (Date and Time)"].ToString();
                            string yyy = yy.Substring(0, 10).ToString();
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
                        chart1.Series[3].Points.Clear();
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

                        string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";

                        OleDbCommand cmd2 = new OleDbCommand(query2, con);
                        string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                        showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(I)],[Cumulative Energy kVAh(I)],[Cumulative Energy KVARH LAG(I)],[Cumulative Energy KVARH LEAD(I)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                        showSessiondt1 = new DataTable();
                        showSession.Fill(showSessiondt1);

                        string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                        chart1.Visible = true;
                        label2.Visible = true;

                        int j = 0;

                        for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                        {

                            string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                            string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                            string kwh = showSessiondt1.Rows[i][1].ToString();
                            string kvah = showSessiondt1.Rows[i][2].ToString();
                            string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                            string kvarhlead = showSessiondt1.Rows[i][4].ToString();

                            string kwi = showSessiondt1.Rows[i]["Maxkwh"].ToString();
                            string kvai = showSessiondt1.Rows[i]["Maxkvah"].ToString();
                            if (comboBox3.SelectedIndex == 0 || comboBox3.SelectedIndex == 1)
                            {
                                if ((comboBox3.SelectedIndex == 1 && kwi == "-.--") || (comboBox3.SelectedIndex == 1 && kvai == "-.--"))
                                {
                                    MessageBox.Show("There is no Demand Data...");
                                }
                                for (Int32 et = 0; et <= evt; et++)
                                {
                                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                                    {
                                        chart1.Series[et].Name = "kWh";

                                        chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                        et++;
                                    }
                                    if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                                    {
                                        chart1.Series[et].Name = "kW";

                                        chart1.Series[et].Points.AddXY(date + " " + stt, kwi);


                                        et++;
                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                                    {
                                        chart1.Series[et].Name = "kVAh";

                                        chart1.Series[et].Points.AddXY(stt, kvah);


                                        et++;
                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                                    {
                                        chart1.Series[et].Name = "kVA";

                                        chart1.Series[et].Points.AddXY(stt, kvai);


                                        et++;
                                    }
                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                                    {
                                        chart1.Series[et].Name = "kVArh Lag";

                                        chart1.Series[et].Points.AddXY(stt, kvarhlag);


                                        et++;
                                    }
                                    if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                                    {
                                        chart1.Series[et].Name = "kVArh Lead";

                                        chart1.Series[et].Points.AddXY(stt, kvarhlead);


                                        et++;
                                    }
                                }

                                Array.Resize(ref checklength, checklength.Length + 1);
                                checklength[checklength.Length - 1] = kwh;

                                chart1.ChartAreas[0].AxisX.Interval = 1;


                                chart1.Series[0].ChartArea = "ChartArea1";
                                chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                            }

                            label2.Text = mtrsr;


                        }
                        con.Close();
                    }
                    else if (radioButton4.Checked == true)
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

                        OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + " ORDER BY Timesec DESC", con);
                        DataTable showSessiondt = new DataTable();
                        showSession.Fill(showSessiondt);
                        string[] upmt = new string[0];
                        string smrtc = "";
                        // string dtt = dateTimePicker1.Value.ToShortDateString() + " " + "00:00";

                        foreach (DataRow row in showSessiondt.Rows)
                        {
                            string yy = row["Real Time Clock (Date and Time)"].ToString();

                            if ((smrtc == "" || smrtc != yy) && yy != "")
                            {

                                Int32 MfgMonth = Convert.ToInt32(yy.Substring(3, 2).ToString());
                                Int32 MfgYear = Convert.ToInt32(yy.Substring(6, 4).ToString());
                                string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                                string Mfg = MFGMonthValToUpdate + " " + MfgYear;

                                if (Mfg == comboBox4.SelectedItem.ToString())
                                {
                                    Array.Resize(ref mtlist, mtlist.Length + 1);
                                    mtlist[mtlist.Length - 1] = yy;
                                }
                                smrtc = yy;
                            }

                        }

                        con.Close();

                        checklength = new string[0];
                        chart1.Series[0].Points.Clear();
                        chart1.Series[1].Points.Clear();
                        chart1.Series[2].Points.Clear();
                        chart1.Series[3].Points.Clear();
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

                        string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                        //    con.Open();
                        OleDbCommand cmd2 = new OleDbCommand(query2, con);
                        string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                        showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(I)],[Cumulative Energy kVAh(I)],[Cumulative Energy KVARH LAG(I)],[Cumulative Energy KVARH LEAD(I)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                        showSessiondt1 = new DataTable();
                        showSession.Fill(showSessiondt1);

                        string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                        chart1.Visible = true;
                        label2.Visible = true;

                        int j = 0;

                        for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                        {

                            string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                            string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                            string kwh = showSessiondt1.Rows[i][1].ToString();
                            string kvah = showSessiondt1.Rows[i][2].ToString();
                            string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                            string kvarhlead = showSessiondt1.Rows[i][4].ToString();

                            string kwi = showSessiondt1.Rows[i]["Maxkwh"].ToString();
                            string kvai = showSessiondt1.Rows[i]["Maxkvah"].ToString();
                            if (comboBox3.SelectedIndex == 0 || comboBox3.SelectedIndex == 1)
                            {
                                if ((comboBox3.SelectedIndex == 1 && kwi == "-.--") || (comboBox3.SelectedIndex == 1 && kvai == "-.--"))
                                {
                                    MessageBox.Show("There is no Demand Data...");
                                }
                                for (Int32 et = 0; et < evt; et++)
                                {
                                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                                    {
                                        chart1.Series[et].Name = "kWh";

                                        chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                        et++;
                                    }
                                    if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                                    {
                                        chart1.Series[et].Name = "kW";

                                        chart1.Series[et].Points.AddXY(date + " " + stt, kwi);


                                        et++;
                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                                    {
                                        chart1.Series[et].Name = "kVAh";

                                        chart1.Series[et].Points.AddXY(stt, kvah);

                                        et++;
                                    }
                                    if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                                    {
                                        chart1.Series[et].Name = "kVA";

                                        chart1.Series[et].Points.AddXY(stt, kvai);


                                        et++;
                                    }

                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                                    {
                                        chart1.Series[et].Name = "kVArh Lag";

                                        chart1.Series[et].Points.AddXY(stt, kvarhlag);


                                        et++;
                                    }
                                    if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                                    {
                                        chart1.Series[et].Name = "kVArh Lead";

                                        chart1.Series[et].Points.AddXY(stt, kvarhlead);


                                        et++;
                                    }
                                }

                                Array.Resize(ref checklength, checklength.Length + 1);
                                checklength[checklength.Length - 1] = kwh;

                                chart1.ChartAreas[0].AxisX.Interval = 1;


                                chart1.Series[0].ChartArea = "ChartArea1";
                                chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                            }

                            label2.Text = mtrsr;


                        }
                        con.Close();
                    }
                    else if (radioButton5.Checked == true)
                    {
                        if (weeksdate.Length > 1)
                        {
                            Array.Resize(ref mtlist, weeksdate.Length);
                            Array.Copy(weeksdate, mtlist, weeksdate.Length);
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

                            OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + "", con);
                            DataTable showSessiondt = new DataTable();
                            showSession.Fill(showSessiondt);
                            string[] upmt = new string[0];
                            string smrtc = "";


                            con.Close();

                            checklength = new string[0];
                            chart1.Series[0].Points.Clear();
                            chart1.Series[1].Points.Clear();
                            chart1.Series[2].Points.Clear();
                            chart1.Series[3].Points.Clear();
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

                            string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                            //    con.Open();
                            OleDbCommand cmd2 = new OleDbCommand(query2, con);
                            string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                            showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(I)],[Cumulative Energy kVAh(I)],[Cumulative Energy KVARH LAG(I)],[Cumulative Energy KVARH LEAD(I)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                            showSessiondt1 = new DataTable();
                            showSession.Fill(showSessiondt1);

                            string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                            chart1.Visible = true;
                            label2.Visible = true;

                            int j = 0;

                            for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                            {

                                string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                                string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                                string kwh = showSessiondt1.Rows[i][1].ToString();
                                string kvah = showSessiondt1.Rows[i][2].ToString();
                                string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                                string kvarhlead = showSessiondt1.Rows[i][4].ToString();

                                string kwi = showSessiondt1.Rows[i]["Maxkwh"].ToString();
                                string kvai = showSessiondt1.Rows[i]["Maxkvah"].ToString();
                                if (comboBox3.SelectedIndex == 0 || comboBox3.SelectedIndex == 1)
                                {
                                    if ((comboBox3.SelectedIndex == 1 && kwi == "-.--") || (comboBox3.SelectedIndex == 1 && kvai == "-.--"))
                                    {
                                        MessageBox.Show("There is no Demand Data...");
                                    }
                                    for (Int32 et = 0; et < evt; et++)
                                    {
                                        if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                                        {
                                            chart1.Series[et].Name = "kWh";

                                            chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                            et++;
                                        }
                                        if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                                        {
                                            chart1.Series[et].Name = "kW";

                                            chart1.Series[et].Points.AddXY(date + " " + stt, kwi);


                                            et++;
                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                                        {
                                            chart1.Series[et].Name = "kVAh";

                                            chart1.Series[et].Points.AddXY(stt, kvah);

                                            et++;
                                        }
                                        if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                                        {
                                            chart1.Series[et].Name = "kVA";

                                            chart1.Series[et].Points.AddXY(stt, kvai);


                                            et++;
                                        }

                                        if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                                        {
                                            chart1.Series[et].Name = "kVArh Lag";

                                            chart1.Series[et].Points.AddXY(stt, kvarhlag);


                                            et++;
                                        }
                                        if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                                        {
                                            chart1.Series[et].Name = "kVArh Lead";

                                            chart1.Series[et].Points.AddXY(stt, kvarhlead);


                                            et++;
                                        }
                                    }

                                    Array.Resize(ref checklength, checklength.Length + 1);
                                    checklength[checklength.Length - 1] = kwh;

                                    chart1.ChartAreas[0].AxisX.Interval = 1;


                                    chart1.Series[0].ChartArea = "ChartArea1";
                                    chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                                }

                                label2.Text = mtrsr;


                            }
                            con.Close();
                        }
                        else
                        {
                            MessageBox.Show("There is no DayLoad data in this Week...");
                        }
                    }
                    else if (radioButton6.Checked == true)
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

                        OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + "", con);
                        DataTable showSessiondt = new DataTable();
                        showSession.Fill(showSessiondt);
                        string[] upmt = new string[0];
                        string smrtc = "";
                        string dtt = dateTimePicker1.Value.ToShortDateString() + " " + "00:00";

                        foreach (DataRow row in showSessiondt.Rows)
                        {
                            string yy = row["Real Time Clock (Date and Time)"].ToString();
                            string yyy = yy.Substring(0, 10).ToString();
                            if ((smrtc == "" || smrtc != yy) && yy != "" && dtt == yy)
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
                        chart1.Series[3].Points.Clear();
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

                        string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + mtrsr + "' ";
                        //    con.Open();
                        OleDbCommand cmd2 = new OleDbCommand(query2, con);
                        string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                        showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(I)],[Cumulative Energy kVAh(I)],[Cumulative Energy KVARH LAG(I)],[Cumulative Energy KVARH LEAD(I)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + mtrsr + "' ", con);

                        showSessiondt1 = new DataTable();
                        showSession.Fill(showSessiondt1);

                        string[] xValues = { "30", "1:00", "1:30", "2.00", "2:30", "3:00", "3:30", "4:00", "4:30", "5.00" };

                        chart1.Visible = true;
                        label2.Visible = true;

                        int j = 0;

                        for (int i = 0; i < showSessiondt1.Rows.Count; i++)
                        {

                            string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                            string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                            string kwh = showSessiondt1.Rows[i][1].ToString();
                            string kvah = showSessiondt1.Rows[i][2].ToString();
                            string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                            string kvarhlead = showSessiondt1.Rows[i][4].ToString();

                            string kwi = showSessiondt1.Rows[i]["Maxkwh"].ToString();
                            string kvai = showSessiondt1.Rows[i]["Maxkvah"].ToString();
                            if (comboBox3.SelectedIndex == 0 || comboBox3.SelectedIndex == 1)
                            {
                                if ((comboBox3.SelectedIndex == 1 && kwi == "--") || (comboBox3.SelectedIndex == 1 && kvai == "--"))
                                {
                                    MessageBox.Show("There is no Demand Data...");
                                }
                                for (Int32 et = 0; et < evt; et++)
                                {
                                    if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                                    {
                                        chart1.Series[et].Name = "kWh";

                                        chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                        et++;
                                    }

                                    if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                                    {
                                        chart1.Series[et].Name = "kVAh";

                                        chart1.Series[et].Points.AddXY(stt, kvah);

                                        et++;
                                    }

                                    if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                                    {
                                        chart1.Series[et].Name = "kVA";

                                        chart1.Series[et].Points.AddXY(stt, kvai);


                                        et++;
                                    }



                                    if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                                    {
                                        chart1.Series[et].Name = "kW";

                                        chart1.Series[et].Points.AddXY(date + " " + stt, kwi);


                                        et++;
                                    }
                                    if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                                    {
                                        chart1.Series[et].Name = "kVArh Lag";

                                        chart1.Series[et].Points.AddXY(stt, kvarhlag);


                                        et++;
                                    }
                                    if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                                    {
                                        chart1.Series[et].Name = "kVArh Lead";

                                        chart1.Series[et].Points.AddXY(stt, kvarhlead);


                                        et++;
                                    }
                                }

                                Array.Resize(ref checklength, checklength.Length + 1);
                                checklength[checklength.Length - 1] = kwh;

                                chart1.ChartAreas[0].AxisX.Interval = 1;


                                chart1.Series[0].ChartArea = "ChartArea1";
                                chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                            }

                            label2.Text = mtrsr;


                        }
                        con.Close();
                    }
                }
                else if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                {
                    exportkwh();
                }
                else if (comboBox3.SelectedIndex == 4 || comboBox3.SelectedIndex == 5)
                {
                    nosupplyload();
                }
           // }
          //  else
          //  {
          //      MessageBox.Show("Plz Select only Three Parameters....");
          //  }
        }
        public void exportnext()
        {
            label4.Visible = true;
            label4.Text = "Day Load Graph";
            chart1.Series[0].IsVisibleInLegend = false;
            chart1.Series[1].IsVisibleInLegend = false;
            chart1.Series[2].IsVisibleInLegend = false;
            for (Int32 evt = 0; evt < 3; evt++)
            {
                if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }
                if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;

                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }







                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

                if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    evt++;
                }
                if (checkBox4.Checked == true && checkBox3.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    evt++;
                }
            }
            mtl = mtl + 1;
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat == false)
            {
                label2.Text = mtlist[mtl].ToString();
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

                string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();

                int index = Array.IndexOf(mtlist, label2.Text);
                mtl = index;
                string g = mtlist[mtl].ToString();

                label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + g + "' ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + g + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                chart1.Series[3].Points.Clear();
                con.Close();
                int indxx = 0;
                int j = 0;
                for (int i = 0; i <= showSessiondt.Rows.Count; i++)
                {

                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();

                    string kwE = showSessiondt1.Rows[i]["Maxkwhexport"].ToString();
                    string kvaE = showSessiondt1.Rows[i]["Maxkvahexport"].ToString();
                    if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                    {
                        if ((comboBox3.SelectedIndex == 2 && kwE == "-.--") || (comboBox3.SelectedIndex == 3 && kvaE == "-.--"))
                        {
                            MessageBox.Show("There is no Demand Data...");
                        }
                        for (Int32 et = 0; et < 3; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[et].Name = "kWh";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwh);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[et].Name = "kVAh";

                                chart1.Series[et].Points.AddXY(stt, kvah);


                                et++;
                            }

                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                            {
                                chart1.Series[et].Name = "kVA";

                                chart1.Series[et].Points.AddXY(stt, kvaE);


                                et++;
                            }



                            if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                            {
                                chart1.Series[et].Name = "kW";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwE);


                                et++;
                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lag";

                                chart1.Series[et].Points.AddXY(stt, kvarhlag);

                                et++;
                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lead";

                                chart1.Series[et].Points.AddXY(stt, kvarhlead);

                                et++;
                            }
                        }



                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                    }

                }
            }
            else
            {
                mtl = mtl - 1;
                //  mtl = 0;
                MessageBox.Show("There is no more Daily Load Data");
            }
        }
        public void nosupplyloadnext()
        {
            label4.Visible = true;
            label4.Text = "Day Load Graph";
            chart1.Series[0].IsVisibleInLegend = false;
            chart1.Series[1].IsVisibleInLegend = false;
            chart1.Series[2].IsVisibleInLegend = false;
            for (Int32 evt = 0; evt < 2; evt++)
            {
                if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

               
            }
            mtl = mtl + 1;
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat == false)
            {
                label2.Text = mtlist[mtl].ToString();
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

                string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();

                int index = Array.IndexOf(mtlist, label2.Text);
                mtl = index;
                string g = mtlist[mtl].ToString();

                label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + g + "' ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[No Supply],[No Load] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + g + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                con.Close();
                int indxx = 0;
                int j = 0;
                for (int i = 0; i <= showSessiondt.Rows.Count; i++)
                {

                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string nosupply = showSessiondt1.Rows[i][5].ToString();
                    string noload = showSessiondt1.Rows[i][6].ToString();
                    if (comboBox3.SelectedIndex == 0)
                    {
                        for (Int32 et = 0; et < 2; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                            {
                                chart1.Series[et].Name = "No Supply";

                                chart1.Series[et].Points.AddXY(date + " " + stt, nosupply);


                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                            {
                                chart1.Series[et].Name = "No Load";

                                chart1.Series[et].Points.AddXY(stt, noload);


                                et++;
                            }

                        }



                    

                        chart1.ChartAreas[0].AxisX.Interval = 1;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Supply/Load";
                    }

                }
            }
            else
            {
                mtl = mtl - 1;
            
                MessageBox.Show("There is no more Daily Load Data");
            }
        }
         DataTable showSessiondt1 = new DataTable();
        private void button6_Click(object sender, EventArgs e)
        {
            if(comboBox3.SelectedIndex==0)
            {
            label4.Visible = true;
            label4.Text = "Day Load Graph";
            chart1.Series[0].IsVisibleInLegend = false;
            chart1.Series[1].IsVisibleInLegend = false;
            chart1.Series[2].IsVisibleInLegend = false;
            for (Int32 evt = 0; evt < 3; evt++)
            {
                if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }

                if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;

                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }







                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

                if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    evt++;
                }
                if (checkBox4.Checked == true && checkBox3.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    evt++;
                }
            }
            mtl = mtl + 1;
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat == false)
            {
                label2.Text = mtlist[mtl].ToString();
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

                string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();

                int index = Array.IndexOf(mtlist, label2.Text);
                mtl = index;
                string g = mtlist[mtl].ToString();

                label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + g + "' ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(I)],[Cumulative Energy kVAh(I)],[Cumulative Energy KVARH LAG(I)],[Cumulative Energy KVARH LEAD(I)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + g + "' ", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                chart1.Series[3].Points.Clear();
                con.Close();
                int indxx = 0;
                int j = 0;
                for (int i = 0; i <= showSessiondt.Rows.Count; i++)
                {
                   
                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string kwi = showSessiondt1.Rows[i]["Maxkwh"].ToString();
                    string kvai = showSessiondt1.Rows[i]["Maxkvah"].ToString();
                    if (comboBox3.SelectedIndex == 0 || comboBox3.SelectedIndex == 1)
                    {
                        if ((comboBox3.SelectedIndex == 1 && kwi == "-.--") || (comboBox3.SelectedIndex == 1 && kvai == "-.--"))
                        {
                            MessageBox.Show("There is no Demand Data...");
                        }
                        for (Int32 et = 0; et < 3; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                            {
                                chart1.Series[et].Name = "kWh";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwh);

                           
                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                            {
                                chart1.Series[et].Name = "kVAh";

                                chart1.Series[et].Points.AddXY(stt, kvah);

                       
                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                            {
                                chart1.Series[et].Name = "kVA";

                                chart1.Series[et].Points.AddXY(stt, kvai);


                                et++;
                            }



                            if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                            {
                                chart1.Series[et].Name = "kW";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwi);


                                et++;
                            }
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                            {
                                chart1.Series[et].Name = "kVArh Lag";

                                chart1.Series[et].Points.AddXY(stt, kvarhlag);

                                et++;
                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                            {
                                chart1.Series[et].Name = "kVArh Lead";

                                chart1.Series[et].Points.AddXY(stt, kvarhlead);

                                et++;
                            }
                        }



                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1;
                      
                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                    }

                }
            }
            else
            {
               mtl = mtl - 1;
              //  mtl = 0;
                MessageBox.Show("There is no more Daily Load Data");
            }
        }
            else if (comboBox3.SelectedIndex == 1)
    {
        exportnext();
    }
              else if (comboBox3.SelectedIndex == 2)
            {
                nosupplyloadnext();
            }
        }
        public void exportprevious()
        {
            label4.Visible = true;
            label4.Text = "Day Load Graph";
            chart1.Series[0].IsVisibleInLegend = false;
            chart1.Series[1].IsVisibleInLegend = false;
            chart1.Series[2].IsVisibleInLegend = false;
            for (Int32 evt = 0; evt < 3; evt++)
            {
                if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }
                if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;

                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }







                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

                if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    evt++;
                }
                if (checkBox4.Checked == true && checkBox3.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    evt++;
                }
            }
            mtl = mtl - 1;
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat == false)
            {
                label2.Text = mtlist[mtl].ToString();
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

                string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();

                int index = Array.IndexOf(mtlist, label2.Text);
                mtl = index;
                string g = mtlist[mtl].ToString();

                label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + g + "' ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + g + "' ", con);
                //  OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh],[Cumulative Energy kVAh],[CUMM ENERGY KVARH LAG],[CUMM ENERGY KVARH LEAD] from Day_Load_Profile_up WHERE Index = " + checkindbill2 + "", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                chart1.Series[3].Points.Clear();
                con.Close();
                int indxx = 0;
                int j = 0;
                for (int i = 0; i <= showSessiondt.Rows.Count; i++)
                {
                    // if (j < 12)
                    // {


                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string kwE = showSessiondt1.Rows[i]["Maxkwhexport"].ToString();
                    string kvaE = showSessiondt1.Rows[i]["Maxkvahexport"].ToString();
                    if (comboBox3.SelectedIndex == 2 || comboBox3.SelectedIndex == 3)
                    {
                        if ((comboBox3.SelectedIndex == 2 && kwE == "-.--") || (comboBox3.SelectedIndex == 3 && kvaE == "-.--"))
                        {
                            MessageBox.Show("There is no Demand Data...");
                        }
                        for (Int32 et = 0; et < 3; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.2.8.0.255 (kWh)(E)")
                            {
                                chart1.Series[et].Name = "kWh";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwh);

                                //  chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                                //  chart1.Series[et].Points[j].Label = "(" + kwh + ")";
                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.10.8.0.255 (kVAh)(E)")
                            {
                                chart1.Series[et].Name = "kVAh";

                                chart1.Series[et].Points.AddXY(stt, kvah);

                                //  chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                                // chart1.Series[et].Points[j].Label = "(" + kvah + ")";
                                et++;
                            }
                            //  chart1.Series[2].IsVisibleInLegend = false;
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.7.8.0.255 (kVArh Lag)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lag";

                                chart1.Series[et].Points.AddXY(stt, kvarhlag);

                                // chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                                // chart1.Series[et].Points[j].Label = "(" + kvarhlag + ")";
                                et++;
                            }

                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (E)")
                            {
                                chart1.Series[et].Name = "kVA";

                                chart1.Series[et].Points.AddXY(stt, kvaE);


                                et++;
                            }



                            if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (E)")
                            {
                                chart1.Series[et].Name = "kW";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwE);


                                et++;
                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.6.8.0.255 (kVArh Lead)(E)")
                            {
                                chart1.Series[et].Name = "kVArh Lead";

                                chart1.Series[et].Points.AddXY(stt, kvarhlead);

                                //  chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                                //  chart1.Series[et].Points[j].Label = "(" + kvarhlead + ")";
                                et++;
                            }
                        }



                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                    }

                }
            }
            else
            {
                // mtl = mtl - 1;
                mtl = 0;
                MessageBox.Show("There is no more Daily Load Data");
            }
        }
        public void nosupplyloadprevious()
        {
             label4.Visible = true;
            label4.Text = "Day Load Graph";
            chart1.Series[0].IsVisibleInLegend = false;
            chart1.Series[1].IsVisibleInLegend = false;
            chart1.Series[2].IsVisibleInLegend = false;
            for (Int32 evt = 0; evt < 2; evt++)
            {
                if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

              
            }
            mtl = mtl-1;
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat == false)
            {
                label2.Text = mtlist[mtl].ToString();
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

                string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();

                int index = Array.IndexOf(mtlist, label2.Text);
                mtl = index;
                string g = mtlist[mtl].ToString();

                label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + g + "' ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(E)],[Cumulative Energy kVAh(E)],[Cumulative Energy KVARH LAG(E)],[Cumulative Energy KVARH LEAD(E)],[No Supply],[No Load] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + g + "' ", con);
              //  OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh],[Cumulative Energy kVAh],[CUMM ENERGY KVARH LAG],[CUMM ENERGY KVARH LEAD] from Day_Load_Profile_up WHERE Index = " + checkindbill2 + "", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                con.Close();
                int indxx = 0;
                int j = 0;
                for (int i = 0; i <= showSessiondt.Rows.Count; i++)
                {
                    // if (j < 12)
                    // {


                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string nosupply = showSessiondt1.Rows[i][5].ToString();
                    string noload = showSessiondt1.Rows[i][6].ToString();
                    if (comboBox3.SelectedIndex == 0)
                    {
                        for (Int32 et = 0; et < 2; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "0.128.175.128.128.255")
                            {
                                chart1.Series[et].Name = "No Supply";

                                chart1.Series[et].Points.AddXY(date + " " + stt, nosupply);

                              //  chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                              //  chart1.Series[et].Points[j].Label = "(" + kwh + ")";
                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "0.128.176.128.128.255")
                            {
                                chart1.Series[et].Name = "No Load";

                                chart1.Series[et].Points.AddXY(stt, noload);

                            
                                et++;
                            }
                            
                            
                        }



                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Supply/Load";
                    }

                }
            }
            else
            {
               // mtl = mtl - 1;
                mtl = 0;
                MessageBox.Show("There is no more Daily Load Data");
            }
        }
        private void button7_Click(object sender, EventArgs e)
        {
            if(comboBox3.SelectedIndex==0)
            {
            label4.Visible = true;
            label4.Text = "Day Load Graph";
            chart1.Series[0].IsVisibleInLegend = false;
            chart1.Series[1].IsVisibleInLegend = false;
            chart1.Series[2].IsVisibleInLegend = false;
            for (Int32 evt = 0; evt < 3; evt++)
            {
                if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }

                if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;

                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkSlateGray;
                    }
                    evt++;
                }







                if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }
                if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DeepSkyBlue;
                    }
                    evt++;
                }

                if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.Crimson;
                    }
                    evt++;
                }
                if (checkBox4.Checked == true && checkBox3.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                {
                    if (radioButton2.Checked == true)
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    else
                    {
                        chart1.Series[evt].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Column;
                        chart1.Series[evt].IsVisibleInLegend = true;
                        chart1.Series[evt].Color = Color.DarkMagenta;
                    }
                    evt++;
                }
            }
            mtl = mtl-1;
            if (mtl >= 0 && mtl <= mtlist.Length - 1 && repat == false)
            {
                label2.Text = mtlist[mtl].ToString();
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

                string h = chart1.Series[0].Points[t - 1].AxisLabel.ToString();

                int index = Array.IndexOf(mtlist, label2.Text);
                mtl = index;
                string g = mtlist[mtl].ToString();

                label2.Text = g;
                DataTable showSessiondt = new DataTable();
                string query2 = "Select [Index] from Day_Load_Profile where  [Real Time Clock (Date and Time)] = '" + g + "' ";

                OleDbCommand cmd2 = new OleDbCommand(query2, con);
                string checkindbill12 = (cmd2.ExecuteScalar().ToString());

                OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh(I)],[Cumulative Energy kVAh(I)],[Cumulative Energy KVARH LAG(I)],[Cumulative Energy KVARH LEAD(I)],[Maxkwh],[Maxkwhexport],[Maxkvah],[Maxkvahexport] from Day_Load_Profile WHERE Index = " + checkindbill2 + " AND [Real Time Clock (Date and Time)] = '" + g + "' ", con);
              //  OleDbDataAdapter showSession = new OleDbDataAdapter("select  [Real Time Clock (Date and Time)] ,[Cumulative Energy kWh],[Cumulative Energy kVAh],[CUMM ENERGY KVARH LAG],[CUMM ENERGY KVARH LEAD] from Day_Load_Profile_up WHERE Index = " + checkindbill2 + "", con);

                showSessiondt1 = new DataTable();
                showSession.Fill(showSessiondt1);
                chart1.Series[0].Points.Clear();
                chart1.Series[1].Points.Clear();
                chart1.Series[2].Points.Clear();
                chart1.Series[3].Points.Clear();
                con.Close();
                int indxx = 0;
                int j = 0;
                for (int i = 0; i <= showSessiondt.Rows.Count; i++)
                {
                    // if (j < 12)
                    // {


                    string stt = showSessiondt1.Rows[i][0].ToString().Substring(11, 5).ToString();
                    string date = showSessiondt1.Rows[i][0].ToString().Substring(0, 10).ToString();
                    string kwh = showSessiondt1.Rows[i][1].ToString();
                    string kvah = showSessiondt1.Rows[i][2].ToString();
                    string kvarhlag = showSessiondt1.Rows[i][3].ToString();
                    string kvarhlead = showSessiondt1.Rows[i][4].ToString();
                    string kwi = showSessiondt1.Rows[i]["Maxkwh"].ToString();
                    string kvai = showSessiondt1.Rows[i]["Maxkvah"].ToString();
                    if (comboBox3.SelectedIndex == 0 || comboBox3.SelectedIndex == 1)
                    {
                        if ((comboBox3.SelectedIndex == 1 && kwi == "-.--") || (comboBox3.SelectedIndex == 1 && kvai == "-.--"))
                        {
                            MessageBox.Show("There is no Demand Data...");
                        }
                        for (Int32 et = 0; et < 3; et++)
                        {
                            if (checkBox1.Checked == true && checkBox1.Text == "1.0.1.8.0.255 (kWh)(I)")
                            {
                                chart1.Series[et].Name = "kWh";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwh);

                              //  chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                              //  chart1.Series[et].Points[j].Label = "(" + kwh + ")";
                                et++;
                            }
                            if (checkBox2.Checked == true && checkBox2.Text == "1.0.9.8.0.255 (kVAh)(I)")
                            {
                                chart1.Series[et].Name = "kVAh";

                                chart1.Series[et].Points.AddXY(stt, kvah);

                              //  chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                               // chart1.Series[et].Points[j].Label = "(" + kvah + ")";
                                et++;
                            }

                            if (checkBox2.Checked == true && checkBox2.Text == "Demand Kva (I)")
                            {
                                chart1.Series[et].Name = "kVA";

                                chart1.Series[et].Points.AddXY(stt, kvai);


                                et++;
                            }



                            if (checkBox1.Checked == true && checkBox1.Text == "Demand Kw (I)")
                            {
                                chart1.Series[et].Name = "kW";

                                chart1.Series[et].Points.AddXY(date + " " + stt, kwi);


                                et++;
                            }
                            //  chart1.Series[2].IsVisibleInLegend = false;
                            if (checkBox3.Checked == true && checkBox3.Text == "1.0.5.8.0.255 (kVArh Lag)(I)")
                            {
                                chart1.Series[et].Name = "kVArh Lag";

                                chart1.Series[et].Points.AddXY(stt, kvarhlag);

                               // chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                               // chart1.Series[et].Points[j].Label = "(" + kvarhlag + ")";
                                et++;
                            }
                            if (checkBox4.Checked == true && checkBox4.Text == "1.0.8.8.0.255 (kVArh Lead)(I)")
                            {
                                chart1.Series[et].Name = "kVArh Lead";

                                chart1.Series[et].Points.AddXY(stt, kvarhlead);

                              //  chart1.Series[et].Points[j].LabelForeColor = Color.Green;
                              //  chart1.Series[et].Points[j].Label = "(" + kvarhlead + ")";
                                et++;
                            }
                        }



                        Array.Resize(ref checklength, checklength.Length + 1);
                        checklength[checklength.Length - 1] = kwh;

                        chart1.ChartAreas[0].AxisX.Interval = 1; // Whatever you like
                        //  chart1.Series[1].IsXValueIndexed = true;

                        chart1.Series[0].ChartArea = "ChartArea1";
                        chart1.ChartAreas["ChartArea1"].AxisY.Title = "Energy";
                    }

                }
            }
            else
            {
               // mtl = mtl - 1;
                mtl = 0;
                MessageBox.Show("There is no more Daily Load Data");
            }
        }
            else if (comboBox3.SelectedIndex == 1)
    {
        exportprevious();
    }
              else if (comboBox3.SelectedIndex == 2)
            {
                nosupplyloadprevious();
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
            
        }

        private void button1_Click(object sender, EventArgs e)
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
                string fname = "pp";
                sfd.FileName = @"C:\AEWBCS\DLMSGraph\pp";
            //   if (sfd.ShowDialog() == DialogResult.OK)
                    fname = sfd.FileName + ".png";
                   string login = "";
                    string passWd = "";
                chart1.SaveImage(fname, ImageFormat.Png);
                string mtrnoo = serialnumber;
                string reporttype = "Day Load Graph";
                string reportprivew = "show";
                string[] reports = new string[0];
           
                string[] upmt = new string[0];
                string smrtc = "";
                con = new OleDbConnection(ConnectionString);
                con.Open();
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
                string dbQuery = "DELETE * FROM Instantaneousprofile1";///loadSurvaeygraph
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "' AND [MeterSerialNo]= '" + mtr + "'";

                OleDbCommand cmd1 = new OleDbCommand(query, con);
                string BillIndex = (cmd1.ExecuteScalar().ToString());
               

                 string  IndexValue = "INSERT INTO Instantaneousprofile1 ([SERIAL NO],[Real Time Clock (Date and Time)],[Voltage],[Index]) VALUES('" + mtr + "','" + gg + "','" + fname + "'," + BillIndex + ")";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteScalar();
                con.Close();
                Viewer bb = new Viewer(mtrnoo, reporttype, reportprivew, reports);
                bb.Show();

            }
            catch (Exception e1)
            { MessageBox.Show(e1.Message); }


        }
        string[] gridvie = new string[0];
        private void button2_Click(object sender, EventArgs e)
        {

           
            string reportype = "Dayload";
            Gridview hh = new Gridview(serialnumber, reportype);
            hh.Show();
            
        }

        private void radioButton6_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton6.Checked)
            {
                radioButton4.Checked = false;
                radioButton5.Checked = false;
                radioButton3.Checked = false;
                dateTimePicker1.Visible = false;
                comboBox5.Text = "";
                comboBox6.Text = "";
                comboBox4.Text = "";
                comboBox5.Items.Clear();
                comboBox6.Items.Clear();
                comboBox4.Items.Clear();
                comboBox5.Visible = false;
                comboBox6.Visible = false;
                comboBox4.Visible = false;
                dateTimePicker1.Visible = true;
            }
        }

        private void radioButton4_CheckedChanged_1(object sender, EventArgs e)
        {
            mtlist = new string[0];
            if (radioButton4.Checked == true)
            {
                con = new OleDbConnection(ConnectionString);
                radioButton3.Checked = false;
                radioButton5.Checked = false;
                radioButton6.Checked = false;
                dateTimePicker1.Visible = false;
                comboBox5.Text = "";
                comboBox6.Text = "";
                comboBox4.Text = "";
                comboBox5.Items.Clear();
                comboBox6.Items.Clear();
                comboBox5.Visible = false;
                comboBox6.Visible = false;
                comboBox4.Visible = true;
              //  comboBox4.Items.Clear();
                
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
                OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);
                con.Close();
                string[] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["Real Time Clock (Date and Time)"].ToString();
                
                    if (smrtc == "" || smrtc != yy||yy!="")
                    {

                        //Int64 seconds = Convert.ToInt64(yy);
                        //DateTime date3, date2;
                        //date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                        //date2 = date2.AddSeconds(seconds);
                        //string lastdate = date2.ToShortDateString();
                        //lastdate = lastdate.Replace('-', '/');
                        //Int32 MfgMonth = Convert.ToInt32(date2.Month.ToString());
                        //Int32 MfgYear = Convert.ToInt32(date2.Year.ToString());
                        Int32 MfgMonth = Convert.ToInt32(yy.Substring(3,2).ToString());
                        Int32 MfgYear = Convert.ToInt32(yy.Substring(6, 4).ToString());
                        string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                        string Mfg = MFGMonthValToUpdate + " " + MfgYear;
                        Int32 indd = Array.IndexOf(mtlist, Mfg);
                        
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

        private void radioButton5_CheckedChanged_1(object sender, EventArgs e)
        {
            mtlist = new string[0];
            if (radioButton5.Checked == true)
            {
                con = new OleDbConnection(ConnectionString);
                con.Open();
                radioButton4.Checked = false;
                radioButton6.Checked = false;
                radioButton3.Checked = false;
                comboBox5.Text = "";
                comboBox6.Text = "";
                comboBox4.Text = "";
                comboBox4.Items.Clear();
              //  comboBox5.Items.Clear();
                comboBox6.Items.Clear();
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
                OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + "", con);
                DataTable showSessiondt = new DataTable();
                showSession.Fill(showSessiondt);

                string[] upmt = new string[0];
                string smrtc = "";
                foreach (DataRow row in showSessiondt.Rows)
                {
                    string yy = row["Real Time Clock (Date and Time)"].ToString();

                    if (smrtc == "" || smrtc != yy || yy != "")
                    {

                        //Int64 seconds = Convert.ToInt64(yy);
                        //DateTime date3, date2;
                        //date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                        //date2 = date2.AddSeconds(seconds);
                        //string lastdate = date2.ToShortDateString();
                        //lastdate = lastdate.Replace('-', '/');
                        //Int32 MfgMonth = Convert.ToInt32(date2.Month.ToString());
                        //Int32 MfgYear = Convert.ToInt32(date2.Year.ToString());
                        Int32 MfgMonth = Convert.ToInt32(yy.Substring(3,2).ToString());
                        Int32 MfgYear = Convert.ToInt32(yy.Substring(6,4).ToString());
                        string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                        string Mfg = MFGMonthValToUpdate + " " + MfgYear;
                        Int32 indd = Array.IndexOf(mtlist, Mfg);
              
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
               
                con.Close();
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
                Int32 div = yy % 4;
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
                if (iMonthNo == 2 && div == 0)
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
        string[] weeksdate = new string[0];
        private void comboBox6_SelectedIndexChanged(object sender, EventArgs e)
        {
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

            OleDbDataAdapter showSession = new OleDbDataAdapter("select   RTC  from Day_Load_Profile WHERE Index = " + checkindbill1 + " ORDER BY Timesec DESC", con);
            DataTable showSessiondt = new DataTable();
            showSession.Fill(showSessiondt);
            string[] upmt = new string[0];
            string smrtc = "";
            foreach (DataRow row in showSessiondt.Rows)
            {
                string yy = row["Real Time Clock (Date and Time)"].ToString();

                if ((smrtc == "" || smrtc != yy) && yy != "")
                {
                    //Int64 seconds = Convert.ToInt64(yy);
                    //DateTime date3, date2;
                    //date3 = date2 = new DateTime(2000, 1, 1, 0, 0, 0);
                    //date2 = date2.AddSeconds(seconds);
                    //string lastdate = date2.ToShortDateString();
                    //lastdate = lastdate.Replace('-', '/');
                    string lastdate = yy;
                    Int32 Mfgdate = Convert.ToInt32(lastdate.Substring(0, 2).ToString());
                    Int32 MfgMonth = Convert.ToInt32(lastdate.Substring(3, 2).ToString());
                    Int32 MfgYear = Convert.ToInt32(lastdate.Substring(6, 4).ToString());
                    string MFGMonthValToUpdate = DateTimeFormatInfo.CurrentInfo.GetAbbreviatedMonthName(MfgMonth);
                    string Mfg = MFGMonthValToUpdate + " " + MfgYear;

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

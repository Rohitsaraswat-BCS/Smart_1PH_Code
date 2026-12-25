using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Drawing.Imaging;
using System.Configuration;


namespace dlsm
{
    public partial class Phaser : Form
    {
        public Phaser(string phrev, string srno, string mtrRTC, string voltR, string voltY, string voltB, string currR, string currY, string currB, string PFR, string PFY, string PFB)
        {
            InitializeComponent();
            revesrephasebyte = phrev;
            vr = voltR; vy = voltY; vb = voltB; Ir = currR; Iy = currY; Ib = currB; pfR = PFR; pfY = PFY; pfB = PFB; signpfr = PFR; signpfy = PFY; signpfb = PFB;
                mtrRTC11 = mtrRTC;
            srno1 = srno;
        }

        private void chart1_Click(object sender, EventArgs e)
        {

        }
        string[] xvalues = new string[0];
        // int[] yvalues;
        string[] yvalues = new string[0];
        OleDbConnection con;
        OleDbDataAdapter da;
        string revesrephasebyte;
        string BCSConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
      //  string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        private void button1_Click(object sender, EventArgs e)
        {
            string dayloadkwh = "";
            string date = "";
            chart1.Series.Clear();
            chart1.Series.Add("Current");
            string pf = "";
            chart1.Series["Current"].ChartArea = "ChartArea1";
            chart1.Series["Current"].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
            chart1.Series["Current"].Color = System.Drawing.Color.Gold;
           
            con = new OleDbConnection(ConnectionString);
            con.Open();
           string sql = "SELECT * FROM DayLoadProfile WHERE [Indx] = " + (comboBox1.SelectedIndex + 1).ToString() + "";
            //  string SQL = "SELECT Para4 FROM Instant WHERE Indx = " + (comboBox1.SelectedIndex + 1).ToString() + "";
            da = new OleDbDataAdapter(sql, con);
            DataTable dt = new DataTable();
            da.Fill(dt);
            con.Close();
            string gn1, gn, gn2;
            int nwind = 0;
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                dayloadkwh = dt.Rows[i][1].ToString();

                int index = dayloadkwh.IndexOf('.');
                if (index > 0)
                {

                    gn1 = dayloadkwh.Remove(index, dayloadkwh.Length - index);

                    gn2 = dayloadkwh.Remove(0, index + 1);

                }

                else
                {

                    gn1 = dayloadkwh;

                }

                Array.Resize(ref yvalues, yvalues.Length + 1);
                yvalues[yvalues.Length - 1] = (gn1);
                date = dt.Rows[i][0].ToString();
                Array.Resize(ref xvalues, xvalues.Length + 1);
                xvalues[xvalues.Length - 1] = (nwind + 1).ToString();
                nwind++;

            }

            chart1.Series["Current"].Points.AddXY(0, 0);
            chart1.Series["Current"].Points.DataBindXY(xvalues, yvalues);
            //chart1.Series["Current"].Points.AddXY(1, 4);
            //chart1.Series["Current"].Points.AddXY(2, 8);

           // chart1.Titles["Title1"].Text = "Angle with X- Axis(in Degree) = " + angleindegree.ToString("0.0");


            /////////////////////////change//////////////////////////////////////
            //chart1.Series.Clear();
            //chart1.Series.Add("Current");
            //string pf = "";
            //chart1.Series["Current"].ChartArea = "ChartArea1";
            //chart1.Series["Current"].ChartType = System.Windows.Forms.DataVisualization.Charting.SeriesChartType.Line;
            //chart1.Series["Current"].Color = System.Drawing.Color.Gold;
            //con = new OleDbConnection(BCSConnectionString);
            //con.Open();                      
            //string SQL = "SELECT Para4 FROM Instant WHERE Indx = " + (comboBox1.SelectedIndex+1).ToString() +"";
            //OleDbDataAdapter da = new OleDbDataAdapter(SQL, con);
            //DataTable dt = new DataTable();
            //da.Fill(dt);
            //con.Close();
            //for (int i = 0; i < dt.Rows.Count; i++)
            //{
            //    pf = dt.Rows[i][0].ToString();
            //}
            ////string aa = pf.Substring(5, 3);
            //if (pf.Length == 7)
            //{
            //    pf = pf.Substring(0, 4);
            //    double angleinradian = Math.Acos(double.Parse(pf));
            //    double angleindegree = (180 * 7 * angleinradian) / 22;
            //    double xvalue = double.Parse(pf);
            //    double yvalue = Math.Sqrt(1 - (xvalue * xvalue));
            //    chart1.Series["Current"].Points.AddXY(0, 0);
            //    chart1.Series["Current"].Points.AddXY(xvalue, yvalue);
            //    chart1.Titles["Title1"].Text = "Angle with X- Axis(in Degree) = " + angleindegree.ToString("0.0");
            //    //MessageBox.Show("PF = 1.0, So graph is +X-Axis");
            //}
            //else if (pf.Length > 4 && pf.Substring(5, 3) == "Lag")
            //{
            //    double angleinradian = Math.Acos(double.Parse(pf.Substring(0, 4)));
            //    double angleindegree = (180 * 7 * angleinradian) / 22;
            //    double xvalue = double.Parse(pf.Substring(0, 4));
            //    double yvalue = Math.Sqrt(1 - (xvalue * xvalue));
            //    chart1.Series["Current"].Points.AddXY(0, 0);
            //    chart1.Series["Current"].Points.AddXY(xvalue, yvalue);
            //    chart1.Titles["Title1"].Text = "Angle with X- Axis(in Degree) = " + angleindegree.ToString("0.0");
            //}
            //else if (pf.Length > 4 && pf.Substring(5, 4) == "Lead")
            //{
            //    double angleinradian = Math.Acos(double.Parse(pf.Substring(0, 4)));
            //    double angleindegree = -(180 * 7 * angleinradian) / 22;
            //    double xvalue = double.Parse(pf.Substring(0, 4));
            //    double yvalue = Math.Sqrt(1 - (xvalue * xvalue));
            //    chart1.Series["Current"].Points.AddXY(0, 0);
            //    chart1.Series["Current"].Points.AddXY(xvalue, -yvalue);
            //    chart1.Titles["Title1"].Text = "Angle with X- Axis(in Degree) = " + angleindegree.ToString("0.0");
            //}
            con.Close();
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }
        DataTable dt = new DataTable();
     //   string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
      //  OleDbConnection con;
        OleDbCommand cmd;
        // string BCSConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        string mtrrtc, mtrrtc1, cmmtr;
        private void Form1_Load(object sender, EventArgs e)
        {
           // con = new OleDbConnection(ConnectionString);
           // string col = "New";
           // string[] restrictions1 = new string[4] { null, null, "GeneralTbl", null };
           // con.Open();
           // DataTable tt = con.GetSchema("Columns", restrictions1);
           // for (int j = 0; j < tt.Rows.Count; j++)
           // {
           //     string column = tt.Rows[j][3].ToString();
              
           // } 

           // string str = "ALTER table GeneralTbl  ADD  " + col + " Varchar(50)  NULL ";
           //cmd = new OleDbCommand(str, con);
           //cmd.ExecuteNonQuery();
        //   string query = "Select [MeterSerialNo],[Meter RTC] from GeneralTbl order by [Index]";
           //DataTable dt = new DataTable();
           //OleDbDataAdapter da = new OleDbDataAdapter(query, con);
           //da.Fill(dt);
            //for (int i = 0; i < dt.Rows.Count; i++)
            //{
            //    mtrrtc = dt.Rows[i][0].ToString();
            //    mtrrtc1 = dt.Rows[i][1].ToString();
            //    cmmtr = mtrrtc + "  " + mtrrtc1;
            //    comboBox1.Items.Add(cmmtr);

            //    // listBox3.Items.Add(dt.Rows[i][0]);
            //    if (comboBox1.Items.Count > 0)
            //        comboBox1.SelectedIndex = 0;
            //}

          //  System.Drawing.Font axisFont = new System.Drawing.Font("Arial", 8, System.Drawing.FontStyle.Bold);
          //  System.Drawing.Font titleFont = new System.Drawing.Font("Arial", 10, System.Drawing.FontStyle.Bold);

          //  chart1.Width = 600;
          //  chart1.Height = 400;
          //  chart1.BorderlineColor = System.Drawing.Color.Black;
          //  chart1.BorderlineWidth = 1;
       

          //  double[] min = { 0.9, 0, 28.81, 7.27 };
          //  double[] ave = { 0.9, 0, 28.81, 7.27 };
          //  double[] max = { 5167.72, 1.27, 4176.16, 2566.59 };


          //  chart1.Series["Series1"].ChartArea = "ChartArea1";
          //  chart1.Series["Series2"].ChartArea = "ChartArea1";
          //  chart1.Series["Series3"].ChartArea = "ChartArea1";

            
          //  String hour1 = "hh";
          //  chart1.Titles.Add("Cycle Time : " + hour1);
          //  chart1.Titles[0].Font = titleFont;

           
          //  chart1.Series["Series1"].MarkerSize = 15;
          //  chart1.Series["Series2"].MarkerSize = 15;
          //  chart1.Series["Series3"].MarkerSize = 15;
          ////  chart1.Legends.Add("Legend1");


          //  chart1.Series["Series1"].LegendText = "Max";
          //  chart1.Series["Series2"].LegendText = "Ave";
          //  chart1.Series["Series3"].LegendText = "Min";

          //  chart1.Series["Series1"].Legend = "Legend1";
          //  chart1.Series["Series2"].Legend = "Legend1";
          //  chart1.Series["Series3"].Legend = "Legend1";
          //  chart1.Series["Series1"].IsVisibleInLegend = true;
          //  chart1.Series["Series2"].IsVisibleInLegend = true;
          //  chart1.Series["Series3"].IsVisibleInLegend = true;

           


          //  chart1.ChartAreas[0].AxisX.TitleFont = axisFont;
          //  chart1.ChartAreas[0].AxisY.TitleFont = axisFont;

          //  chart1.ChartAreas[0].AxisX.Title = "Step";
          //  chart1.ChartAreas[0].AxisY.Title = "Time (" + hour1 + ")";


          //  chart1.ChartAreas[0].BackColor = System.Drawing.Color.AliceBlue;
          //  chart1.ChartAreas[0].AxisX.MajorGrid.Enabled = false;
          //  chart1.ChartAreas[0].AxisY.MajorGrid.LineColor = System.Drawing.ColorTranslator.FromHtml("#D5E8F5");
           // int i1 = int.Parse(textBox1.Text);
          //  int i2 = int.Parse(textBox2.Text);
          //  int i3 = int.Parse(textBox3.Text);
         //   int i4 = int.Parse(textBox4.Text);

            //float total = i1 + i2 + i3 + i4;
            //float deg1 = (i1 / total) * 360;
            //float deg2 = (i2 / total) * 360;
            //float deg3 = (i3 / total) * 360;
            //float deg4 = (i4 / total) * 360;
          //  float deg1 =120;
            //float deg2 = (i2 / total) * 360;
            //float deg3 = (i3 / total) * 360;
            //float deg4 = (i4 / total) * 360;
         //   Pen p = new Pen(Color.Black, 2);

         Graphics g = this.CreateGraphics();

          //  Rectangle rec = new Rectangle(textBox1.Location.X + textBox1.Size.Width + 10, 12, 150, 150);
            //Rectangle rec = new Rectangle(20, 20, 250, 200);
            //Brush b1 = new SolidBrush(Color.Red);
            //Brush b2 = new SolidBrush(Color.Blue);
            //Brush b3 = new SolidBrush(Color.Black);
            //Brush b4 = new SolidBrush(Color.BlueViolet);

           // LineSegment line1 = new LineSegment(new Point(0, 0), new Point(2, 0));
            //g.Clear(Form1.DefaultBackColor);
            
            //g.DrawPie(p, rec, 0, deg1);
            //g.DrawLine(p, 10, 0, 200, 100);
           // g.FillPie(b1, rec, 0, deg1);
            //g.DrawPie(p, rec, deg1, deg2);
            //g.FillPie(b2, rec, deg1, deg2);
            //g.DrawPie(p, rec, deg2 + deg1, deg3);
            //g.FillPie(b3, rec, deg2 + deg1, deg3);
            //g.DrawPie(p, rec, deg3 + deg2 + deg1, deg4);
            //g.FillPie(b4, rec, deg3 + deg2 + deg1, deg4);

            /////////////////////////change//////////////////////////
            //con = new OleDbConnection(BCSConnectionString);
            //con.Open();
            //string query = "Select [MeterSerialNo] from GeneralTbl order by [Indx]";
            //dt = new DataTable();
            //OleDbDataAdapter da = new OleDbDataAdapter(query, con);
            //da.Fill(dt);
         double length = 100;
         double angle = -50;
         double x1 = 200;
         double y1 = 200;
         double x2 = x1 + (Math.Cos(angle) * length);
         double y2 = y1 + (Math.Sin(angle) * length);
         int intX1 = Convert.ToInt32(x1);
         int intY1 = Convert.ToInt32(y1);
         int intX2 = Convert.ToInt32(x2);
         int intY2 = Convert.ToInt32(y2);
         System.Drawing.Graphics graphicsObj;
         graphicsObj = this.CreateGraphics();
         Pen myPen = new Pen(System.Drawing.Color.Red, 5);
         graphicsObj.DrawLine(myPen, new Point(intX1, intY1), new Point(intX2, intY2));

      
      //    length = 100;
      //   angle = -120;
      //    x1 = 200;
      //   y1 = 200;
      //    x2 = x1 + (Math.Cos(angle) * length);
      //   y2 = y1 + (Math.Sin(angle) * length);
      //   intX1 = Convert.ToInt32(x1);
      //   intY1 = Convert.ToInt32(y1);
      //   intX2 = Convert.ToInt32(x2);
      //    intY2 = Convert.ToInt32(y2);
      ////   System.Drawing.Graphics graphicsObj;
      //   graphicsObj = this.CreateGraphics();
      //    myPen = new Pen(System.Drawing.Color.Red, 5);
      //   graphicsObj.DrawLine(myPen, new Point(intX1, intY1), new Point(intX2, intY2));
            //con.Close();
            //for(int i=0;i< dt.Rows.Count; i++)
            //{
            //    comboBox1.Items.Add((object)dt.Rows[i][0]);
            //}
            ////////////////////////////////////////////////////////////////
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
        
        }

        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
                //C:\AEWBCS\DLSMRP
                SaveFileDialog sfd = new SaveFileDialog();
                sfd.InitialDirectory = @"c:\AEWBCS\DLSMRP";
                sfd.Filter = "All files (*.*)|*.*|All files (*.*)|*.*";
                sfd.FilterIndex = 2;
                sfd.RestoreDirectory = true;
                string fname = "";
                if (sfd.ShowDialog() == DialogResult.OK)
                    fname = sfd.FileName + ".png";
                
                chart1.SaveImage(fname, ImageFormat.Png);
                
            }
            catch (Exception e1)
            { MessageBox.Show(e1.Message); }
        }
        public struct MyPoint
        {
            public double X { set; get; }
            public double Y { set; get; }

            public PointF ToPoint()
            {
                return new PointF((float)X, (float)Y);
            }
        }
        string vr = "240"; string vy = "240"; string vb = "240";
        string pfR = "1.00"; string pfY = "1.00"; string pfB = "1.00";
        string Ir = "10.0"; string Iy = "10.0"; string Ib = "10.0";
        double xvalue;
        double yvalue;
        string srno1;
        string mtrRTC11;
        bool Rpf=false, Ypf=false, Bpf=false;
        string signpfr, signpfy, signpfb;
        public void YBR()
        {
            if (comboBox2.SelectedIndex == 0)
            {
                revesrephasebyte = "OK";
            }
            else
            {
                revesrephasebyte = "NOTOK";
            }
            if (chart1.Series["Vr"].Points.Count == 0 && chart1.Series["Vy"].Points.Count == 0 && chart1.Series["Vb"].Points.Count == 0 && chart1.Series["Ir"].Points.Count == 0 && chart1.Series["Iy"].Points.Count == 0 && chart1.Series["Ib"].Points.Count == 0)
            {
               chart1.Titles["MTR"].Visible = true;
               chart1.Titles["MTR"].Text = "Meter Serial No:" + "" + srno1 + " " + "" + mtrRTC11 + "";
             

               if (vy != "0")
               {
                  
                   chart1.Titles["Title1"].Visible = true;
                   chart1.Titles["Title1"].Text = "Vy:" + "" + vy + "";
                   xvalue = 0.001;
                   yvalue = 1.0;
                   // chart1.Series["Vy"].Color = Color.Green;
                   chart1.Series["Vy"].Points.AddXY(0, 0);
                   chart1.Series["Vy"].Points.AddXY(xvalue, yvalue);
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title7"].Visible = true;
                   // chart1.Titles["Title7"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title7"].Text = "PF(Y):" + "" + signpfr + "";
                   //  chart1.Series["Vy"].Name = "VOLTAGE";
                   chart1.Titles["Title10"].Visible = true;
                   xvalue = 30;
                   yvalue = 0;
                   chart1.Titles["Title10"].Position.X = float.Parse((xvalue).ToString());
                   chart1.Titles["Title10"].Position.Y = float.Parse((yvalue).ToString());
                   chart1.Titles["Title10"].Text = "Vy";
              

               }
               if (vb != "0")
               {
                  
                   chart1.Titles["Title2"].Visible = true;
                   chart1.Titles["Title2"].Text = "Vb:" + "" + vb + "";
                   xvalue = 0.9;
                   yvalue = -0.9;

                   chart1.Series["Vb"].Points.AddXY(0, 0);
                   chart1.Series["Vb"].Points.AddXY(xvalue, yvalue);
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title8"].Visible = true;
                   // chart1.Titles["Title8"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title8"].Text = "PF(B):" + "" + signpfb + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Vb"].Color = Color.Red;
                       ////
                       chart1.Series["Vb"].Name = "V R";

                    
                       xvalue = 65;
                       yvalue = 88;
                       chart1.Titles["Title11"].Visible = true;
                       chart1.Titles["Title11"].Position.X = float.Parse((xvalue).ToString());
                       chart1.Titles["Title11"].Position.Y = float.Parse((yvalue).ToString());
                       chart1.Titles["Title11"].Text = "Vr";
                   }
                   else
                   {
                      ;
                       xvalue = 65;
                       yvalue = 88;
                       chart1.Titles["Title11"].Visible = true;
                       chart1.Titles["Title11"].Position.X = float.Parse((xvalue).ToString());
                       chart1.Titles["Title11"].Position.Y = float.Parse((yvalue).ToString());
                       chart1.Titles["Title11"].Text = "Vb";
                   }
               }
               if (vr != "0")
               {
                  
                   chart1.Titles["Title3"].Visible = true;
                   chart1.Titles["Title3"].Text = "Vr:" + "" + vr + "";
                   xvalue = -0.9;
                   yvalue = -0.9;

                   chart1.Series["Vr"].Points.AddXY(0, 0);
                   chart1.Series["Vr"].Points.AddXY(xvalue, yvalue);
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title9"].Visible = true;
                   // chart1.Titles["Title9"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title9"].Text = "PF(r):" + "" + signpfr + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                      chart1.Series["Vr"].Color = Color.Blue;
                       chart1.Series["Vr"].Name = "V b";
                     
                       xvalue = 0;
                       yvalue = 90;

                       chart1.Titles["Title12"].Visible = true;
                       //yvalue = -0.8;
                       chart1.Titles["Title12"].Position.X = float.Parse((xvalue).ToString());
                       chart1.Titles["Title12"].Position.Y = float.Parse((yvalue).ToString());
                       chart1.Titles["Title12"].Text = "Vb";
                   }
                   else
                   {
                      
                       xvalue = 0;
                       yvalue = 90;
                       chart1.Titles["Title12"].Visible = true;
                       chart1.Titles["Title12"].Position.X = float.Parse((xvalue).ToString());
                       chart1.Titles["Title12"].Position.Y = float.Parse((yvalue).ToString());
                       chart1.Titles["Title12"].Text = "Vr";
                   }
               }
             
               if (pfY.Contains("-"))
               {
                   pfY = pfY.Remove(0, 1);
                   Ypf = true;
               }
               //  pfY = "0.50";
               if (pfB.Contains("-"))
               {
                   pfB = pfB.Remove(0, 1);
                   Bpf = true;
               }
               //    pfB = "0.50";
               if (pfR.Contains("-"))
               {
                   pfR = pfR.Remove(0, 1);
                   Rpf = true;
               }
               if (pfY.Contains("Unity") || pfY.Contains("Lead") || pfY.Contains("Lag"))
               {
                   pfY= pfY.Replace("Unity", "");
                   pfY= pfY.Replace("Lead", "");
                   pfY= pfY.Replace("Lag", "");
               }
               if (pfB.Contains("Unity") || pfB.Contains("Lead") || pfB.Contains("Lag"))
               {
                   pfB = pfB.Replace("Unity", "");
                   pfB = pfB.Replace("Lead", "");
                   pfB = pfB.Replace("Lag", "");
               }
               if (pfR.Contains("Unity") || pfR.Contains("Lead") || pfR.Contains("Lag"))
               {
                   pfR = pfR.Replace("Unity", "");
                   pfR = pfR.Replace("Lead", "");
                   pfR = pfR.Replace("Lag", "");
               }
               float pffr = float.Parse(pfR);
               float pffy = float.Parse(pfY);
               float pffb = float.Parse(pfB);
               float irr = float.Parse(Ir);
               float iyy = float.Parse(Iy);
               float ibb = float.Parse(Ib);
               if ((pfY == "1.00" && Iy != "0" && vy != "0") || pfY == "1" && Iy != "0" && vy != "0")
               {
                  
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title7"].Visible = true;
                   //  chart1.Titles["Title7"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title7"].Text = "PF(Y):" + "" + signpfy + "";
                   xvalue = 0.001;
                   yvalue = 0.5;

                   chart1.Series["Iy"].Points.AddXY(0, 0);
                   chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Iy"].Label = "Iy";
               }
               if ((pfY == "0.00" && Iy != "0" && vy != "0" && (iyy > 0.09)) || pfY == "0" && Iy != "0" && vy != "0" && (iyy > 0.09))
               {
                 
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title7"].Visible = true;
                   // chart1.Titles["Title7"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title7"].Text = "PF(Y):" + "" + signpfy + "";
                   xvalue = 1.0;
                   yvalue = 0;
                   chart1.Series["Iy"].Points.AddXY(0, 0);
                   chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Iy"].Label = "Iy";
               }
               if ((pffy <= 0.99 || pffy >= 0.49) && (Ypf == false) && pfY != "1" && pfY != "0" && Iy != "0" && vy != "0")
               //  if ((pfR == "0.99"||pfR=="0.98") && Ir != ""&&vr!="")
               {
                  
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title7"].Visible = true;
                   //  chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title7"].Text = "PF(Y):" + "" + signpfy + "";
                   // xvalue = -0.1;
                   // yvalue = 0.5;
                   if (pffy == 0.99 || pffy>= 0.90)
                   {
                       xvalue = 0.1;
                       yvalue = 0.5;
                   }
                   else if (pffy == 0.89 || pffy>= 0.80)
                   {
                       xvalue = 0.2;
                       yvalue = 0.5;
                   }
                   else if (pffy == 0.79 || pffy>= 0.70)
                   {
                       xvalue = 0.3;
                       yvalue = 0.5;
                   }
                   else if (pffy == 0.69 || pffy >= 0.60)
                   {
                       xvalue = 0.4;
                       yvalue = 0.5;
                   }
                   else if (pffy == 0.59 || pffy >= 0.49)
                   {
                       xvalue = 0.5;
                       yvalue = 0.5;
                   }
                   chart1.Series["Iy"].Points.AddXY(0, 0);
                   chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Iy"].Label = "Iy";
               }
               if ((pffy <= 0.99 || pffy >= 0.49) && (Ypf == true) && pfY != "0" && pfY != "1" && Iy != "0" && vy != "0")
               //  if ((pfR == "0.99"||pfR=="0.98") && Ir != ""&&vr!="")
               {
                  
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title7"].Visible = true;
                   // chart1.Titles["Title7"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title7"].Text = "PF(Y):" + "" + signpfy + "";
                   // xvalue = -0.1;
                   // yvalue = 0.5;
                   if (pffy == 0.99 || pffy >= 0.90)
                   {
                       xvalue = -0.1;
                       yvalue = 0.7;
                   }
                   else if (pffy == 0.89 || pffy >= 0.80)
                   {
                       xvalue = -0.2;
                       yvalue = 0.7;
                   }
                   else if (pffy == 0.79 || pffy >= 0.70)
                   {
                       xvalue = -0.3;
                       yvalue = 0.7;
                   }
                   else if (pffy == 0.69 || pffy>= 0.60)
                   {
                       xvalue = -0.4;
                       yvalue = 0.7;
                   }
                   else if (pffy == 0.59 || pffy >= 0.49)
                   {
                       xvalue = -0.5;
                       yvalue = 0.7;
                   }
                   chart1.Series["Iy"].Points.AddXY(0, 0);
                   chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Iy"].Label = "Iy";
               }
               if ((pfB == "1.00" && Ib != "0" && vb != "0") || pfB == "1" && Ib != "0" && vb != "0")
               {
                  
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title8"].Visible = true;
                   //  chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title8"].Text = "PF(b):" + "" + signpfb + "";
                   xvalue = 0.7;
                   yvalue = -0.7;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ib"].Color = Color.OliveDrab;
                   }
                   chart1.Series["Ib"].Points.AddXY(0, 0);
                   chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ib"].Label = "Ib";
               }
               if ((pfB == "0.00" && Ib != "0" && vb != "0" && (ibb > 0.09)) || pfB == "0" && Ib != "0" && vb != "0" && (ibb > 0.09))
               {
                 
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title8"].Visible = true;
                   //chart1.Titles["Title8"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title8"].Text = "PF(b):" + "" + signpfb + "";
                   xvalue = -0.5;
                   yvalue = -1.0;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ib"].Color = Color.OliveDrab;
                   }
                   chart1.Series["Ib"].Points.AddXY(0, 0);
                   chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ib"].Label = "Ib";
               }
               if ((pffb <= 0.99 || pffb >= 0.49) && (Bpf == false) && pfB != "0" && pfB != "1" && Ib != "0" && vb != "0")
               // if ((pfY == "0.99" || pfY == "0.98") && Iy != ""&&vy!="")
               {


                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title8"].Visible = true;
                   //   chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title8"].Text = "PF(b):" + "" + signpfb + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       if (pffr == 0.99 || pffr >= 0.90)
                       {
                           xvalue = -0.7;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.89 || pffr >= 0.80)
                       {
                           xvalue = -0.7;
                           yvalue = -0.4;
                       }
                       else if (pffr == 0.79 || pffr >= 0.70)
                       {
                           xvalue = -0.7;
                           yvalue = -0.3;
                       }
                       else if (pffr == 0.69 || pffr >= 0.60)
                       {
                           xvalue = -0.7;
                           yvalue = -0.2;
                       }
                       else if (pffr == 0.59 || pffr >= 0.50)
                       {
                           xvalue = -0.7;
                           yvalue = 0.1;
                       }
                       chart1.Series["Ir"].Points.AddXY(0, 0);
                       chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ir"].Label = "Ir";
                   }
                   else
                   {
                       if (pffb == 0.99 || pffb >= 0.90)
                       {
                           xvalue = 0.6;
                           yvalue = -0.7;
                       }
                       else if (pffb == 0.89 || pffb >= 0.80)
                       {
                           xvalue = 0.5;
                           yvalue = -0.9;
                       }
                       else if (pffb == 0.79 || pffb >= 0.70)
                       {
                           xvalue = 0.4;
                           yvalue = -0.9;
                       }
                       else if (pffb == 0.69 || pffb >= 0.60)
                       {
                           xvalue = 0.3;
                           yvalue = -0.9;
                       }
                       else if (pffb == 0.59 || pffb >= 0.49)
                       {
                           xvalue = 0;
                           yvalue = -0.8;
                       }
                       chart1.Series["Ib"].Points.AddXY(0, 0);
                       chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ib"].Label = "Ib";
                   }
                   //  xvalue = 0.7;
                   //   yvalue = -0.5;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ib"].Color = Color.OliveDrab;
                   }
                  
               }
               if ((pffb <= 0.99 || pffb >= 0.49) && (Bpf == true) && pfB != "0" && pfB != "1" && Ib != "0" && vb != "0")
               // if ((pfY == "0.99" || pfY == "0.98") && Iy != ""&&vy!="")
               {
                 
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title8"].Visible = true;
                   //  chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title8"].Text = "PF(b):" + "" + signpfb + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       if (pffr == 0.99 || pffr >= 0.90)
                       {
                           xvalue = -0.4;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.89 || pffr >= 0.80)
                       {
                           xvalue = -0.3;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.79 || pffr >= 0.70)
                       {
                           xvalue = -0.2;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.69 || pffr >= 0.60)
                       {
                           xvalue = -0.1;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.59 || pffr >= 0.50)
                       {
                           xvalue = 1.0;
                           yvalue = -0.5;
                       }
                       chart1.Series["Ir"].Points.AddXY(0, 0);
                       chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ir"].Label = "Ir";
                   }
                   else
                   {
                       if (pffb == 0.99 || pffb >= 0.90)
                       {
                           xvalue = 0.6;
                           yvalue = -0.4;
                       }
                       else if (pffb == 0.89 || pffb >= 0.80)
                       {
                           xvalue = 0.6;
                           yvalue = -0.3;
                       }
                       else if (pffb == 0.79 || pffb >= 0.70)
                       {
                           xvalue = 0.6;
                           yvalue = -0.2;
                       }
                       else if (pffb == 0.69 || pffb >= 0.60)
                       {
                           xvalue = 0.6;
                           yvalue = -0.1;
                       }
                       else if (pffb == 0.59 || pffb >= 0.49)
                       {
                           xvalue = 0.1;
                           yvalue = 0.1;
                       }
                       chart1.Series["Ib"].Points.AddXY(0, 0);
                       chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ib"].Label = "Ib";
                   }
                   
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ib"].Color = Color.OliveDrab;
                   }
                  
               }
               if (pfR == "1" && Ir != "" && vr != "")
               {
                   
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title9"].Visible = true;
                   //   chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title9"].Text = "PF(r):" + "" + signpfr + "";
                   xvalue = -0.7;
                   yvalue = -0.7;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ir"].Color = Color.Cyan;
                   }
                   chart1.Series["Ir"].Points.AddXY(0, 0);
                   chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ir"].Label = "Ir";
               }
               if (pfR == "0" && Ir != "0" && vr != "0" && (irr > 0.09))
               {
                  
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title9"].Visible = true;
                   //  chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title9"].Text = "PF(r):" + "" + signpfr + "";
                   xvalue = -1.0;
                   yvalue = 1.0;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ir"].Color = Color.Cyan;
                   }
                   chart1.Series["Ir"].Points.AddXY(0, 0);
                   chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ir"].Label = "Ir";
               }
               if ((pffr <= 0.99 || pffr >= 0.50) && (Rpf == false) && pfR != "0" && pfR != "1" && Ir != "0" && vr != "0")
               // if ((pfB == "0.99" || pfB == "0.98") && Ib != ""&&vb!="")
               {
                   
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title9"].Visible = true;
                   //  chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title9"].Text = "PF(r):" + "" + signpfr + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       if (pffb == 0.99 || pffb >= 0.90)
                       {
                           xvalue = 0.6;
                           yvalue = -0.7;
                       }
                       else if (pffb == 0.89 || pffb >= 0.80)
                       {
                           xvalue = 0.5;
                           yvalue = -0.9;
                       }
                       else if (pffb == 0.79 || pffb >= 0.70)
                       {
                           xvalue = 0.4;
                           yvalue = -0.9;
                       }
                       else if (pffb == 0.69 || pffb >= 0.60)
                       {
                           xvalue = 0.3;
                           yvalue = -0.9;
                       }
                       else if (pffb == 0.59 || pffb >= 0.49)
                       {
                           xvalue = 0;
                           yvalue = -0.8;
                       }
                       chart1.Series["Ib"].Points.AddXY(0, 0);
                       chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ib"].Label = "Ib";
                   }
                   else
                   {
                       if (pffr == 0.99 || pffr >= 0.90)
                       {
                           xvalue = -0.7;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.89 || pffr >= 0.80)
                       {
                           xvalue = -0.7;
                           yvalue = -0.4;
                       }
                       else if (pffr == 0.79 || pffr >= 0.70)
                       {
                           xvalue = -0.7;
                           yvalue = -0.3;
                       }
                       else if (pffr == 0.69 || pffr >= 0.60)
                       {
                           xvalue = -0.7;
                           yvalue = -0.2;
                       }
                       else if (pffr == 0.59 || pffr >= 0.50)
                       {
                           xvalue = -0.7;
                           yvalue = 0.1;
                       }
                       chart1.Series["Ir"].Points.AddXY(0, 0);
                       chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ir"].Label = "Ir";
                   }
                  
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ir"].Color = Color.Cyan;
                   }
                  
               }
               if ((pffr <= 0.99 || pffr >= 0.50) && (Rpf == true) && pfR != "0" && pfR != "1" && Ir != "0" && vr != "0")
            
               {
                  
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title9"].Visible = true;
               
                   chart1.Titles["Title9"].Text = "PF(r):" + "" + signpfr + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       if (pffb == 0.99 || pffb >= 0.90)
                       {
                           xvalue = 0.6;
                           yvalue = -0.4;
                       }
                       else if (pffb == 0.89 || pffb >= 0.80)
                       {
                           xvalue = 0.6;
                           yvalue = -0.3;
                       }
                       else if (pffb == 0.79 || pffb >= 0.70)
                       {
                           xvalue = 0.6;
                           yvalue = -0.2;
                       }
                       else if (pffb == 0.69 || pffb >= 0.60)
                       {
                           xvalue = 0.6;
                           yvalue = -0.1;
                       }
                       else if (pffb == 0.59 || pffb >= 0.49)
                       {
                           xvalue = 0.1;
                           yvalue = 0.1;
                       }
                       chart1.Series["Ib"].Points.AddXY(0, 0);
                       chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ib"].Label = "Ib";
                   }
                   else
                   {
                       if (pffr == 0.99 || pffr >= 0.90)
                       {
                           xvalue = -0.4;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.89 || pffr >= 0.80)
                       {
                           xvalue = -0.3;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.79 || pffr >= 0.70)
                       {
                           xvalue = -0.2;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.69 || pffr >= 0.60)
                       {
                           xvalue = -0.1;
                           yvalue = -0.5;
                       }
                       else if (pffr == 0.59 || pffr >= 0.50)
                       {
                           xvalue = 1.0;
                           yvalue = -0.5;
                       }
                       chart1.Series["Ir"].Points.AddXY(0, 0);
                       chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ir"].Label = "Ir";
                   }

                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ir"].Color = Color.Cyan;
                   }
                  
               }
              
               if (vr == "0" && pfR == "0" && Ir == "0")
               {
                  
                   chart1.Titles["Title1"].Visible = true;
                   chart1.Titles["Title1"].Text = "Vr:" + "" + vr + "";
                 
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title7"].Visible = true;
                   // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
               

               }
               if (vy == "0" && pfY == "0" && Iy == "0")
               {
                  
                   chart1.Titles["Title2"].Visible = true;
                   chart1.Titles["Title2"].Text = "Vy:" + "" + vy + "";
                
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title8"].Visible = true;
                 
                   chart1.Titles["Title8"].Text = "PF(Y):" + "" + signpfy + "";
                 
               }
               if (vb == "0" && pfB == "0" && Ib == "0")
               {
                   
                   chart1.Titles["Title3"].Visible = true;
                   chart1.Titles["Title3"].Text = "Vb:" + "" + vb + "";

                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title9"].Visible = true;
                  
                   chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                 
               }
        }
        else
    {
        MessageBox.Show("Graph is Already Present");
    }
        }
        public void BRY()
        {
            if (comboBox2.SelectedIndex == 0)
            {
                revesrephasebyte = "OK";
            }
            else
            {
                revesrephasebyte = "NOTOK";
            }
            if (chart1.Series["Vr"].Points.Count == 0 && chart1.Series["Vy"].Points.Count == 0 && chart1.Series["Vb"].Points.Count == 0 && chart1.Series["Ir"].Points.Count == 0 && chart1.Series["Iy"].Points.Count == 0 && chart1.Series["Ib"].Points.Count == 0)
            {
            chart1.Titles["MTR"].Visible = true;
            chart1.Titles["MTR"].Text = "Meter Serial No:" + "" + srno1 + " " + "" + mtrRTC11 + "";


            if (vb != "0")
            {

                chart1.Titles["Title1"].Visible = true;
                chart1.Titles["Title1"].Text = "Vb:" + "" + vb + "";
                xvalue = 0.001;
                yvalue = 1.0;
                // chart1.Series["Vb"].Color = Color.Green;
                chart1.Series["Vb"].Points.AddXY(0, 0);
                chart1.Series["Vb"].Points.AddXY(xvalue, yvalue);
                chart1.Titles["Title4"].Visible = true;
                chart1.Titles["Title4"].Text = "Ib:" + "" + Ib + "";
                chart1.Titles["Title7"].Visible = true;
                // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                chart1.Titles["Title7"].Text = "PF(B):" + "" + signpfb + "";
                //  chart1.Series["Vr"].Name = "VOLTAGE";
                chart1.Titles["Title10"].Visible = true;
                xvalue = 30;
                yvalue = 0;
                chart1.Titles["Title10"].Position.X = float.Parse((xvalue).ToString());
                chart1.Titles["Title10"].Position.Y = float.Parse((yvalue).ToString());
                chart1.Titles["Title10"].Text = "Vb";


            }
            if (vr != "0")
            {

                chart1.Titles["Title2"].Visible = true;
                chart1.Titles["Title2"].Text = "Vr:" + "" + vr + "";
                xvalue = 0.9;
                yvalue = -0.9;

                chart1.Series["Vr"].Points.AddXY(0, 0);
                chart1.Series["Vr"].Points.AddXY(xvalue, yvalue);
                chart1.Titles["Title5"].Visible = true;
                chart1.Titles["Title5"].Text = "Ir:" + "" + Ir + "";
                chart1.Titles["Title8"].Visible = true;
                // chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                chart1.Titles["Title8"].Text = "PF(R):" + "" + signpfr + "";
                if (revesrephasebyte == "NOTOK")
                {
                  chart1.Series["Vr"].Color = Color.Yellow;
                    ////
                    chart1.Series["Vr"].Name = "V y";


                    xvalue = 65;
                    yvalue = 88;
                    chart1.Titles["Title11"].Visible = true;
                    chart1.Titles["Title11"].Position.X = float.Parse((xvalue).ToString());
                    chart1.Titles["Title11"].Position.Y = float.Parse((yvalue).ToString());
                    chart1.Titles["Title11"].Text = "Vy";
                }
                else
                {
                    ;
                    xvalue = 65;
                    yvalue = 88;
                    chart1.Titles["Title11"].Visible = true;
                    chart1.Titles["Title11"].Position.X = float.Parse((xvalue).ToString());
                    chart1.Titles["Title11"].Position.Y = float.Parse((yvalue).ToString());
                    chart1.Titles["Title11"].Text = "Vr";
                }
            }
            if (vy != "0")
            {

                chart1.Titles["Title3"].Visible = true;
                chart1.Titles["Title3"].Text = "Vy:" + "" + vy + "";
                xvalue = -0.9;
                yvalue = -0.9;

                chart1.Series["Vy"].Points.AddXY(0, 0);
                chart1.Series["Vy"].Points.AddXY(xvalue, yvalue);
                chart1.Titles["Title6"].Visible = true;
                chart1.Titles["Title6"].Text = "Iy:" + "" + Iy + "";
                chart1.Titles["Title9"].Visible = true;
                // chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                chart1.Titles["Title9"].Text = "PF(y):" + "" + signpfy + "";
                if (revesrephasebyte == "NOTOK")
                {
                  chart1.Series["Vy"].Color = Color.Red;
                    chart1.Series["Vy"].Name = "V r";

                    xvalue = 0;
                    yvalue = 90;

                    chart1.Titles["Title12"].Visible = true;
                    //yvalue = -0.8;
                    chart1.Titles["Title12"].Position.X = float.Parse((xvalue).ToString());
                    chart1.Titles["Title12"].Position.Y = float.Parse((yvalue).ToString());
                    chart1.Titles["Title12"].Text = "Vr";
                }
                else
                {

                    xvalue = 0;
                    yvalue = 90;
                    chart1.Titles["Title12"].Visible = true;
                    chart1.Titles["Title12"].Position.X = float.Parse((xvalue).ToString());
                    chart1.Titles["Title12"].Position.Y = float.Parse((yvalue).ToString());
                    chart1.Titles["Title12"].Text = "Vy";
                }
            }

            if (pfR.Contains("-"))
            {
                pfR = pfR.Remove(0, 1);
                Rpf = true;
            }
            //  pfY = "0.50";
            if (pfY.Contains("-"))
            {
                pfY = pfY.Remove(0, 1);
                Ypf = true;
            }
            //    pfB = "0.50";
            if (pfB.Contains("-"))
            {
                pfB = pfB.Remove(0, 1);
                Bpf = true;
            }
            if (pfR.Contains("Unity") || pfR.Contains("Lead") || pfR.Contains("Lag"))
            {
                pfR = pfR.Replace("Unity", "");
                pfR = pfR.Replace("Lead", "");
                pfR = pfR.Replace("Lag", "");
            }
            if (pfY.Contains("Unity") || pfY.Contains("Lead") || pfY.Contains("Lag"))
            {
                pfY = pfY.Replace("Unity", "");
                pfY = pfY.Replace("Lead", "");
                pfY = pfY.Replace("Lag", "");
            }
            if (pfB.Contains("Unity") || pfB.Contains("Lead") || pfB.Contains("Lag"))
            {
                pfB = pfB.Replace("Unity", "");
                pfB = pfB.Replace("Lead", "");
                pfB = pfB.Replace("Lag", "");
            }
            float pffr = float.Parse(pfR);
            float pffy = float.Parse(pfY);
            float pffb = float.Parse(pfB);
            float irr = float.Parse(Ir);
            float iyy = float.Parse(Iy);
            float ibb = float.Parse(Ib);
            if ((pfB == "1.00" && Ib != "0" && vb != "0") || pfB == "1" && Ib != "0" && vb != "0")
            {

                chart1.Titles["Title4"].Visible = true;
                chart1.Titles["Title4"].Text = "Ib:" + "" + Ib + "";
                chart1.Titles["Title7"].Visible = true;
                //  chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                chart1.Titles["Title7"].Text = "PF(B):" + "" + signpfb + "";
                xvalue = 0.001;
                yvalue = 0.5;

                chart1.Series["Ib"].Points.AddXY(0, 0);
                chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                chart1.Series["Ib"].Label = "Ib";
            }
            if ((pfB == "0.00" && Ib != "0" && vb != "0" && (ibb > 0.09)) || pfB == "0" && Ib != "0" && vb != "0" && (ibb > 0.09))
            {

                chart1.Titles["Title4"].Visible = true;
                chart1.Titles["Title4"].Text = "Ib:" + "" + Ib + "";
                chart1.Titles["Title7"].Visible = true;
                // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                chart1.Titles["Title7"].Text = "PF(B):" + "" + signpfb + "";
                xvalue = 1.0;
                yvalue = 0;
                chart1.Series["Ib"].Points.AddXY(0, 0);
                chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                chart1.Series["Ib"].Label = "Ib";
            }
            if ((pffb <= 0.99 || pffb >= 0.49) && (Bpf == false) && pfB != "1" && pfB != "0" && Ib != "0" && vb != "0")
            //  if ((pfR == "0.99"||pfR=="0.98") && Ir != ""&&vr!="")
            {

                chart1.Titles["Title4"].Visible = true;
                chart1.Titles["Title4"].Text = "Ib:" + "" + Ib + "";
                chart1.Titles["Title7"].Visible = true;
                //  chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                chart1.Titles["Title7"].Text = "PF(B):" + "" + signpfb + "";
                // xvalue = -0.1;
                // yvalue = 0.5;
                if (pffb == 0.99 || pffb >= 0.90)
                {
                    xvalue = 0.1;
                    yvalue = 0.5;
                }
                else if (pffb == 0.89 || pffb >= 0.80)
                {
                    xvalue = 0.2;
                    yvalue = 0.5;
                }
                else if (pffb == 0.79 || pffb >= 0.70)
                {
                    xvalue = 0.3;
                    yvalue = 0.5;
                }
                else if (pffb == 0.69 || pffb >= 0.60)
                {
                    xvalue = 0.4;
                    yvalue = 0.5;
                }
                else if (pffb == 0.59 || pffb >= 0.49)
                {
                    xvalue = 0.5;
                    yvalue = 0.5;
                }
                chart1.Series["Ib"].Points.AddXY(0, 0);
                chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                chart1.Series["Ib"].Label = "Ib";
            }
            if ((pffb <= 0.99 || pffb >= 0.49) && (Bpf == true) && pfB != "0" && pfB != "1" && Ib != "0" && vb != "0")
            //  if ((pfR == "0.99"||pfR=="0.98") && Ir != ""&&vr!="")
            {

                chart1.Titles["Title4"].Visible = true;
                chart1.Titles["Title4"].Text = "Ib:" + "" + Ib + "";
                chart1.Titles["Title7"].Visible = true;
                // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                chart1.Titles["Title7"].Text = "PF(B):" + "" + signpfb + "";
                // xvalue = -0.1;
                // yvalue = 0.5;
                if (pffb == 0.99 || pffb >= 0.90)
                {
                    xvalue = -0.1;
                    yvalue = 0.7;
                }
                else if (pffb == 0.89 || pffb >= 0.80)
                {
                    xvalue = -0.2;
                    yvalue = 0.7;
                }
                else if (pffb == 0.79 || pffb >= 0.70)
                {
                    xvalue = -0.3;
                    yvalue = 0.7;
                }
                else if (pffb == 0.69 || pffb >= 0.60)
                {
                    xvalue = -0.4;
                    yvalue = 0.7;
                }
                else if (pffb == 0.59 || pffb >= 0.49)
                {
                    xvalue = -0.5;
                    yvalue = 0.7;
                }
                chart1.Series["Ib"].Points.AddXY(0, 0);
                chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                chart1.Series["Ib"].Label = "Ib";
            }
         //   if ((pfB == "1.00" && Ib != "0" && vb != "0") || pfB == "1" && Ib != "0" && vb != "0")
            if ((pfR == "1.00" && Ir != "0" && vr != "0") || pfR == "1" && Ir != "0" && vr != "0")
            {

                chart1.Titles["Title5"].Visible = true;
                chart1.Titles["Title5"].Text = "Ir:" + "" + Ir + "";
                chart1.Titles["Title8"].Visible = true;
                //  chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                chart1.Titles["Title8"].Text = "PF(r):" + "" + signpfr + "";
                xvalue = 0.7;
                yvalue = -0.7;
                if (revesrephasebyte == "NOTOK")
                {
                    chart1.Series["Ir"].Color = Color.SpringGreen;
                }
                chart1.Series["Ir"].Points.AddXY(0, 0);
                chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                chart1.Series["Ir"].Label = "Ib";
            }
            if ((pfR == "0.00" && Ir != "0" && vr != "0" && (irr > 0.09)) || pfR == "0" && Ir != "0" && vr != "0" && (irr > 0.09))
            {

                chart1.Titles["Title5"].Visible = true;
                chart1.Titles["Title5"].Text = "Ir:" + "" + Ir + "";
                chart1.Titles["Title8"].Visible = true;
                //chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                chart1.Titles["Title8"].Text = "PF(r):" + "" + signpfr + "";
                xvalue = -0.5;
                yvalue = -1.0;
                if (revesrephasebyte == "NOTOK")
                {
                    chart1.Series["Ir"].Color = Color.SpringGreen;
                }
                chart1.Series["Ir"].Points.AddXY(0, 0);
                chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                chart1.Series["Ir"].Label = "Ir";
            }
            if ((pffr <= 0.99 || pffr >= 0.49) && (Rpf == false) && pfR != "0" && pfR != "1" && Ir != "0" && vr != "0")
            // if ((pfY == "0.99" || pfY == "0.98") && Iy != ""&&vy!="")
            {


                chart1.Titles["Title5"].Visible = true;
                chart1.Titles["Title5"].Text = "Ir:" + "" + Ir + "";
                chart1.Titles["Title8"].Visible = true;
                //   chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                chart1.Titles["Title8"].Text = "PF(r):" + "" + signpfr + "";
                if (revesrephasebyte == "NOTOK")
                {
                    if (pffy == 0.99 || pffy >= 0.90)
                    {
                        xvalue = -0.7;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.89 || pffy >= 0.80)
                    {
                        xvalue = -0.7;
                        yvalue = -0.4;
                    }
                    else if (pffy == 0.79 || pffy >= 0.70)
                    {
                        xvalue = -0.7;
                        yvalue = -0.3;
                    }
                    else if (pffy == 0.69 || pffy >= 0.60)
                    {
                        xvalue = -0.7;
                        yvalue = -0.2;
                    }
                    else if (pffy == 0.59 || pffy >= 0.50)
                    {
                        xvalue = -0.7;
                        yvalue = 0.1;
                    }
                    chart1.Series["Iy"].Points.AddXY(0, 0);
                    chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Iy"].Label = "Iy";
                }
                else
                {
                    if (pffr == 0.99 || pffr >= 0.90)
                    {
                        xvalue = 0.6;
                        yvalue = -0.7;
                    }
                    else if (pffr == 0.89 || pffr >= 0.80)
                    {
                        xvalue = 0.5;
                        yvalue = -0.9;
                    }
                    else if (pffr == 0.79 || pffr >= 0.70)
                    {
                        xvalue = 0.4;
                        yvalue = -0.9;
                    }
                    else if (pffr == 0.69 || pffr >= 0.60)
                    {
                        xvalue = 0.3;
                        yvalue = -0.9;
                    }
                    else if (pffr == 0.59 || pffr >= 0.49)
                    {
                        xvalue = 0;
                        yvalue = -0.8;
                    }
                    chart1.Series["Ir"].Points.AddXY(0, 0);
                    chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ir"].Label = "Ir";
                }
                //  xvalue = 0.7;
                //   yvalue = -0.5;
                if (revesrephasebyte == "NOTOK")
                {
                    chart1.Series["Ir"].Color = Color.SpringGreen;
                }

            }
            if ((pffr <= 0.99 || pffr >= 0.49) && (Rpf == true) && pfR != "0" && pfR != "1" && Ir != "0" && vr != "0")
            // if ((pfY == "0.99" || pfY == "0.98") && Iy != ""&&vy!="")
            {

                chart1.Titles["Title5"].Visible = true;
                chart1.Titles["Title5"].Text = "Ir:" + "" + Ir + "";
                chart1.Titles["Title8"].Visible = true;
                //  chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                chart1.Titles["Title8"].Text = "PF(r):" + "" + signpfr + "";
                if (revesrephasebyte == "NOTOK")
                {
                    if (pffy == 0.99 || pffy >= 0.90)
                    {
                        xvalue = -0.4;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.89 || pffy >= 0.80)
                    {
                        xvalue = -0.3;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.79 || pffy >= 0.70)
                    {
                        xvalue = -0.2;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.69 || pffy >= 0.60)
                    {
                        xvalue = -0.1;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.59 || pffy >= 0.50)
                    {
                        xvalue = 1.0;
                        yvalue = -0.5;
                    }
                    chart1.Series["Iy"].Points.AddXY(0, 0);
                    chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Iy"].Label = "Iy";
                }
                else
                {
                    if (pffr == 0.99 || pffr >= 0.90)
                    {
                        xvalue = 0.6;
                        yvalue = -0.4;
                    }
                    else if (pffr == 0.89 || pffr >= 0.80)
                    {
                        xvalue = 0.6;
                        yvalue = -0.3;
                    }
                    else if (pffr == 0.79 || pffr >= 0.70)
                    {
                        xvalue = 0.6;
                        yvalue = -0.2;
                    }
                    else if (pffr == 0.69 || pffr >= 0.60)
                    {
                        xvalue = 0.6;
                        yvalue = -0.1;
                    }
                    else if (pffr == 0.59 || pffr >= 0.49)
                    {
                        xvalue = 0.1;
                        yvalue = 0.1;
                    }
                    chart1.Series["Ir"].Points.AddXY(0, 0);
                    chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ir"].Label = "Ir";
                }

                if (revesrephasebyte == "NOTOK")
                {
                    chart1.Series["Ir"].Color = Color.SpringGreen;
                }

            }
            if (pfY == "1" && Iy != "" && vy != "")
            {

                chart1.Titles["Title6"].Visible = true;
                chart1.Titles["Title6"].Text = "Iy:" + "" + Iy + "";
                chart1.Titles["Title9"].Visible = true;
                //   chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                chart1.Titles["Title9"].Text = "PF(y):" + "" + signpfy + "";
                xvalue = -0.7;
                yvalue = -0.7;
                if (revesrephasebyte == "NOTOK")
                {
                    chart1.Series["Iy"].Color = Color.OliveDrab;
                }
                chart1.Series["Iy"].Points.AddXY(0, 0);
                chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                chart1.Series["Iy"].Label = "Iy";
            }
            if (pfY == "0" && Iy != "0" && vy != "0" && (iyy > 0.09))
            {

                chart1.Titles["Title6"].Visible = true;
                chart1.Titles["Title6"].Text = "Iy:" + "" + Iy + "";
                chart1.Titles["Title9"].Visible = true;
                //  chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                chart1.Titles["Title9"].Text = "PF(y):" + "" + signpfy + "";
                xvalue = -1.0;
                yvalue = 1.0;
                if (revesrephasebyte == "NOTOK")
                {
                    chart1.Series["Iy"].Color = Color.OliveDrab;
                }
                chart1.Series["Iy"].Points.AddXY(0, 0);
                chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                chart1.Series["Iy"].Label = "Iy";
            }
            if ((pffy <= 0.99 || pffy >= 0.50) && (Ypf == false) && pfY != "0" && pfY != "1" && Iy != "0" && vy != "0")
            // if ((pfB == "0.99" || pfB == "0.98") && Ib != ""&&vb!="")
            {

                chart1.Titles["Title6"].Visible = true;
                chart1.Titles["Title6"].Text = "Iy:" + "" + Iy + "";
                chart1.Titles["Title9"].Visible = true;
                //  chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                chart1.Titles["Title9"].Text = "PF(y):" + "" + signpfy + "";
                if (revesrephasebyte == "NOTOK")
                {
                    if (pffr == 0.99 || pffr >= 0.90)
                    {
                        xvalue = 0.6;
                        yvalue = -0.7;
                    }
                    else if (pffr == 0.89 || pffr >= 0.80)
                    {
                        xvalue = 0.5;
                        yvalue = -0.9;
                    }
                    else if (pffr == 0.79 || pffr >= 0.70)
                    {
                        xvalue = 0.4;
                        yvalue = -0.9;
                    }
                    else if (pffr == 0.69 || pffr >= 0.60)
                    {
                        xvalue = 0.3;
                        yvalue = -0.9;
                    }
                    else if (pffr == 0.59 || pffr >= 0.49)
                    {
                        xvalue = 0;
                        yvalue = -0.8;
                    }
                    chart1.Series["Ir"].Points.AddXY(0, 0);
                    chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ir"].Label = "Ir";
                }
                else
                {
                    if (pffy == 0.99 || pffy >= 0.90)
                    {
                        xvalue = -0.7;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.89 || pffy >= 0.80)
                    {
                        xvalue = -0.7;
                        yvalue = -0.4;
                    }
                    else if (pffy == 0.79 || pffy >= 0.70)
                    {
                        xvalue = -0.7;
                        yvalue = -0.3;
                    }
                    else if (pffy == 0.69 || pffy >= 0.60)
                    {
                        xvalue = -0.7;
                        yvalue = -0.2;
                    }
                    else if (pffy == 0.59 || pffy >= 0.50)
                    {
                        xvalue = -0.7;
                        yvalue = 0.1;
                    }
                    chart1.Series["Iy"].Points.AddXY(0, 0);
                    chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Iy"].Label = "Iy";
                }

                if (revesrephasebyte == "NOTOK")
                {
                    chart1.Series["Iy"].Color = Color.OliveDrab;
                }

            }
            if ((pffy <= 0.99 || pffy >= 0.50) && (Ypf == true) && pfY != "0" && pfY != "1" && Iy != "0" && vy != "0")
            {

                chart1.Titles["Title6"].Visible = true;
                chart1.Titles["Title6"].Text = "Iy:" + "" + Iy + "";
                chart1.Titles["Title9"].Visible = true;

                chart1.Titles["Title9"].Text = "PF(y):" + "" + signpfy + "";
                if (revesrephasebyte == "NOTOK")
                {
                    if (pffr == 0.99 || pffr >= 0.90)
                    {
                        xvalue = 0.6;
                        yvalue = -0.4;
                    }
                    else if (pffr == 0.89 || pffr >= 0.80)
                    {
                        xvalue = 0.6;
                        yvalue = -0.3;
                    }
                    else if (pffr == 0.79 || pffr >= 0.70)
                    {
                        xvalue = 0.6;
                        yvalue = -0.2;
                    }
                    else if (pffr == 0.69 || pffr >= 0.60)
                    {
                        xvalue = 0.6;
                        yvalue = -0.1;
                    }
                    else if (pffr == 0.59 || pffr >= 0.49)
                    {
                        xvalue = 0.1;
                        yvalue = 0.1;
                    }
                    chart1.Series["Ir"].Points.AddXY(0, 0);
                    chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ir"].Label = "Ir";
                }
                else
                {
                    if (pffy == 0.99 || pffy >= 0.90)
                    {
                        xvalue = -0.4;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.89 || pffy >= 0.80)
                    {
                        xvalue = -0.3;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.79 || pffy >= 0.70)
                    {
                        xvalue = -0.2;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.69 || pffy >= 0.60)
                    {
                        xvalue = -0.1;
                        yvalue = -0.5;
                    }
                    else if (pffy == 0.59 || pffy >= 0.50)
                    {
                        xvalue = 1.0;
                        yvalue = -0.5;
                    }
                    chart1.Series["Iy"].Points.AddXY(0, 0);
                    chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Iy"].Label = "Iy";
                }

                if (revesrephasebyte == "NOTOK")
                {
                    chart1.Series["Iy"].Color = Color.OliveDrab;
                }

            }

            if (vr == "0" && pfR == "0" && Ir == "0")
            {

                chart1.Titles["Title1"].Visible = true;
                chart1.Titles["Title1"].Text = "Vr:" + "" + vr + "";

                chart1.Titles["Title4"].Visible = true;
                chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                chart1.Titles["Title7"].Visible = true;
                // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";


            }
            if (vy == "0" && pfY == "0" && Iy == "0")
            {

                chart1.Titles["Title2"].Visible = true;
                chart1.Titles["Title2"].Text = "Vy:" + "" + vy + "";
                chart1.Titles["Title5"].Visible = true;
                chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                chart1.Titles["Title8"].Visible = true;
                chart1.Titles["Title8"].Text = "PF(Y):" + "" + signpfy + "";

            }
            if (vb == "0" && pfB == "0" && Ib == "0")
            {
                chart1.Titles["Title3"].Visible = true;
                chart1.Titles["Title3"].Text = "Vb:" + "" + vb + "";
                chart1.Titles["Title6"].Visible = true;
                chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                chart1.Titles["Title9"].Visible = true;
                chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
            }
        }
        else
    {
        MessageBox.Show("Graph is Already Present");
    }
        }
        private void button3_Click(object sender, EventArgs e)
        {
           string pf = ".70";
       
           if (chart1.Series["Vr"].Points.Count == 0 && chart1.Series["Vy"].Points.Count == 0 && chart1.Series["Vb"].Points.Count == 0 && chart1.Series["Ir"].Points.Count == 0 && chart1.Series["Iy"].Points.Count == 0 && chart1.Series["Ib"].Points.Count == 0)
           {
               chart1.Titles["MTR"].Visible = true;
               chart1.Titles["MTR"].Text = "Meter Serial No:" + "" + srno1 + " " + "" + mtrRTC11 + "";

               if (vr != "0")
               {
                   chart1.Titles["Title1"].Visible = true;
                   chart1.Titles["Title1"].Text = "Vr:" + "" + vr + "";
                   xvalue = 0.001;
                   yvalue = 1.0;
                   // chart1.Series["Vr"].Color = Color.Green;
                   chart1.Series["Vr"].Points.AddXY(0, 0);
                   chart1.Series["Vr"].Points.AddXY(xvalue, yvalue);
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title7"].Visible = true;
                   // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                   //  chart1.Series["Vr"].Name = "VOLTAGE";
                   chart1.Titles["Title10"].Visible = true;
                   xvalue = 30;
                   yvalue = 0;
                   chart1.Titles["Title10"].Position.X = float.Parse((xvalue).ToString());
                   chart1.Titles["Title10"].Position.Y = float.Parse((yvalue).ToString());
                   chart1.Titles["Title10"].Text = "Vr";


               }
               if (vy != "0")
               {
                  
                   chart1.Titles["Title2"].Visible = true;
                   chart1.Titles["Title2"].Text = "Vy:" + "" + vy + "";
                   xvalue = 0.9;
                   yvalue = -0.9;

                   chart1.Series["Vy"].Points.AddXY(0, 0);
                   chart1.Series["Vy"].Points.AddXY(xvalue, yvalue);
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title8"].Visible = true;
                   // chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title8"].Text = "PF(Y):" + "" + signpfy + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Vy"].Color = Color.Blue;
                       ////
                       chart1.Series["Vy"].Name = "V b";

                    
                       xvalue = 65;
                       yvalue = 88;
                       chart1.Titles["Title11"].Visible = true;
                       chart1.Titles["Title11"].Position.X = float.Parse((xvalue).ToString());
                       chart1.Titles["Title11"].Position.Y = float.Parse((yvalue).ToString());
                       chart1.Titles["Title11"].Text = "Vb";
                   }
                   else
                   {
                      ;
                       xvalue = 65;
                       yvalue = 88;
                       chart1.Titles["Title11"].Visible = true;
                       chart1.Titles["Title11"].Position.X = float.Parse((xvalue).ToString());
                       chart1.Titles["Title11"].Position.Y = float.Parse((yvalue).ToString());
                       chart1.Titles["Title11"].Text = "Vy";
                   }
               }
               if (vb != "0")
               {
                  
                   chart1.Titles["Title3"].Visible = true;
                   chart1.Titles["Title3"].Text = "Vb:" + "" + vb + "";
                   xvalue = -0.9;
                   yvalue = -0.9;

                   chart1.Series["Vb"].Points.AddXY(0, 0);
                   chart1.Series["Vb"].Points.AddXY(xvalue, yvalue);
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title9"].Visible = true;
                   // chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Vb"].Color = Color.Yellow;
                       chart1.Series["Vb"].Name = "V y";
                     
                       xvalue = 0;
                       yvalue = 90;

                       chart1.Titles["Title12"].Visible = true;
                       //yvalue = -0.8;
                       chart1.Titles["Title12"].Position.X = float.Parse((xvalue).ToString());
                       chart1.Titles["Title12"].Position.Y = float.Parse((yvalue).ToString());
                       chart1.Titles["Title12"].Text = "Vy";
                   }
                   else
                   {
                      
                       xvalue = 0;
                       yvalue = 90;
                       chart1.Titles["Title12"].Visible = true;
                       chart1.Titles["Title12"].Position.X = float.Parse((xvalue).ToString());
                       chart1.Titles["Title12"].Position.Y = float.Parse((yvalue).ToString());
                       chart1.Titles["Title12"].Text = "Vb";
                   }
               }
             
               if (pfR.Contains("-"))
               {
                   pfR = pfR.Remove(0, 1);
                   Rpf = true;
               }
               //  pfY = "0.50";
               if (pfY.Contains("-"))
               {
                   pfY = pfY.Remove(0, 1);
                   Ypf = true;
               }
               //    pfB = "0.50";
               if (pfB.Contains("-"))
               {
                   pfB = pfB.Remove(0, 1);
                   Bpf = true;
               }
               if (pfR.Contains("Unity") || pfR.Contains("Lead") || pfR.Contains("Lag"))
               {
                   pfR = pfR.Replace("Unity", "");
                   pfR = pfR.Replace("Lead", "");
                   pfR = pfR.Replace("Lag", "");
               }
               if (pfY.Contains("Unity") || pfY.Contains("Lead") || pfY.Contains("Lag"))
               {
                   pfY = pfY.Replace("Unity", "");
                   pfY = pfY.Replace("Lead", "");
                   pfY = pfY.Replace("Lag", "");
               }
               if (pfB.Contains("Unity") || pfB.Contains("Lead") || pfB.Contains("Lag"))
               {
                   pfB = pfB.Replace("Unity", "");
                   pfB = pfB.Replace("Lead", "");
                   pfB = pfB.Replace("Lag", "");
               }
               float pffr = float.Parse(pfR);
               float pffy = float.Parse(pfY);
               float pffb = float.Parse(pfB);
               float irr = float.Parse(Ir);
               float iyy = float.Parse(Iy);
               float ibb = float.Parse(Ib);
               if ((pfR == "1.00" && Ir != "0" && vr != "0") || pfR == "1" && Ir != "0" && vr != "0")
               {
                  
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title7"].Visible = true;
                   //  chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                   xvalue = 0.001;
                   yvalue = 0.5;

                   chart1.Series["Ir"].Points.AddXY(0, 0);
                   chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ir"].Label = "Ir";
               }
               if ((pfR == "0.00" && Ir != "0" && vr != "0" && (irr > 0.09)) || pfR == "0" && Ir != "0" && vr != "0" && (irr > 0.09))
               {
                 
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title7"].Visible = true;
                   // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                   xvalue = 1.0;
                   yvalue = 0;
                   chart1.Series["Ir"].Points.AddXY(0, 0);
                   chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ir"].Label = "Ir";
               }
               if ((pffr <= 0.99 || pffr >= 0.49) && (Rpf == false) && pfR != "1" && pfR != "0" && Ir != "0" && vr != "0")
               //  if ((pfR == "0.99"||pfR=="0.98") && Ir != ""&&vr!="")
               {
                  
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title7"].Visible = true;
                   //  chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                   // xvalue = -0.1;
                   // yvalue = 0.5;
                   if (pffr == 0.99 || pffr >= 0.90)
                   {
                       xvalue = 0.1;
                       yvalue = 0.5;
                   }
                   else if (pffr == 0.89 || pffr >= 0.80)
                   {
                       xvalue = 0.2;
                       yvalue = 0.5;
                   }
                   else if (pffr == 0.79 || pffr >= 0.70)
                   {
                       xvalue = 0.3;
                       yvalue = 0.5;
                   }
                   else if (pffr == 0.69 || pffr >= 0.60)
                   {
                       xvalue = 0.4;
                       yvalue = 0.5;
                   }
                   else if (pffr == 0.59 || pffr >= 0.49)
                   {
                       xvalue = 0.5;
                       yvalue = 0.5;
                   }
                   chart1.Series["Ir"].Points.AddXY(0, 0);
                   chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ir"].Label = "Ir";
               }
               if ((pffr <= 0.99 || pffr >= 0.49) && (Rpf == true) && pfR != "0" && pfR != "1" && Ir != "0" && vr != "0")
               //  if ((pfR == "0.99"||pfR=="0.98") && Ir != ""&&vr!="")
               {
                  
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title7"].Visible = true;
                   // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                   // xvalue = -0.1;
                   // yvalue = 0.5;
                   if (pffr == 0.99 || pffr >= 0.90)
                   {
                       xvalue = -0.1;
                       yvalue = 0.7;
                   }
                   else if (pffr == 0.89 || pffr >= 0.80)
                   {
                       xvalue = -0.2;
                       yvalue = 0.7;
                   }
                   else if (pffr == 0.79 || pffr >= 0.70)
                   {
                       xvalue = -0.3;
                       yvalue = 0.7;
                   }
                   else if (pffr == 0.69 || pffr >= 0.60)
                   {
                       xvalue = -0.4;
                       yvalue = 0.7;
                   }
                   else if (pffr == 0.59 || pffr >= 0.49)
                   {
                       xvalue = -0.5;
                       yvalue = 0.7;
                   }
                   chart1.Series["Ir"].Points.AddXY(0, 0);
                   chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ir"].Label = "Ir";
               }
               if ((pfY == "1.00" && Iy != "0" && vy != "0") || pfY == "1" && Iy != "0" && vy != "0")
               {
                  
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title8"].Visible = true;
                   //  chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title8"].Text = "PF(y):" + "" + signpfy + "";
                   xvalue = 0.7;
                   yvalue = -0.7;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Iy"].Color = Color.DarkCyan;
                   }
                   chart1.Series["Iy"].Points.AddXY(0, 0);
                   chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Iy"].Label = "Iy";
               }
               if ((pfY == "0.00" && Iy != "0" && vy != "0" && (iyy > 0.09)) || pfY == "0" && Iy != "0" && vy != "0" && (iyy > 0.09))
               {
                 
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title8"].Visible = true;
                   //chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title8"].Text = "PF(y):" + "" + signpfy + "";
                   xvalue = -0.5;
                   yvalue = -1.0;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Iy"].Color = Color.DarkCyan;
                   }
                   chart1.Series["Iy"].Points.AddXY(0, 0);
                   chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Iy"].Label = "Iy";
               }
               if ((pffy <= 0.99 || pffy >= 0.49) && (Ypf == false) && pfY != "0" && pfY != "1" && Iy != "0" && vy != "0")
               // if ((pfY == "0.99" || pfY == "0.98") && Iy != ""&&vy!="")
               {


                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title8"].Visible = true;
                   //   chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title8"].Text = "PF(y):" + "" + signpfy + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       if (pffb == 0.99 || pffb >= 0.90)
                       {
                           xvalue = -0.7;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.89 || pffb >= 0.80)
                       {
                           xvalue = -0.7;
                           yvalue = -0.4;
                       }
                       else if (pffb == 0.79 || pffb >= 0.70)
                       {
                           xvalue = -0.7;
                           yvalue = -0.3;
                       }
                       else if (pffb == 0.69 || pffb >= 0.60)
                       {
                           xvalue = -0.7;
                           yvalue = -0.2;
                       }
                       else if (pffb == 0.59 || pffb >= 0.50)
                       {
                           xvalue = -0.7;
                           yvalue = 0.1;
                       }
                       chart1.Series["Ib"].Points.AddXY(0, 0);
                       chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ib"].Label = "Ib";
                   }
                   else
                   {
                       if (pffy == 0.99 || pffy >= 0.90)
                       {
                           xvalue = 0.6;
                           yvalue = -0.7;
                       }
                       else if (pffy == 0.89 || pffy >= 0.80)
                       {
                           xvalue = 0.5;
                           yvalue = -0.9;
                       }
                       else if (pffy == 0.79 || pffy >= 0.70)
                       {
                           xvalue = 0.4;
                           yvalue = -0.9;
                       }
                       else if (pffy == 0.69 || pffy >= 0.60)
                       {
                           xvalue = 0.3;
                           yvalue = -0.9;
                       }
                       else if (pffy == 0.59 || pffy >= 0.49)
                       {
                           xvalue = 0;
                           yvalue = -0.8;
                       }
                       chart1.Series["Iy"].Points.AddXY(0, 0);
                       chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Iy"].Label = "Iy";
                   }
                   //  xvalue = 0.7;
                   //   yvalue = -0.5;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Iy"].Color = Color.DarkCyan;
                   }
                  
               }
               if ((pffy <= 0.99 || pffy >= 0.49) && (Ypf == true) && pfY != "0" && pfY != "1" && Iy != "0" && vy != "0")
               // if ((pfY == "0.99" || pfY == "0.98") && Iy != ""&&vy!="")
               {
                 
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title8"].Visible = true;
                   //  chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                   chart1.Titles["Title8"].Text = "PF(y):" + "" + signpfy + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       if (pffb == 0.99 || pffb >= 0.90)
                       {
                           xvalue = -0.4;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.89 || pffb >= 0.80)
                       {
                           xvalue = -0.3;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.79 || pffb >= 0.70)
                       {
                           xvalue = -0.2;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.69 || pffb >= 0.60)
                       {
                           xvalue = -0.1;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.59 || pffb >= 0.50)
                       {
                           xvalue = 1.0;
                           yvalue = -0.5;
                       }
                       chart1.Series["Ib"].Points.AddXY(0, 0);
                       chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ib"].Label = "Ib";
                   }
                   else
                   {
                       if (pffy == 0.99 || pffy >= 0.90)
                       {
                           xvalue = 0.6;
                           yvalue = -0.4;
                       }
                       else if (pffy == 0.89 || pffy >= 0.80)
                       {
                           xvalue = 0.6;
                           yvalue = -0.3;
                       }
                       else if (pffy == 0.79 || pffy >= 0.70)
                       {
                           xvalue = 0.6;
                           yvalue = -0.2;
                       }
                       else if (pffy == 0.69 || pffy >= 0.60)
                       {
                           xvalue = 0.6;
                           yvalue = -0.1;
                       }
                       else if (pffy == 0.59 || pffy >= 0.49)
                       {
                           xvalue = 0.1;
                           yvalue = 0.1;
                       }
                       chart1.Series["Iy"].Points.AddXY(0, 0);
                       chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Iy"].Label = "Iy";
                   }
                   
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Iy"].Color = Color.DarkCyan;
                   }
                  
               }
               if (pfB == "1" && Ib != "" && vb != "")
               {
                   
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title9"].Visible = true;
                   //   chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                   xvalue = -0.7;
                   yvalue = -0.7;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ib"].Color = Color.SpringGreen;
                   }
                   chart1.Series["Ib"].Points.AddXY(0, 0);
                   chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ib"].Label = "Ib";
               }
               if (pfB == "0" && Ib != "0" && vb != "0" && (ibb > 0.09))
               {
                  
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title9"].Visible = true;
                   //  chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                   xvalue = -1.0;
                   yvalue = 1.0;
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ib"].Color = Color.SpringGreen;
                   }
                   chart1.Series["Ib"].Points.AddXY(0, 0);
                   chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                   chart1.Series["Ib"].Label = "Ib";
               }
               if ((pffb <= 0.99 || pffb >= 0.50) && (Bpf == false) && pfB != "0" && pfB != "1" && Ib != "0" && vb != "0")
               // if ((pfB == "0.99" || pfB == "0.98") && Ib != ""&&vb!="")
               {
                   
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title9"].Visible = true;
                   //  chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                   chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       if (pffy == 0.99 || pffy >= 0.90)
                       {
                           xvalue = 0.6;
                           yvalue = -0.7;
                       }
                       else if (pffy == 0.89 || pffy >= 0.80)
                       {
                           xvalue = 0.5;
                           yvalue = -0.9;
                       }
                       else if (pffy == 0.79 || pffy >= 0.70)
                       {
                           xvalue = 0.4;
                           yvalue = -0.9;
                       }
                       else if (pffy == 0.69 || pffy >= 0.60)
                       {
                           xvalue = 0.3;
                           yvalue = -0.9;
                       }
                       else if (pffy == 0.59 || pffy >= 0.49)
                       {
                           xvalue = 0;
                           yvalue = -0.8;
                       }
                       chart1.Series["Iy"].Points.AddXY(0, 0);
                       chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Iy"].Label = "Iy";
                   }
                   else
                   {
                       if (pffb == 0.99 || pffb >= 0.90)
                       {
                           xvalue = -0.7;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.89 || pffb >= 0.80)
                       {
                           xvalue = -0.7;
                           yvalue = -0.4;
                       }
                       else if (pffb == 0.79 || pffb >= 0.70)
                       {
                           xvalue = -0.7;
                           yvalue = -0.3;
                       }
                       else if (pffb == 0.69 || pffb >= 0.60)
                       {
                           xvalue = -0.7;
                           yvalue = -0.2;
                       }
                       else if (pffb == 0.59 || pffb >= 0.50)
                       {
                           xvalue = -0.7;
                           yvalue = 0.1;
                       }
                       chart1.Series["Ib"].Points.AddXY(0, 0);
                       chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ib"].Label = "Ib";
                   }
                  
                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ib"].Color = Color.SpringGreen;
                   }
                  
               }
               if ((pffb <= 0.99 || pffb >= 0.50) && (Bpf == true) && pfB != "0" && pfB != "1" && Ib != "0" && vb != "0")
            
               {
                  
                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title9"].Visible = true;
               
                   chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                   if (revesrephasebyte == "NOTOK")
                   {
                       if (pffy == 0.99 || pffy >= 0.90)
                       {
                           xvalue = 0.6;
                           yvalue = -0.4;
                       }
                       else if (pffy == 0.89 || pffy >= 0.80)
                       {
                           xvalue = 0.6;
                           yvalue = -0.3;
                       }
                       else if (pffy == 0.79 || pffy >= 0.70)
                       {
                           xvalue = 0.6;
                           yvalue = -0.2;
                       }
                       else if (pffy == 0.69 || pffy >= 0.60)
                       {
                           xvalue = 0.6;
                           yvalue = -0.1;
                       }
                       else if (pffy == 0.59 || pffy >= 0.49)
                       {
                           xvalue = 0.1;
                           yvalue = 0.1;
                       }
                       chart1.Series["Iy"].Points.AddXY(0, 0);
                       chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Iy"].Label = "Iy";
                   }
                   else
                   {
                       if (pffb == 0.99 || pffb >= 0.90)
                       {
                           xvalue = -0.4;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.89 || pffb >= 0.80)
                       {
                           xvalue = -0.3;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.79 || pffb >= 0.70)
                       {
                           xvalue = -0.2;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.69 || pffb >= 0.60)
                       {
                           xvalue = -0.1;
                           yvalue = -0.5;
                       }
                       else if (pffb == 0.59 || pffb >= 0.50)
                       {
                           xvalue = 1.0;
                           yvalue = -0.5;
                       }
                       chart1.Series["Ib"].Points.AddXY(0, 0);
                       chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                       chart1.Series["Ib"].Label = "Ib";
                   }

                   if (revesrephasebyte == "NOTOK")
                   {
                       chart1.Series["Ib"].Color = Color.SpringGreen;
                   }
                  
               }
              
               if (vr == "0" && pfR == "0" && Ir == "0")
               {
                  
                   chart1.Titles["Title1"].Visible = true;
                   chart1.Titles["Title1"].Text = "Vr:" + "" + vr + "";
                 
                   chart1.Titles["Title4"].Visible = true;
                   chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                   chart1.Titles["Title7"].Visible = true;
                   // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                   chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
               

               }
               if (vy == "0" && pfY == "0" && Iy == "0")
               {
                  
                   chart1.Titles["Title2"].Visible = true;
                   chart1.Titles["Title2"].Text = "Vy:" + "" + vy + "";
                
                   chart1.Titles["Title5"].Visible = true;
                   chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                   chart1.Titles["Title8"].Visible = true;
                 
                   chart1.Titles["Title8"].Text = "PF(Y):" + "" + signpfy + "";
                 
               }
               if (vb == "0" && pfB == "0" && Ib == "0")
               {
                   
                   chart1.Titles["Title3"].Visible = true;
                   chart1.Titles["Title3"].Text = "Vb:" + "" + vb + "";

                   chart1.Titles["Title6"].Visible = true;
                   chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                   chart1.Titles["Title9"].Visible = true;
                  
                   chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                 
               }
           }
           else
           {
               MessageBox.Show("Graph is Already Present");
           }
        }
        public void RYBfunc()
        {
            string pf = ".70";
            if (comboBox2.SelectedIndex == 0)
            {
                revesrephasebyte = "OK";
            }
            else
            {
                revesrephasebyte = "NOTOK";
            }
            if (chart1.Series["Vr"].Points.Count == 0 && chart1.Series["Vy"].Points.Count == 0 && chart1.Series["Vb"].Points.Count == 0 && chart1.Series["Ir"].Points.Count == 0 && chart1.Series["Iy"].Points.Count == 0 && chart1.Series["Ib"].Points.Count == 0)
            {
                chart1.Titles["MTR"].Visible = true;
                chart1.Titles["MTR"].Text = "Meter Serial No:" + "" + srno1 + " " + "" + mtrRTC11 + "";
                chart1.Titles["Title13"].Visible = true;
                chart1.Titles["Title13"].Text = "Phase Sequence:" + "" + revesrephasebyte + "";

                if (vr != "0")
                {

                    chart1.Titles["Title1"].Visible = true;
                    chart1.Titles["Title1"].Text = "Vr:" + "" + vr + "";
                    xvalue = 0.001;
                    yvalue = 1.0;
                    // chart1.Series["Vr"].Color = Color.Green;
                    chart1.Series["Vr"].Points.AddXY(0, 0);
                    chart1.Series["Vr"].Points.AddXY(xvalue, yvalue);
                    chart1.Titles["Title4"].Visible = true;
                    chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                    chart1.Titles["Title7"].Visible = true;
                    // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                    chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                    //  chart1.Series["Vr"].Name = "VOLTAGE";
                    chart1.Titles["Title10"].Visible = true;
                    xvalue = 30;
                    yvalue = 0;
                    chart1.Titles["Title10"].Position.X = float.Parse((xvalue).ToString());
                    chart1.Titles["Title10"].Position.Y = float.Parse((yvalue).ToString());
                    chart1.Titles["Title10"].Text = "Vr";


                }
                if (vy != "0")
                {

                    chart1.Titles["Title2"].Visible = true;
                    chart1.Titles["Title2"].Text = "Vy:" + "" + vy + "";
                    xvalue = 0.9;
                    yvalue = -0.9;

                    chart1.Series["Vy"].Points.AddXY(0, 0);
                    chart1.Series["Vy"].Points.AddXY(xvalue, yvalue);
                    chart1.Titles["Title5"].Visible = true;
                    chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                    chart1.Titles["Title8"].Visible = true;
                    // chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                    chart1.Titles["Title8"].Text = "PF(Y):" + "" + signpfy + "";
                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Vy"].Color = Color.Blue;
                        ////
                        chart1.Series["Vy"].Name = "V b";


                        xvalue = 65;
                        yvalue = 88;
                        chart1.Titles["Title11"].Visible = true;
                        chart1.Titles["Title11"].Position.X = float.Parse((xvalue).ToString());
                        chart1.Titles["Title11"].Position.Y = float.Parse((yvalue).ToString());
                        chart1.Titles["Title11"].Text = "Vb";
                    }
                    else
                    {
                        ;
                        xvalue = 65;
                        yvalue = 88;
                        chart1.Titles["Title11"].Visible = true;
                        chart1.Titles["Title11"].Position.X = float.Parse((xvalue).ToString());
                        chart1.Titles["Title11"].Position.Y = float.Parse((yvalue).ToString());
                        chart1.Titles["Title11"].Text = "Vy";
                    }
                }
                if (vb != "0")
                {

                    chart1.Titles["Title3"].Visible = true;
                    chart1.Titles["Title3"].Text = "Vb:" + "" + vb + "";
                    xvalue = -0.9;
                    yvalue = -0.9;

                    chart1.Series["Vb"].Points.AddXY(0, 0);
                    chart1.Series["Vb"].Points.AddXY(xvalue, yvalue);
                    chart1.Titles["Title6"].Visible = true;
                    chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                    chart1.Titles["Title9"].Visible = true;
                    // chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                    chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Vb"].Color = Color.Yellow;
                        chart1.Series["Vb"].Name = "V y";

                        xvalue = 0;
                        yvalue = 90;

                        chart1.Titles["Title12"].Visible = true;
                        //yvalue = -0.8;
                        chart1.Titles["Title12"].Position.X = float.Parse((xvalue).ToString());
                        chart1.Titles["Title12"].Position.Y = float.Parse((yvalue).ToString());
                        chart1.Titles["Title12"].Text = "Vy";
                    }
                    else
                    {

                        xvalue = 0;
                        yvalue = 90;
                        chart1.Titles["Title12"].Visible = true;
                        chart1.Titles["Title12"].Position.X = float.Parse((xvalue).ToString());
                        chart1.Titles["Title12"].Position.Y = float.Parse((yvalue).ToString());
                        chart1.Titles["Title12"].Text = "Vb";
                    }
                }

                if (pfR.Contains("-"))
                {
                    pfR = pfR.Remove(0, 1);
                    Rpf = true;
                }
                //  pfY = "0.50";
                if (pfY.Contains("-"))
                {
                    pfY = pfY.Remove(0, 1);
                    Ypf = true;
                }
                //    pfB = "0.50";
                if (pfB.Contains("-"))
                {
                    pfB = pfB.Remove(0, 1);
                    Bpf = true;
                }
                if (pfR.Contains("Unity") || pfR.Contains("Lead") || pfR.Contains("Lag"))
                {
                    pfR = pfR.Replace("Unity", "");
                    pfR = pfR.Replace("Lead", "");
                    pfR = pfR.Replace("Lag", "");
                }
                if (pfY.Contains("Unity") || pfY.Contains("Lead") || pfY.Contains("Lag"))
                {
                    pfY = pfY.Replace("Unity", "");
                    pfY = pfY.Replace("Lead", "");
                    pfY = pfY.Replace("Lag", "");
                }
                if (pfB.Contains("Unity") || pfB.Contains("Lead") || pfB.Contains("Lag"))
                {
                    pfB = pfB.Replace("Unity", "");
                    pfB = pfB.Replace("Lead", "");
                    pfB = pfB.Replace("Lag", "");
                }
                float pffr = float.Parse(pfR);
                float pffy = float.Parse(pfY);
                float pffb = float.Parse(pfB);
                float irr = float.Parse(Ir);
                float iyy = float.Parse(Iy);
                float ibb = float.Parse(Ib);
                if ((pfR == "1.00" && Ir != "0" && vr != "0") || pfR == "1" && Ir != "0" && vr != "0")
                {

                    chart1.Titles["Title4"].Visible = true;
                    chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                    chart1.Titles["Title7"].Visible = true;
                    //  chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                    chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                    xvalue = 0.001;
                    yvalue = 0.5;

                    chart1.Series["Ir"].Points.AddXY(0, 0);
                    chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ir"].Label = "Ir";
                }
                if ((pfR == "0.00" && Ir != "0" && vr != "0" && (irr > 0.09)) || pfR == "0" && Ir != "0" && vr != "0" && (irr > 0.09))
                {

                    chart1.Titles["Title4"].Visible = true;
                    chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                    chart1.Titles["Title7"].Visible = true;
                    // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                    chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                    xvalue = 1.0;
                    yvalue = 0;
                    chart1.Series["Ir"].Points.AddXY(0, 0);
                    chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ir"].Label = "Ir";
                }
                if ((pffr <= 0.99 || pffr >= 0.49) && (Rpf == false) && pfR != "1" && pfR != "0" && Ir != "0" && vr != "0")
                //  if ((pfR == "0.99"||pfR=="0.98") && Ir != ""&&vr!="")
                {

                    chart1.Titles["Title4"].Visible = true;
                    chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                    chart1.Titles["Title7"].Visible = true;
                    //  chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                    chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                    // xvalue = -0.1;
                    // yvalue = 0.5;
                    if (pffr == 0.99 || pffr >= 0.90)
                    {
                        xvalue = 0.1;
                        yvalue = 0.5;
                    }
                    else if (pffr == 0.89 || pffr >= 0.80)
                    {
                        xvalue = 0.2;
                        yvalue = 0.5;
                    }
                    else if (pffr == 0.79 || pffr >= 0.70)
                    {
                        xvalue = 0.3;
                        yvalue = 0.5;
                    }
                    else if (pffr == 0.69 || pffr >= 0.60)
                    {
                        xvalue = 0.4;
                        yvalue = 0.5;
                    }
                    else if (pffr == 0.59 || pffr >= 0.49)
                    {
                        xvalue = 0.5;
                        yvalue = 0.5;
                    }
                    chart1.Series["Ir"].Points.AddXY(0, 0);
                    chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ir"].Label = "Ir";
                }
                if ((pffr <= 0.99 || pffr >= 0.49) && (Rpf == true) && pfR != "0" && pfR != "1" && Ir != "0" && vr != "0")
                //  if ((pfR == "0.99"||pfR=="0.98") && Ir != ""&&vr!="")
                {

                    chart1.Titles["Title4"].Visible = true;
                    chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                    chart1.Titles["Title7"].Visible = true;
                    // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                    chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";
                    // xvalue = -0.1;
                    // yvalue = 0.5;
                    if (pffr == 0.99 || pffr >= 0.90)
                    {
                        xvalue = -0.1;
                        yvalue = 0.7;
                    }
                    else if (pffr == 0.89 || pffr >= 0.80)
                    {
                        xvalue = -0.2;
                        yvalue = 0.7;
                    }
                    else if (pffr == 0.79 || pffr >= 0.70)
                    {
                        xvalue = -0.3;
                        yvalue = 0.7;
                    }
                    else if (pffr == 0.69 || pffr >= 0.60)
                    {
                        xvalue = -0.4;
                        yvalue = 0.7;
                    }
                    else if (pffr == 0.59 || pffr >= 0.49)
                    {
                        xvalue = -0.5;
                        yvalue = 0.7;
                    }
                    chart1.Series["Ir"].Points.AddXY(0, 0);
                    chart1.Series["Ir"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ir"].Label = "Ir";
                }
                if ((pfY == "1.00" && Iy != "0" && vy != "0") || pfY == "1" && Iy != "0" && vy != "0")
                {

                    chart1.Titles["Title5"].Visible = true;
                    chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                    chart1.Titles["Title8"].Visible = true;
                    //  chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                    chart1.Titles["Title8"].Text = "PF(y):" + "" + signpfy + "";
                    xvalue = 0.7;
                    yvalue = -0.7;
                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Iy"].Color = Color.DarkCyan;
                    }
                    chart1.Series["Iy"].Points.AddXY(0, 0);
                    chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Iy"].Label = "Iy";
                }
                if ((pfY == "0.00" && Iy != "0" && vy != "0" && (iyy > 0.09)) || pfY == "0" && Iy != "0" && vy != "0" && (iyy > 0.09))
                {

                    chart1.Titles["Title5"].Visible = true;
                    chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                    chart1.Titles["Title8"].Visible = true;
                    //chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                    chart1.Titles["Title8"].Text = "PF(y):" + "" + signpfy + "";
                    xvalue = -0.5;
                    yvalue = -1.0;
                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Iy"].Color = Color.DarkCyan;
                    }
                    chart1.Series["Iy"].Points.AddXY(0, 0);
                    chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Iy"].Label = "Iy";
                }
                if ((pffy <= 0.99 || pffy >= 0.49) && (Ypf == false) && pfY != "0" && pfY != "1" && Iy != "0" && vy != "0")
                // if ((pfY == "0.99" || pfY == "0.98") && Iy != ""&&vy!="")
                {


                    chart1.Titles["Title5"].Visible = true;
                    chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                    chart1.Titles["Title8"].Visible = true;
                    //   chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                    chart1.Titles["Title8"].Text = "PF(y):" + "" + signpfy + "";
                    if (revesrephasebyte == "NOTOK")
                    {
                        if (pffb == 0.99 || pffb >= 0.90)
                        {
                            xvalue = -0.7;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.89 || pffb >= 0.80)
                        {
                            xvalue = -0.7;
                            yvalue = -0.4;
                        }
                        else if (pffb == 0.79 || pffb >= 0.70)
                        {
                            xvalue = -0.7;
                            yvalue = -0.3;
                        }
                        else if (pffb == 0.69 || pffb >= 0.60)
                        {
                            xvalue = -0.7;
                            yvalue = -0.2;
                        }
                        else if (pffb == 0.59 || pffb >= 0.50)
                        {
                            xvalue = -0.7;
                            yvalue = 0.1;
                        }
                        chart1.Series["Ib"].Points.AddXY(0, 0);
                        chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                        chart1.Series["Ib"].Label = "Ib";
                    }
                    else
                    {
                        if (pffy == 0.99 || pffy >= 0.90)
                        {
                            xvalue = 0.6;
                            yvalue = -0.7;
                        }
                        else if (pffy == 0.89 || pffy >= 0.80)
                        {
                            xvalue = 0.5;
                            yvalue = -0.9;
                        }
                        else if (pffy == 0.79 || pffy >= 0.70)
                        {
                            xvalue = 0.4;
                            yvalue = -0.9;
                        }
                        else if (pffy == 0.69 || pffy >= 0.60)
                        {
                            xvalue = 0.3;
                            yvalue = -0.9;
                        }
                        else if (pffy == 0.59 || pffy >= 0.49)
                        {
                            xvalue = 0;
                            yvalue = -0.8;
                        }
                        chart1.Series["Iy"].Points.AddXY(0, 0);
                        chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                        chart1.Series["Iy"].Label = "Iy";
                    }
                    //  xvalue = 0.7;
                    //   yvalue = -0.5;
                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Iy"].Color = Color.DarkCyan;
                    }

                }
                if ((pffy <= 0.99 || pffy >= 0.49) && (Ypf == true) && pfY != "0" && pfY != "1" && Iy != "0" && vy != "0")
                // if ((pfY == "0.99" || pfY == "0.98") && Iy != ""&&vy!="")
                {

                    chart1.Titles["Title5"].Visible = true;
                    chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                    chart1.Titles["Title8"].Visible = true;
                    //  chart1.Titles["Title8"].Text = "PF(Y):" + "" + pfY + "";
                    chart1.Titles["Title8"].Text = "PF(y):" + "" + signpfy + "";
                    if (revesrephasebyte == "NOTOK")
                    {
                        if (pffb == 0.99 || pffb >= 0.90)
                        {
                            xvalue = -0.4;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.89 || pffb >= 0.80)
                        {
                            xvalue = -0.3;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.79 || pffb >= 0.70)
                        {
                            xvalue = -0.2;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.69 || pffb >= 0.60)
                        {
                            xvalue = -0.1;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.59 || pffb >= 0.50)
                        {
                            xvalue = 1.0;
                            yvalue = -0.5;
                        }
                        chart1.Series["Ib"].Points.AddXY(0, 0);
                        chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                        chart1.Series["Ib"].Label = "Ib";
                    }
                    else
                    {
                        if (pffy == 0.99 || pffy >= 0.90)
                        {
                            xvalue = 0.6;
                            yvalue = -0.4;
                        }
                        else if (pffy == 0.89 || pffy >= 0.80)
                        {
                            xvalue = 0.6;
                            yvalue = -0.3;
                        }
                        else if (pffy == 0.79 || pffy >= 0.70)
                        {
                            xvalue = 0.6;
                            yvalue = -0.2;
                        }
                        else if (pffy == 0.69 || pffy >= 0.60)
                        {
                            xvalue = 0.6;
                            yvalue = -0.1;
                        }
                        else if (pffy == 0.59 || pffy >= 0.49)
                        {
                            xvalue = 0.1;
                            yvalue = 0.1;
                        }
                        chart1.Series["Iy"].Points.AddXY(0, 0);
                        chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                        chart1.Series["Iy"].Label = "Iy";
                    }

                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Iy"].Color = Color.DarkCyan;
                    }

                }
                if (pfB == "1" && Ib != "" && vb != "")
                {

                    chart1.Titles["Title6"].Visible = true;
                    chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                    chart1.Titles["Title9"].Visible = true;
                    //   chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                    chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                    xvalue = -0.7;
                    yvalue = -0.7;
                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Ib"].Color = Color.SpringGreen;
                    }
                    chart1.Series["Ib"].Points.AddXY(0, 0);
                    chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ib"].Label = "Ib";
                }
                if (pfB == "0" && Ib != "0" && vb != "0" && (ibb > 0.09))
                {

                    chart1.Titles["Title6"].Visible = true;
                    chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                    chart1.Titles["Title9"].Visible = true;
                    //  chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                    chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                    xvalue = -1.0;
                    yvalue = 1.0;
                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Ib"].Color = Color.SpringGreen;
                    }
                    chart1.Series["Ib"].Points.AddXY(0, 0);
                    chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                    chart1.Series["Ib"].Label = "Ib";
                }
                if ((pffb <= 0.99 || pffb >= 0.50) && (Bpf == false) && pfB != "0" && pfB != "1" && Ib != "0" && vb != "0")
                // if ((pfB == "0.99" || pfB == "0.98") && Ib != ""&&vb!="")
                {

                    chart1.Titles["Title6"].Visible = true;
                    chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                    chart1.Titles["Title9"].Visible = true;
                    //  chart1.Titles["Title9"].Text = "PF(B):" + "" + pfB + "";
                    chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                    if (revesrephasebyte == "NOTOK")
                    {
                        if (pffy == 0.99 || pffy >= 0.90)
                        {
                            xvalue = 0.6;
                            yvalue = -0.7;
                        }
                        else if (pffy == 0.89 || pffy >= 0.80)
                        {
                            xvalue = 0.5;
                            yvalue = -0.9;
                        }
                        else if (pffy == 0.79 || pffy >= 0.70)
                        {
                            xvalue = 0.4;
                            yvalue = -0.9;
                        }
                        else if (pffy == 0.69 || pffy >= 0.60)
                        {
                            xvalue = 0.3;
                            yvalue = -0.9;
                        }
                        else if (pffy == 0.59 || pffy >= 0.49)
                        {
                            xvalue = 0;
                            yvalue = -0.8;
                        }
                        chart1.Series["Iy"].Points.AddXY(0, 0);
                        chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                        chart1.Series["Iy"].Label = "Iy";
                    }
                    else
                    {
                        if (pffb == 0.99 || pffb >= 0.90)
                        {
                            xvalue = -0.7;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.89 || pffb >= 0.80)
                        {
                            xvalue = -0.7;
                            yvalue = -0.4;
                        }
                        else if (pffb == 0.79 || pffb >= 0.70)
                        {
                            xvalue = -0.7;
                            yvalue = -0.3;
                        }
                        else if (pffb == 0.69 || pffb >= 0.60)
                        {
                            xvalue = -0.7;
                            yvalue = -0.2;
                        }
                        else if (pffb == 0.59 || pffb >= 0.50)
                        {
                            xvalue = -0.7;
                            yvalue = 0.1;
                        }
                        chart1.Series["Ib"].Points.AddXY(0, 0);
                        chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                        chart1.Series["Ib"].Label = "Ib";
                    }

                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Ib"].Color = Color.SpringGreen;
                    }

                }
                if ((pffb <= 0.99 || pffb >= 0.50) && (Bpf == true) && pfB != "0" && pfB != "1" && Ib != "0" && vb != "0")
                {

                    chart1.Titles["Title6"].Visible = true;
                    chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                    chart1.Titles["Title9"].Visible = true;

                    chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";
                    if (revesrephasebyte == "NOTOK")
                    {
                        if (pffy == 0.99 || pffy >= 0.90)
                        {
                            xvalue = 0.6;
                            yvalue = -0.4;
                        }
                        else if (pffy == 0.89 || pffy >= 0.80)
                        {
                            xvalue = 0.6;
                            yvalue = -0.3;
                        }
                        else if (pffy == 0.79 || pffy >= 0.70)
                        {
                            xvalue = 0.6;
                            yvalue = -0.2;
                        }
                        else if (pffy == 0.69 || pffy >= 0.60)
                        {
                            xvalue = 0.6;
                            yvalue = -0.1;
                        }
                        else if (pffy == 0.59 || pffy >= 0.49)
                        {
                            xvalue = 0.1;
                            yvalue = 0.1;
                        }
                        chart1.Series["Iy"].Points.AddXY(0, 0);
                        chart1.Series["Iy"].Points.AddXY(xvalue, yvalue);
                        chart1.Series["Iy"].Label = "Iy";
                    }
                    else
                    {
                        if (pffb == 0.99 || pffb >= 0.90)
                        {
                            xvalue = -0.4;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.89 || pffb >= 0.80)
                        {
                            xvalue = -0.3;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.79 || pffb >= 0.70)
                        {
                            xvalue = -0.2;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.69 || pffb >= 0.60)
                        {
                            xvalue = -0.1;
                            yvalue = -0.5;
                        }
                        else if (pffb == 0.59 || pffb >= 0.50)
                        {
                            xvalue = 1.0;
                            yvalue = -0.5;
                        }
                        chart1.Series["Ib"].Points.AddXY(0, 0);
                        chart1.Series["Ib"].Points.AddXY(xvalue, yvalue);
                        chart1.Series["Ib"].Label = "Ib";
                    }

                    if (revesrephasebyte == "NOTOK")
                    {
                        chart1.Series["Ib"].Color = Color.SpringGreen;
                    }

                }

                if (vr == "0" && pfR == "0" && Ir == "0")
                {

                    chart1.Titles["Title1"].Visible = true;
                    chart1.Titles["Title1"].Text = "Vr:" + "" + vr + "";

                    chart1.Titles["Title4"].Visible = true;
                    chart1.Titles["Title4"].Text = "Ir:" + "" + Ir + "";
                    chart1.Titles["Title7"].Visible = true;
                    // chart1.Titles["Title7"].Text = "PF(R):" + "" + pfR + "";
                    chart1.Titles["Title7"].Text = "PF(R):" + "" + signpfr + "";


                }
                if (vy == "0" && pfY == "0" && Iy == "0")
                {

                    chart1.Titles["Title2"].Visible = true;
                    chart1.Titles["Title2"].Text = "Vy:" + "" + vy + "";

                    chart1.Titles["Title5"].Visible = true;
                    chart1.Titles["Title5"].Text = "Iy:" + "" + Iy + "";
                    chart1.Titles["Title8"].Visible = true;

                    chart1.Titles["Title8"].Text = "PF(Y):" + "" + signpfy + "";

                }
                if (vb == "0" && pfB == "0" && Ib == "0")
                {

                    chart1.Titles["Title3"].Visible = true;
                    chart1.Titles["Title3"].Text = "Vb:" + "" + vb + "";

                    chart1.Titles["Title6"].Visible = true;
                    chart1.Titles["Title6"].Text = "Ib:" + "" + Ib + "";
                    chart1.Titles["Title9"].Visible = true;

                    chart1.Titles["Title9"].Text = "PF(b):" + "" + signpfb + "";

                }
            }
            else
            {
                MessageBox.Show("Graph is Already Present");
            }
        }
        private void button4_Click(object sender, EventArgs e)
        {
          //  double xvalue = 0.2;
         //   double yvalue = -0.2;
            chart1.Series["Series3"].Points.AddXY(0, 0);
          //  chart1.Series["Series3"].Points.AddXY(xvalue, yvalue);
            chart1.Series["Series3"].LabelAngle = 60;
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }

        private void label4_Click(object sender, EventArgs e)
        {

        }

        private void label8_Click(object sender, EventArgs e)
        {

        }

        private void button5_Click(object sender, EventArgs e)
        {
            if (checkBox1.Checked)
            {
                RYBfunc();
            }
            else if(checkBox2.Checked)
            {
                YBR();
            }
            else if (checkBox3.Checked)
            {
                BRY();
            }
            else
            {
                  RYBfunc();
            }
        }
        private void DrawCircle(PaintEventArgs e, int x, int y, int width, int height)
        {
            System.Drawing.Pen pen = new System.Drawing.Pen(System.Drawing.Color.Red, 3);
            e.Graphics.DrawEllipse(pen, x - width / 2, y - height / 2, width, height);
        }
        private void button6_Click(object sender, EventArgs e)
        {
            int lastX = Cursor.Position.X;//the first click x cursor position
            int lastY = Cursor.Position.Y;//the first click y cursor  position,        
            lastX = 250;
           lastY = 50;
          //  lastX = 0;
            //is there any way to reuse the Cursor.Position for different point ??
            int x = Cursor.Position.X;//the second click x cursor position
            int y = Cursor.Position.Y;//the second click y cursor  position
            x = 250;
            y = 50;
            Graphics g;
            double oradius = Math.Sqrt(((lastX - x) ^ 2) + ((lastY - y) ^ 2));
            //double newy = Math.Sqrt(lastY);
            // int newxv = Convert.ToInt32(newx);
            int radius = Convert.ToInt32(oradius);
            radius = 50;
            g = this.CreateGraphics();

            Rectangle rectangle = new Rectangle();
            PaintEventArgs arg = new PaintEventArgs(g, rectangle);

            DrawCircle(arg, x, y, radius, radius);
        }

        private void button7_Click(object sender, EventArgs e)
        {
            if (textBox1.Text != "" && textBox1.Text == "PHASER")
            {
                checkBox1.Visible = true;
                checkBox2.Visible = true;
                checkBox3.Visible = true;
                label25.Visible = true;
                comboBox2.Visible = true;
                button5.Visible = true;
            }
            else
            {
                checkBox1.Visible = false;
                checkBox2.Visible = false;
                checkBox3.Visible = false;
                label25.Visible = false;
                comboBox2.Visible = false;
                button5.Visible = false;
            }
        }
    }
}

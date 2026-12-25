using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Configuration;
using System.Data.OleDb;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using System.Runtime.InteropServices;

namespace dlsm
{
    public partial class Consumer_Details : Form
    {
        public Consumer_Details()
        {
            InitializeComponent();
        }

        private void label1_Click(object sender, EventArgs e)
        {

        }
       // string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        string[] mtrarray = new string[0];
        private void button1_Click(object sender, EventArgs e)
        {
            string id = textBox1.Text;
            string name = textBox2.Text;
            string MeterSerialno = textBox3.Text;
            string Location = textBox4.Text;
            string phone = textBox5.Text;
            bool valid = true;
            if (id == "")
            {
                MessageBox.Show("Consumer Id can't be left blank.");
                valid = false;
            }
            //else if (id.Length < 5)
            //{
            //    MessageBox.Show("Consumer Id should be 5 characters long.");
            //    valid = false;
            //}
            if (valid && name == "")
            {
                MessageBox.Show("Name can't be left blank.");
                valid = false;
            }
            if (valid && MeterSerialno == "")
            {
                MessageBox.Show("MeterSerialno can't be left blank.");
                valid = false;
            }
            //if (valid && phone == "")
            //{
            //    MessageBox.Show("Contact no can't be left blank.");
            //    valid = false;
            //}
            if (valid)
            {
                OleDbConnection c = new OleDbConnection(ConnectionString);
               // OleDbConnection c = new OleDbConnection(ConnectionString);
                if (c.State == ConnectionState.Closed)
                    c.Open();

                string query = "select count(*) from consumer_report where [MeterserialNo] = '" + MeterSerialno + "'";
                OleDbCommand cmd = new OleDbCommand(query, c);
                int count = int.Parse(Convert.ToString(cmd.ExecuteScalar()));
                if (count == 0)
                {

                    query = "insert into consumer_report values('" + name + "','" + id + "','" + MeterSerialno + "','" + Location + "')";
                    cmd = new OleDbCommand(query, c);
                    cmd.ExecuteReader();
                }
                else
                {
                    query = "Update consumer_report set [ConsumerName] = '" + name + "', [ConsumerID] = '" + id + "', [Location] = '" + Location + "', [MeterserialNo] = '" + MeterSerialno + "' where [MeterserialNo] = '" + MeterSerialno + "'";
                    cmd = new OleDbCommand(query, c);
                    cmd.ExecuteReader();
                }
                MessageBox.Show("Save successfully");
                textBox1.Clear();
                textBox2.Clear();
                textBox3.Clear();
                textBox4.Clear();
                textBox5.Clear();
            }
        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            string srhelp = @"C:\AEWBCS\Smart_BCS\1PH\Demo.xlsx";
            Help.ShowHelp(this, srhelp);
        }
        string duplicateval;
        string[] duplicate = new string[0];
        bool rowsEquall = true;
        Int32 cc = 3;
        bool exceldemo;
        string connam; string conid; string loc; string mtr;
        OleDbCommand cmd1;
        OleDbDataReader dr1;
        OleDbDataReader dr11;
        int ind = 1;
        private void button3_Click(object sender, EventArgs e)
        {
            string datetimestamp = string.Format("{0:yyyy-MM-dd_hh-mm-ss-tt}.txt", DateTime.Now);
            string excelpath;
            try
            {
                OleDbConnection c = new OleDbConnection(ConnectionString);
                if (c.State == ConnectionState.Closed)
                    c.Open();
                string path;
                OpenFileDialog ofd = new OpenFileDialog();
                ofd.InitialDirectory = @"c:\";
                ofd.Filter = "Excel Files |*.xlsx|All files (*.*)|*.*";
                //browsedFile.Filter = "Excel Files (*.xls,*.xlsx,*.xlsm,*.xlsb)" +
                //  "|.xls,*.xlsx,*.xlsm,*.xlsb|All files (*.*)|*.*";
                ofd.ShowDialog();
                path = ofd.FileName;

                Excel.Application appExl;
                Excel.Workbook workbook;
                Excel.Worksheet NwSheet;
                Excel.Range ShtRange;
                appExl = new Excel.Application();
                workbook = appExl.Workbooks.Open(path, Missing.Value, Missing.Value,
                    Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                    Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value);
                NwSheet = (Excel.Worksheet)workbook.Sheets.get_Item(1);
                int Cnum = 0;
                int Rnum = 0;
                ShtRange = NwSheet.UsedRange;
                DataTable dt = new DataTable();
                //dt.Columns.Add("Unit_No");
                //dt.Columns.Add("Status");
                dt.Columns.Add("ConsumerName");
                dt.Columns.Add("ConsumerID");

                dt.Columns.Add("Location");
                dt.Columns.Add("MeterserialNo");

                for (Rnum = 2; Rnum <= ShtRange.Rows.Count; Rnum++)
                {
                    DataRow dr = dt.NewRow();
                    for (Cnum = 1; Cnum <= ShtRange.Columns.Count; Cnum++)
                    {

                        dr[Cnum - 1] = (ShtRange.Cells[Rnum, Cnum] as Excel.Range).Value2.ToString();
                        //if (dr[Cnum - 1] == null)
                        //{
                        //    MessageBox.Show("ss");
                        //}

                    }

                    dt.Rows.Add(dr);
                    dt.AcceptChanges();
                }
                workbook.Close(true, Missing.Value, Missing.Value);
                appExl.Quit();

                duplicate = new string[0];

                DataTable dt11 = new DataTable();

                //dt11.Columns.Add("Unit_No");
                //dt11.Columns.Add("Status");
                dt11.Columns.Add("ConsumerName");
                dt11.Columns.Add("ConsumerID");

                dt11.Columns.Add("Location");
                dt11.Columns.Add("MeterserialNo");
                for (Int32 r0 = 0; r0 < dt.Rows.Count; r0++)
                {

                    for (Int32 r1 = 0; r1 < dt.Rows.Count; r1++)
                    //  for (Int32 r1 = r0+1; r1 < dt.Rows.Count; r1++)
                    {
                        if (r1 != r0)
                        {


                            // cc = 0;

                            //   for (Int32 cc = 0; cc < dt.Columns.Count; cc++)
                            //   {
                            if (Object.Equals(dt.Rows[r0][cc], dt.Rows[r1][cc]))
                            {

                                duplicateval = dt.Rows[r0][cc].ToString();
                                Array.Resize(ref duplicate, duplicate.Length + 1);
                                duplicate[duplicate.Length - 1] = duplicateval;
                                rowsEquall = false;
                                exceldemo = true;


                            }
                        }


                    }
                    if (rowsEquall == true)
                    {
                        DataRow dt11row = dt.NewRow();
                        //string dd = dt.Rows[r0][0].ToString();
                        //string dd1 = dt.Rows[r0][1].ToString();
                        //dt11row["Unit_No"] = dd;
                        //dt11row["Status"] = dd1;                            dt11.Columns.Add("ConsumerName");

                        string dd = dt.Rows[r0][0].ToString();
                        string dd1 = dt.Rows[r0][1].ToString();
                        string dd2 = dt.Rows[r0][2].ToString();
                        string dd3 = dt.Rows[r0][3].ToString();
                        // string dd4 = dt.Rows[r0][4].ToString();
                        dt11row["ConsumerName"] = dd;
                        dt11row["ConsumerID"] = dd1;
                        dt11row["Location"] = dd2;
                        dt11row["MeterserialNo"] = dd3;


                        dt11.Rows.Add(dt11row.ItemArray);
                        //  }
                        //   }
                    }
                    rowsEquall = true;

                }
                excelpath = @"C:\AEWBCS\import\" + datetimestamp + " ERROR .xlsx";

                appExl = new Excel.Application();
                workbook = appExl.Workbooks.Add(Missing.Value);
                NwSheet = (Excel.Worksheet)workbook.ActiveSheet;
                NwSheet.Cells[1, 1] = "METER  SERIAL NUMBER ";
                NwSheet.Cells[1, 2] = " REMARK ";
                ((Excel.Range)NwSheet.Cells[1, 1]).EntireRow.Font.Bold = true;
                ((Excel.Range)NwSheet.Cells[1, 1]).EntireRow.Font.Color = Color.Pink;
                ((Excel.Range)NwSheet.Cells[1, 1]).Interior.Color = Color.Green;
                ((Excel.Range)NwSheet.Cells[1, 2]).EntireRow.Font.Bold = true;
                ((Excel.Range)NwSheet.Cells[1, 2]).EntireRow.Font.Color = Color.Pink;
                ((Excel.Range)NwSheet.Cells[1, 2]).Interior.Color = Color.Green;

                int length = duplicate.GetLength(0);
                int row1 = 2;
                for (int i = 0; i < length; i++)
                {
                    NwSheet.Cells[row1, 1] = duplicate[i].ToString();

                    NwSheet.Cells[row1, 2] = "Duplicate";
                    ((Excel.Range)NwSheet.Cells[row1, 2]).EntireRow.Font.Bold = true;
                    row1++;
                }
                //int length1 = duplicate.GetLength(0);
                //int row11 = row1;
                //for (int i = 0; i < length1; i++)
                //{
                //    NwSheet.Cells[row11, 1] = duplicate[i].ToString();
                //    NwSheet.Cells[row11, 2] = "error1";
                //    ((Excel.Range)NwSheet.Cells[row11, 2]).EntireRow.Font.Bold = true;
                //    row11++;
                //}
                //if (exceldemo == true)
                //{
                workbook.SaveAs(excelpath, ConflictResolution: Excel.XlSaveConflictResolution.xlLocalSessionChanges);
                workbook = appExl.Workbooks.Open(excelpath, Missing.Value, Missing.Value,
                   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value);
                appExl.Visible = true;
                appExl.UserControl = true;
                // //   MessageBox.Show("Remove the Duplicate Meter SlNo From your Excel Sheet", "Conformation", MessageBoxButtons.OK, MessageBoxIcon.Exclamation);

                //}
                // if (exceldemo == false)
                //  {
                excelpath = @"C:\AEWBCS\import\" + datetimestamp + " Correct .xlsx";
                row1 = 2;
                appExl = new Excel.Application();
                workbook = appExl.Workbooks.Add(Missing.Value);
                NwSheet = (Excel.Worksheet)workbook.ActiveSheet;
                NwSheet.Cells[1, 1] = "ConsumerName ";
                NwSheet.Cells[1, 2] = " ConsumerID ";
                NwSheet.Cells[1, 3] = "Location";
                NwSheet.Cells[1, 4] = " MeterserialNo ";
                ((Excel.Range)NwSheet.Cells[1, 1]).EntireRow.Font.Bold = true;
                ((Excel.Range)NwSheet.Cells[1, 1]).EntireRow.Font.Color = Color.Pink;
                ((Excel.Range)NwSheet.Cells[1, 1]).Interior.Color = Color.Green;
                ((Excel.Range)NwSheet.Cells[1, 2]).EntireRow.Font.Bold = true;
                ((Excel.Range)NwSheet.Cells[1, 2]).EntireRow.Font.Color = Color.Pink;
                ((Excel.Range)NwSheet.Cells[1, 2]).Interior.Color = Color.Green;
                ((Excel.Range)NwSheet.Cells[1, 3]).EntireRow.Font.Bold = true;
                ((Excel.Range)NwSheet.Cells[1, 3]).EntireRow.Font.Color = Color.Pink;
                ((Excel.Range)NwSheet.Cells[1, 3]).Interior.Color = Color.Green;
                ((Excel.Range)NwSheet.Cells[1, 4]).EntireRow.Font.Bold = true;
                ((Excel.Range)NwSheet.Cells[1, 4]).EntireRow.Font.Color = Color.Pink;
                ((Excel.Range)NwSheet.Cells[1, 4]).Interior.Color = Color.Green;
                String del = "Delete from UploadTxtfile";
                // c.Open();

                cmd1 = new OleDbCommand(del, c);
                dr1 = cmd1.ExecuteReader();
                foreach (DataRow row in dt11.Rows)
                {
                    if (dt11.Rows.Count == 0)
                    {
                    }
                    connam = row["ConsumerName"].ToString();
                    conid = row["ConsumerID"].ToString();
                    loc = row["Location"].ToString();
                    mtr = row["MeterserialNo"].ToString();
                    int y = mtr.Length;
                    //  if (mtr.Length < 7)
                    //  {
                    //    int zero = mtr.Length;
                    //     mtr = mtr.PadLeft(7, '0');


                    // }
                    //   if (mtr.Length == 7)
                    //   {


                    // dr1.Close();
                    //  c = new OleDbConnection();
                    // c.ConnectionString = BCSConnectionString;
                    //  string Test = "INSERT INTO UploadTxtfile " + "([Unit_No],[Status]) VALUES('" + Unit + "','" + status + "')";
                    string Test = "INSERT INTO consumer_report " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + connam + "','" + conid + "','" + loc + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, c);
                    dr11 = cmd1.ExecuteReader();




                    //int length = duplicate.GetLength(0);
                    //int row1 = 2;
                    //for (int i = 0; i < length; i++)
                    //{
                    NwSheet.Cells[row1, 1] = connam;

                    NwSheet.Cells[row1, 2] = conid;
                    NwSheet.Cells[row1, 3] = loc;

                    NwSheet.Cells[row1, 4] = mtr;

                    ((Excel.Range)NwSheet.Cells[row1, 2]).EntireRow.Font.Bold = true;
                    row1++;
                    connam = "";
                    conid = "";
                    loc = "";
                    mtr = "";
                    ind++;
                    //  }
                    //  int length1 = duplicate.GetLength(0);
                    //   int row11 = row1;
                    //  for (int i = 0; i < length1; i++)
                    //  {
                    //  NwSheet.Cells[row11, 1] = duplicate[i].ToString();
                    //  NwSheet.Cells[row11, 2] = "error1";
                    //   ((Excel.Range)NwSheet.Cells[row11, 2]).EntireRow.Font.Bold = true;
                    //   row11++;
                    //  }
                    //if (exceldemo == true)

                    //    else
                    //    {
                    //        MessageBox.Show("Insert status properly in the Excel Sheet", "conformation", MessageBoxButtons.OKCancel, MessageBoxIcon.Information);

                    //       this.Close();
                    //       MDIParent1 pm = new MDIParent1();
                    //       pm.Show();
                    //       pm.Dispose();
                    //       break;






                    // MessageBox.Show(" FILE INSERTED SUCESSFULLY ");
                }
                //{
                workbook.SaveAs(excelpath, ConflictResolution: Excel.XlSaveConflictResolution.xlLocalSessionChanges);
                workbook = appExl.Workbooks.Open(excelpath, Missing.Value, Missing.Value,
                   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value,
                   Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value, Missing.Value);
                appExl.Visible = true;
                appExl.UserControl = true;
                c.Close();

            }
            catch (Exception o)
            {
                MessageBox.Show("Completed");
            }
        }

        private void Consumer_Details_Load(object sender, EventArgs e)
        {
            if (!System.IO.Directory.Exists("C:\\AEWBCS\\import"))
            {

                System.IO.Directory.CreateDirectory("C:\\AEWBCS\\import");
            }
        }
    }
}

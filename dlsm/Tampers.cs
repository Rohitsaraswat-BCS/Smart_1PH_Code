using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;
using System.Configuration;
using System.Data.OleDb;
using System.IO.Ports;
using System.Threading;
using System.Diagnostics;
using CrystalDecisions.CrystalReports.Engine;
using Excel = Microsoft.Office.Interop.Excel;
using System.Reflection;
using CrystalDecisions.CrystalReports;
using CrystalDecisions.Shared;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Net;
using System.Net.Sockets;

namespace dlsm
{
    public partial class Tampers : Form
    {
        public Tampers()
        {
            InitializeComponent();
        }

        private void checkBox24_CheckedChanged(object sender, EventArgs e)
        {

        }

        private void button1_Click(object sender, EventArgs e)
        {
            checkBox1.Checked = false; checkBox2.Checked = false; checkBox3.Checked = false; checkBox4.Checked = false; checkBox5.Checked = false;
            checkBox6.Checked = false; checkBox7.Checked = false; checkBox8.Checked = false; checkBox9.Checked = false; checkBox10.Checked = false;
            checkBox11.Checked = false; checkBox12.Checked = false; checkBox13.Checked = false; checkBox14.Checked = false; checkBox15.Checked = false;
            checkBox16.Checked = false; checkBox17.Checked = false; checkBox18.Checked = false; checkBox19.Checked = false; checkBox20.Checked = false;
            checkBox21.Checked = false; checkBox22.Checked = false; checkBox23.Checked = false; checkBox24.Checked = false; checkBox25.Checked = false;
            checkBox26.Checked = false; checkBox27.Checked = false; checkBox28.Checked = false; checkBox29.Checked = false; checkBox30.Checked = false;
            checkBox31.Checked = false; checkBox32.Checked = false; checkBox33.Checked = false; checkBox34.Checked = false; checkBox35.Checked = false; checkBox36.Checked = false;
            textBox1.Text = ""; textBox2.Text = ""; textBox3.Text = ""; textBox4.Text = ""; textBox5.Text = "";
            textBox6.Text = ""; textBox7.Text = ""; textBox8.Text = ""; textBox9.Text = ""; textBox10.Text = "";
            textBox11.Text = ""; textBox12.Text = ""; textBox13.Text = ""; textBox14.Text = ""; textBox15.Text = "";
            textBox16.Text = ""; textBox17.Text = ""; textBox18.Text = ""; textBox19.Text = ""; textBox20.Text = "";
            textBox21.Text = ""; textBox22.Text = ""; textBox23.Text = ""; textBox24.Text = ""; textBox25.Text = "";
            textBox26.Text = ""; textBox27.Text = ""; textBox28.Text = ""; textBox29.Text = ""; textBox30.Text = "";
            textBox31.Text = ""; textBox32.Text = ""; textBox33.Text = ""; textBox34.Text = ""; textBox35.Text = ""; textBox36.Text = "";
        
        }
        public void InsertDataIntoExcel(string setting, string value, string settime)
        {
            try
            {
                using (OleDbConnection con = new OleDbConnection("provider=Microsoft.Jet.OLEDB.4.0;Data Source='" + ExcelFilePath + "';Extended Properties=Excel 8.0;"))
                {
                    OleDbCommand cmd = new OleDbCommand
                    {
                        CommandType = CommandType.Text,
                        Connection = con,
                        CommandText = "insert into [Sheet1$] values(@EventType,@EventStatus,@EventDateTime)"
                    };
                    cmd.Parameters.Add("@EventType", OleDbType.LongVarChar).Value = setting;
                    cmd.Parameters.Add("@EventStatus", OleDbType.LongVarChar).Value = value;
                    cmd.Parameters.Add("@EventDateTime", OleDbType.LongVarChar).Value = settime;


                    con.Open();
                    cmd.ExecuteNonQuery();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString(), "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if(checkBox1.Checked)
            {
                textBox1.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox1.Text, label1.Text, textBox1.Text);
                }
            }
           
        }
        bool usertest;
        string ExcelFilePath;
        private void Tampers_Load(object sender, EventArgs e)
        {
            if (File.Exists(@"C:\AEWBCS\Smart_BCS\1PH\test.txt"))
            {
                if (!File.Exists(@"C:\AEWBCS\Smart_BCS\1PH\tampersheet.xls"))
                {
                if (!Directory.Exists(@"C:\AEWBCS\Smart_BCS\1PH"))
                    Directory.CreateDirectory(@"C:\AEWBCS\Smart_BCS\1PH");
                Excel.Application xlApp = new Excel.Application();

                if (xlApp == null)
                {
                    MessageBox.Show("Excel is not properly installed", "Error", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                string filename = DateTime.Now.ToString();
                filename = "tampersheet";
                ExcelFilePath = @"C:\AEWBCS\Smart_BCS\1PH\" + filename + ".xls";
                if (!File.Exists(ExcelFilePath))
                {
                    Excel.Workbook xlWorkBook;
                    Excel.Worksheet xlWorkSheet;
                    object misValue = System.Reflection.Missing.Value;

                    xlWorkBook = xlApp.Workbooks.Add(misValue);
                    xlWorkSheet = (Excel.Worksheet)xlWorkBook.Worksheets.get_Item(1);

                    xlWorkSheet.Cells[1, 1] = "CREATED DATETIME";
                    xlWorkSheet.Cells[1, 2] = DateTime.Now; ;
                    xlWorkSheet.Cells[1, 3] = "";



                    xlWorkSheet.Cells[2, 1] = "EventType";
                    xlWorkSheet.Cells[2, 2] = "EventStatus";
                    xlWorkSheet.Cells[2, 3] = "EventDateTime";





                    xlWorkSheet.Cells[3, 1] = "";
                    xlWorkSheet.Cells[3, 2] = "";
                    xlWorkSheet.Cells[3, 3] = "";


                    ((Excel.Range)xlWorkSheet.Cells[3, 1]).EntireRow.Font.Bold = true;
                   // ((Excel.Range)xlWorkSheet.Cells[3, 1]).Interior.Color = Color.Green;
                    ((Excel.Range)xlWorkSheet.Cells[3, 2]).EntireRow.Font.Bold = true;
                  //  ((Excel.Range)xlWorkSheet.Cells[3, 2]).Interior.Color = Color.Green;
                    ((Excel.Range)xlWorkSheet.Cells[3, 3]).EntireRow.Font.Bold = true;
                  //  ((Excel.Range)xlWorkSheet.Cells[3, 3]).Interior.Color = Color.Green;




                    ((Excel.Range)xlWorkSheet.Cells[2, 1]).EntireRow.Font.Bold = true;
                    ((Excel.Range)xlWorkSheet.Cells[2, 1]).Interior.Color = Color.Cyan;
                    ((Excel.Range)xlWorkSheet.Cells[2, 2]).EntireRow.Font.Bold = true;
                    ((Excel.Range)xlWorkSheet.Cells[2, 2]).Interior.Color = Color.Cyan;
                    ((Excel.Range)xlWorkSheet.Cells[2, 3]).EntireRow.Font.Bold = true;
                    ((Excel.Range)xlWorkSheet.Cells[2, 3]).Interior.Color = Color.Cyan;



                    ((Excel.Range)xlWorkSheet.Cells[1, 1]).EntireRow.Font.Bold = true;
                    ((Excel.Range)xlWorkSheet.Cells[1, 1]).Interior.Color = Color.Gray;
                    ((Excel.Range)xlWorkSheet.Cells[1, 2]).EntireRow.Font.Bold = true;
                    ((Excel.Range)xlWorkSheet.Cells[1, 2]).Interior.Color = Color.Gray;
                    ((Excel.Range)xlWorkSheet.Cells[1, 3]).EntireRow.Font.Bold = true;
                    ((Excel.Range)xlWorkSheet.Cells[1, 3]).Interior.Color = Color.Gray;




                    xlWorkSheet.Columns[1].ColumnWidth = 40;
                    xlWorkSheet.Columns[2].ColumnWidth = 40;
                    xlWorkSheet.Columns[3].ColumnWidth = 40;


                    xlWorkBook.SaveAs(@"C:\AEWBCS\Smart_BCS\1PH\" + filename + ".xls", Excel.XlFileFormat.xlWorkbookNormal, misValue, misValue, misValue, misValue, Excel.XlSaveAsAccessMode.xlExclusive, misValue, misValue, misValue, misValue, misValue);
                    xlWorkBook.Close(true, misValue, misValue);
                    xlApp.Quit();

                    Marshal.ReleaseComObject(xlWorkSheet);
                    Marshal.ReleaseComObject(xlWorkBook);
                    Marshal.ReleaseComObject(xlApp);
                }
            }
                usertest = true;

            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (File.Exists(@"C:\AEWBCS\Smart_BCS\1PH\tampersheet.xls"))
            {
                File.Delete(@"C:\AEWBCS\Smart_BCS\1PH\tampersheet.xls");
            }
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox2.Checked)
            {
                textBox2.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox2.Text, label2.Text, textBox2.Text);
                }
            }
           
        }

        private void checkBox3_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox3.Checked)
            {
                textBox3.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox3.Text, label3.Text, textBox3.Text);
                }
            }
          
        }

        private void checkBox4_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox4.Checked)
            {
                textBox4.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox4.Text, label8.Text, textBox4.Text);
                }
            }
            
        }

        private void checkBox5_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox5.Checked)
            {
                textBox5.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox5.Text, label4.Text, textBox5.Text);
                }
            }
            
        }

        private void checkBox6_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox6.Checked)
            {
                textBox6.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox6.Text, label9.Text, textBox6.Text);
                }
            }
           
        }

        private void checkBox7_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox7.Checked)
            {
                textBox7.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox7.Text, label5.Text, textBox7.Text);
                }
            }
           
        }

        private void checkBox8_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox8.Checked)
            {
                textBox8.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");

                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox8.Text, label10.Text, textBox8.Text);
                }
            }
            
        }

        private void checkBox9_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox9.Checked)
            {
                textBox9.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox9.Text, label6.Text, textBox9.Text);
                }
            
            }
            
        }

        private void checkBox10_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox10.Checked)
            {
                textBox10.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox10.Text, label11.Text, textBox10.Text);
                }
            
            }
           
        }

        private void checkBox11_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox11.Checked)
            {
                textBox11.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");

                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox11.Text, label12.Text, textBox11.Text);
                }
            
            }
           
        }

        private void checkBox12_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox12.Checked)
            {
                textBox12.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");

                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox12.Text, label26.Text, textBox12.Text);
                }
            
            }
            
        }

        private void checkBox13_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox13.Checked)
            {
                textBox13.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");

                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox13.Text, label13.Text, textBox13.Text);
                }
            }
            
        }

        private void checkBox14_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox14.Checked)
            {
                textBox14.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox14.Text, label27.Text, textBox14.Text);
                }
            
            }
           
        }

        private void checkBox15_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox15.Checked)
            {
                textBox15.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");

                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox15.Text, label14.Text, textBox15.Text);
                }
            }
          
        }

        private void checkBox16_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox16.Checked)
            {
                textBox16.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox16.Text, label28.Text, textBox16.Text);
                }
            
            }
            
        }

        private void checkBox33_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox33.Checked)
            {
                textBox33.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox33.Text, label22.Text, textBox33.Text);
                }
            }
            
        }

        private void checkBox34_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox34.Checked)
            {
                textBox34.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox34.Text, label36.Text, textBox34.Text);
                }
            }
           
        }

        private void checkBox36_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox36.Checked)
            {
                textBox36.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox36.Text, label25.Text, textBox36.Text);
                }
            }
            
        }

        private void checkBox35_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox35.Checked)
            {
                textBox35.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox35.Text, label23.Text, textBox35.Text);
                }
            }
           
        }

        private void checkBox32_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox32.Checked)
            {
                textBox32.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox32.Text, label35.Text, textBox32.Text);
                }
            }
           
        }

        private void checkBox31_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox31.Checked)
            {
                textBox31.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox31.Text, label21.Text, textBox31.Text);
                }
            }
           
        }

        private void checkBox30_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox30.Checked)
            {
                textBox30.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox30.Text, label34.Text, textBox30.Text);
                }
            }
            
        }

        private void checkBox29_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox29.Checked)
            {
                textBox29.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox29.Text, label20.Text, textBox29.Text);
                }
            }
           
        }

        private void checkBox28_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox28.Checked)
            {
                textBox28.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox28.Text, label33.Text, textBox28.Text);
                }
            }
           
        }

        private void checkBox27_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox27.Checked)
            {
                textBox27.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox27.Text, label24.Text, textBox27.Text);
                }
            }
          
        }

        private void checkBox26_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox26.Checked)
            {
                textBox26.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox26.Text, label32.Text, textBox26.Text);
                }
            }
          
        }

        private void checkBox25_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox25.Checked)
            {
                textBox25.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox25.Text, label19.Text, textBox25.Text);
                }
            }
         
        }

        private void checkBox24_CheckedChanged_1(object sender, EventArgs e)
        {
            if (checkBox24.Checked)
            {
                textBox24.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox24.Text, label37.Text, textBox24.Text);
                }
            }
           
        }

        private void checkBox23_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox23.Checked)
            {
                textBox23.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox23.Text, label18.Text, textBox23.Text);
                }
            }
           
        }

        private void checkBox22_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox22.Checked)
            {
                textBox22.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox22.Text, label31.Text, textBox22.Text);
                }
            }
           
        }

        private void checkBox21_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox21.Checked)
            {
                textBox21.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox21.Text, label17.Text, textBox21.Text);
                }
            }
           
        }

        private void checkBox20_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox20.Checked)
            {
                textBox20.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox20.Text, label30.Text, textBox20.Text);
                }
            }
          
        }

        private void checkBox19_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox19.Checked)
            {
                textBox19.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox19.Text, label16.Text, textBox19.Text);
                }
            }
           
        }

        private void checkBox18_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox18.Checked)
            {
                textBox18.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox18.Text, label29.Text, textBox18.Text);
                }
            }
           
        }

        private void checkBox17_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox17.Checked)
            {
                textBox17.Text = DateTime.Now.ToString("dd-MM-yy HH:mm:ss");
                if (usertest == true)
                {

                    InsertDataIntoExcel(checkBox17.Text, label15.Text, textBox17.Text);
                }
            }
           
        }
    }
}

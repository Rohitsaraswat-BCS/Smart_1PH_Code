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
using System.Configuration;

namespace dlsm
{
    public partial class Meter_Analyser : Form
    {
        public Meter_Analyser()
        {
            InitializeComponent();
        }
        string reporttype = "";
        string tampertype = "";
        private void radioButton1_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton1.Checked == true)
            {
                radioButton2.Checked = false;
                radioButton3.Checked = false;
                radioButton4.Checked = false;
                radioButton5.Checked = false;
                label2.Visible = false;
                comboBox1.Visible = false;
                reporttype = "Instantaneous Profile";
                tampertype = "";
            }

            
        }

        private void radioButton2_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton2.Checked == true)
            {
                radioButton1.Checked = false;
                radioButton3.Checked = false;
                radioButton4.Checked = false;
                radioButton5.Checked = false;
                label2.Visible = false;
                comboBox1.Visible = false;

                reporttype = "Billing Profile";
                tampertype = "";
            }
        }

        private void radioButton3_CheckedChanged(object sender, EventArgs e)
        {
            if (radioButton3.Checked == true)
            {
                radioButton2.Checked = false;
                radioButton1.Checked = false;
                radioButton4.Checked = false;
                radioButton5.Checked = false;

                label2.Visible = true;
                comboBox1.Visible = true;

                comboBox1.Items.Clear();
                comboBox1.Items.Add("Voltage Tamper Profile");
                comboBox1.Items.Add("Current Tamper Profile");
                comboBox1.Items.Add("Other Tamper Profile");
                comboBox1.Items.Add("Power Failure");
                comboBox1.Items.Add("Transaction Event");

                // reporttype = "Tamper";
                // tampertype = "Tamper";
               // reporttype = comboBox1.SelectedText;
            }
            else
            {
                comboBox1.Items.Clear();
            }
        }
       // string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        OleDbConnection con;
        OleDbCommand cmd;
        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox2.SelectedIndex == 1)
            {
                dateTimePicker1.Visible = true;
                label4.Visible = true;
                button2.Visible = true;
            }
            else
            {
                dateTimePicker1.Visible = false;
                label4.Visible = false;
                button2.Visible = false;
                con = new OleDbConnection(ConnectionString);
                con.Open();
                string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                DataTable dt = new DataTable();
                OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                da.Fill(dt);
                dataGridView1.DataSource = dt;
                TreeNode tNode;


                con.Close();
            }
        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {
            

        }
        DataGridViewCheckBoxCell ch1 = new DataGridViewCheckBoxCell();
        DataTable dt1 = new DataTable();
        bool enter = true;
        private void dataGridView1_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {
            OleDbConnection con = new OleDbConnection(ConnectionString);

            con.Open();
            string[] masterarr = new string[0];
           
            ch1 = (DataGridViewCheckBoxCell)dataGridView1.Rows[dataGridView1.CurrentRow.Index].Cells[0];
            if (ch1.Value == null)
                ch1.Value = false;
            switch (ch1.Value.ToString())
            {
                case "True":
                    ch1.Value = false;

                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView1.Rows[e.RowIndex].Cells["Select"].Value);
                    }
                    // ind = e.RowIndex;
                    string unselect = dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString();
                    dataGridView2.SelectionMode = DataGridViewSelectionMode.FullRowSelect;


                    if (e.ColumnIndex == 0)
                    {
                        for (int i = 0; i < dataGridView2.Rows.Count; i++)
                        {
                            if (dataGridView2.Rows[i].Cells[0].Value.ToString() == unselect)
                            {

                                dataGridView2.Rows.Remove(dataGridView2.Rows[i]);
                                i--;
                            }

                        }
                    }
                    break;
                case "False":
                    ch1.Value = true;
                    if (e.ColumnIndex == 0 && e.RowIndex != -1)
                    {
                        int producrID = Convert.ToInt32(dataGridView1.Rows[e.RowIndex].Cells["Select"].Value);
                    }
               
                    if (dataGridView2.Rows.Count != 0)
                    {
                        for (int r = 0; r < dataGridView2.Rows.Count; r++)//****************************
                        {
                            if ((dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() == dataGridView2.Rows[r].Cells[0].Value.ToString()) && dataGridView1.Rows[e.RowIndex].Cells[2].Value.ToString() == dataGridView2.Rows[r].Cells[1].Value.ToString())//******************
                            {
                                MessageBox.Show(" Already in List ");
                                enter = false;
                                break;
                            }
                            else
                            {
                                

                            }
                        }
                    }
                    else
                    {

                        OleDbDataAdapter da = new OleDbDataAdapter("select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [MeterSerialNo] = '" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "'and [Real Time Clock (Date and Time)] = ('" + dataGridView1.Rows[e.RowIndex].Cells[2].Value.ToString() + "')", con);
                        da.Fill(dt1);
                        enter = false;
                    }
                    if (dataGridView2.Rows.Count <2 && enter == true)
                    {
                        int indd = 1;
                        OleDbDataAdapter da = new OleDbDataAdapter("select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [MeterSerialNo] = '" + dataGridView1.Rows[e.RowIndex].Cells[1].Value.ToString() + "'and [Real Time Clock (Date and Time)] = ('" + dataGridView1.Rows[e.RowIndex].Cells[2].Value.ToString() + "')", con);
                        da.Fill(dt1);
                    }

                    if (dataGridView2.Rows.Count < 2)
                    {

                        dataGridView2.DataSource = dt1;
                        con.Close();
                        enter = true;
                    }
                    else
                    {
                        MessageBox.Show("Only 2 meters can be added");
                    }



                    break;
            }
        }
        bool datagrid_value;
        private void button1_Click(object sender, EventArgs e)
        {
            for (int test1 = 0; test1 < dataGridView2.RowCount; test1++)
            {
                dataGridView2.Rows.RemoveAt(test1);
                test1--;
            }
            foreach (DataGridViewRow dr in dataGridView1.Rows)
            {
                dr.Cells[0].Value = false;
                datagrid_value = false;
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            con = new OleDbConnection(ConnectionString);
            con.Open();
            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [Date] = '" + dateTimePicker1.Value.ToShortDateString() + "'";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            dataGridView1.DataSource = dt;
            TreeNode tNode;
            con.Close();
            if (dt.Rows.Count < 1)
            {
                MessageBox.Show("There is no meter in");
            }
        }
        string[] meters = new string[0];
        private void button3_Click(object sender, EventArgs e)
        {
            meters = new string[0];
            //if (radioButton1.Checked)
            //{
            //    reporttype = comboBox1.SelectedItem.ToString();
            //    reporttype = radioButton1.Text;
            //}
            //if (radioButton2.Checked)
            //{
            //    reporttype = comboBox1.SelectedItem.ToString();
            //    reporttype = radioButton2.Text;
            //}
            if (radioButton3.Checked)
            {
                reporttype = comboBox1.SelectedItem.ToString();
            }
            if (radioButton4.Checked)
            {
                reporttype = comboBox1.SelectedItem.ToString();
            }
            if (radioButton5.Checked)
            {
                reporttype = comboBox1.SelectedItem.ToString();
            }
            if (dataGridView2.RowCount ==2)
            {
            for (int i = 0; i < dataGridView2.RowCount; i++)
            {
                Array.Resize(ref meters, meters.Length + 1);
                meters[meters.Length - 1] = dataGridView2.Rows[i].Cells[0].Value.ToString() + " " + dataGridView2.Rows[i].Cells[1].Value.ToString();
            }
            if (meters.Length == 2)
            {
                Compare newMDIChild = new Compare(meters, reporttype);
                // newMDIChild.MdiParent = this;
                newMDIChild.Show();
            }
            else
            {
                MessageBox.Show("plz Select 2 meters!!!!");

               

            }
        }
            else
            {
                MessageBox.Show("plz Select 2 meters!!!!");
                comboBox1.SelectedText = "";
            }
            
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            tampertype = comboBox1.SelectedText;
        }

        private void button4_Click(object sender, EventArgs e)
        {
            for (int test1 = 0; test1 < dataGridView2.RowCount; test1++)
            {
                dataGridView2.Rows.RemoveAt(test1);
                test1--;
            }
            for (int test1 = 0; test1 < dataGridView1.RowCount; test1++)
            {
                dataGridView1.Rows.RemoveAt(test1);
                test1--;
            }
        }

        private void Meter_Analyser_Load(object sender, EventArgs e)
        {
           
        }

        private void dataGridView2_CellContentClick(object sender, DataGridViewCellEventArgs e)
        {

        }

        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void radioButton5_CheckedChanged(object sender, EventArgs e)
        {
            radioButton2.Checked = false;
            radioButton1.Checked = false;
            radioButton3.Checked = false;
            radioButton4.Checked = false;
          //  radioButton5.Checked = true;
            comboBox1.Visible = true;
            label2.Visible = true;

            comboBox1.Items.Clear();
            comboBox1.Items.Add("Block Load Profile");
            comboBox1.Items.Add("Load Surevy Derived Report");
            comboBox1.Items.Add("Load Surevy Energy Report");
            comboBox1.Items.Add("Load Surevy VI Report");
         //   reporttype = "Tamper";
         //   tampertype = "Tamper";
           // reporttype = comboBox1.SelectedText;
        }

        private void radioButton4_CheckedChanged(object sender, EventArgs e)
        {

            if (radioButton4.Checked == true)
            {
                radioButton1.Checked = false;
                radioButton2.Checked = false;
                radioButton3.Checked = false;
                radioButton5.Checked = false;
                label2.Visible = true;
                comboBox1.Visible = true;


                comboBox1.Items.Clear();
                comboBox1.Items.Add("Daily Load Profile");
                comboBox1.Items.Add("Daily Load Profile(Consumption)");
                comboBox1.Items.Add("Daily Load Derived Report");

                // reporttype = "Tamper";
                //  tampertype = "Tamper";
              //  reporttype = comboBox1.SelectedText;
            }
            else
            {
                comboBox1.Items.Clear();
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }
    }
}

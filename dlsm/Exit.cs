using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Globalization;
using System.Configuration;
using System.Diagnostics;
using System.Data.OleDb;
using System.Reflection;
using System.IO;

namespace dlsm
{
    public partial class Exit : Form
    {
        public Exit()
        {
            InitializeComponent();
        }
        OleDbConnection con;
        OleDbCommand cmd;
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        private void button1_Click(object sender, EventArgs e)
        {
            if (comboBox1.SelectedIndex != -1)
            {
                con = new OleDbConnection(ConnectionString);
                con.Open();

                string IndexValue1 = "Select * from Security where [BoardName]='" + comboBox1.SelectedItem + "'";

                OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
                DataTable tempdtt11 = new DataTable();
                tempdaa11.Fill(tempdtt11);
              MDIParent1.lls = tempdtt11.Rows[0]["LLS"].ToString();
              MDIParent1.ekak = tempdtt11.Rows[0]["EK/AK"].ToString();
              MDIParent1.hls = tempdtt11.Rows[0]["HLS"].ToString();
                con.Close();
                Login_Page.boardname = comboBox1.SelectedItem.ToString();
                MDIParent1 FrmRead = new MDIParent1(comboBox1.SelectedItem.ToString());
                FrmRead.Show();
                this.Close();
                //MdiParent.Text = "MDI_" + boardd; ;
              // MDIParent1.ActiveForm.= "MDI  " + Login_Page.bcsversion + "  _ " + comboBox1.SelectedItem;
               
            }
            else
            {
                MessageBox.Show("Plz Select the board!!!!!", "Message", MessageBoxButtons.OK, MessageBoxIcon.Information);

            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            this.Dispose();
            Application.Exit();
            
        }

        private void Exit_Load(object sender, EventArgs e)
        {
            comboBox1.Items.Clear();
            for(int i =0;i<Login_Page.BoardList.Length;i++)
            {
                comboBox1.Items.Add(Login_Page.BoardList[i]);
            }
            if (comboBox1.Items.Contains("ADMIN"))
            {
                comboBox1.Items.Remove("ADMIN");
            }

        }
    }
}

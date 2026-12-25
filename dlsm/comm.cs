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
using System.Threading;
using System.Diagnostics;
using System.Globalization;
using System.Data.SqlClient;
using System.Data;

namespace dlsm
{
    public partial class comm : Form
    {
        public comm()
        {
            InitializeComponent();
        }

       // SqlConnection con = new SqlConnection("Data Source=.\\SQLExpress;Initial Catalog=databasesdb;Integrated Security=True;Pooling=False");
        string ConnectionString = "Data Source=AEWPL24;Initial Catalog=DLSMBASE;Integrated Security=True;Pooling=False";
        SqlConnection con;
        SqlCommand cmd;
        private void button1_Click(object sender, EventArgs e)
        {

           

            //DLSM_GUI cP1 = new DLSM_GUI();
            //cP1.Show();
            string nTitle = comboBox1.SelectedItem.ToString();
           // string nText = textBox2.Text;
            string gg = "";
            DLSM_GUI_1PH frm = new DLSM_GUI_1PH(gg);
            frm.Show();
            this.Hide();
        }
        string[] formports = new string[0];
        public void PassValue(string strValue)
        {
            label1.Text = strValue;
        }
        private void comm_Load(object sender, EventArgs e)
        {
            string rt = "121E";
              Int32 dt = (Convert.ToInt32(rt, 16));

            comboBox3.Text="8";
            comboBox4.Text = "NONE";
            comboBox2.Text = "9600";
            comboBox5.Text = "1";
            string[] ports = SerialPort.GetPortNames();
            //  string[] formports = SerialPort.GetPortNames();
            foreach (string port in ports)
            {
                Array.Resize(ref formports, formports.Length + 1);
                formports[formports.Length - 1] = port;

                comboBox1.Items.Add(port);


            }
           // comboBox1.Text = comboBox1.Items[0].ToString();
            //con = new SqlConnection(ConnectionString);
            //con.Open();
            //string g = "Select com from port";
            //cmd = new SqlCommand(g, con);
            //string val = cmd.ExecuteScalar().ToString();
            //if (val == null)
            //{
            //    comboBox1.Text = comboBox1.Items[0].ToString();
            //}
            //else
            //{
            //    comboBox1.Text = val;
            //}

        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            serialPort1.PortName = comboBox1.SelectedItem.ToString();
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            serialPort1.BaudRate = int.Parse(comboBox2.SelectedItem.ToString());
        }
    }
}

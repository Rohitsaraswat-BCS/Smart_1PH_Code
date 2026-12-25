using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Reflection;
using System.IO;
using System.Configuration;

namespace dlsm
{
    public partial class Changepassword : Form
    {
        public Changepassword()
        {
            InitializeComponent();
        }

        private void textBox3_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox4_TextChanged(object sender, EventArgs e)
        {

        }
      //  string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Smart_BCS\\ESSEL\\Terra_V1.0.5\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        private void button2_Click(object sender, EventArgs e)
        {
            try
            {
            string Pswd = "";
            if (TxtPass.Text.Trim() == string.Empty)
            {
                MessageBox.Show("Did you forget your password? Please type your password again.", "ERROR !!", MessageBoxButtons.OK, MessageBoxIcon.Error);
                TxtPass.Clear();
                textBox1.Clear();
                textBox2.Clear();
                TxtPass.Focus();
            }
            else if (textBox1.Text != string.Empty && textBox1.Text == textBox2.Text)
            {
                OleDbConnection cn = new OleDbConnection(ConnectionString);
                string sql = string.Empty;
                if (cn.State == ConnectionState.Closed)
                    cn.Open();

                OleDbCommand cmd;
                sql = "Select [Password] from Login where [UserName] = '" + TxtUser.Text + "'";
                cmd = new OleDbCommand(sql, cn);
                Pswd = Convert.ToString(cmd.ExecuteScalar());
                cn.Close();
                if (Pswd != TxtPass.Text)
                {
                    MessageBox.Show("Invalid Password for User. Please Try Again.", "ERROR !!", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    TxtPass.Clear();
                    textBox1.Clear();
                    textBox2.Clear();
                    TxtPass.Focus();
                }
                else
                {
                    if (cn.State == ConnectionState.Closed)
                        cn.Open();
                    sql = "Update Login set [Password] = '" + textBox1.Text + "'  where [UserName] = '" + TxtUser.Text + "'";
                    cmd = new OleDbCommand(sql, cn);
                    cmd.ExecuteScalar();
                    cn.Close();
                    MessageBox.Show("Password has been changed successfully.","Success!!", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    this.Close();
                }
            }
            else if (textBox1.Text == string.Empty)
            {
                MessageBox.Show("New Password cannot be blank. Try again!", "ERROR !!", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else
            {
                MessageBox.Show("Retype your new password again!", "ERROR !!", MessageBoxButtons.OK, MessageBoxIcon.Error);
                textBox2.Clear();
                textBox2.Focus();
            }
            //TxtPass.Text = string.Empty;
            }
            catch (Exception o)
            {
                MessageBox.Show(o.Message);
            }
        }

        private void Changepassword_Load(object sender, EventArgs e)
        {

        }
    }
}

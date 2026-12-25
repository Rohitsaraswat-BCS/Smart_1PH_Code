using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.Data.OleDb;
using System.Configuration;
using System.Security.Cryptography;
using System.Management;
using System.Net.NetworkInformation;
using System.Windows.Forms;
using System.IO;

namespace dlsm
{
    public partial class Board : Form
    {
        public Board()
        {
            InitializeComponent();
        }
        public string Decrypt(string encrypted)
        {
            //validuser = false;
            byte[] encbytes = Convert.FromBase64String(encrypted);
            AesCryptoServiceProvider encdec = new AesCryptoServiceProvider();
            encdec.BlockSize = 128;
            encdec.KeySize = 256;
            encdec.Key = ASCIIEncoding.ASCII.GetBytes(Key);
            encdec.IV = ASCIIEncoding.ASCII.GetBytes(IV);
            encdec.Padding = PaddingMode.PKCS7;
            encdec.Mode = CipherMode.CBC;
            try
            {
                ICryptoTransform icrypt = encdec.CreateDecryptor(encdec.Key, encdec.IV);
                byte[] dec = icrypt.TransformFinalBlock(encbytes, 0, encbytes.Length);
                icrypt.Dispose();
               // validuser = true;
                return ASCIIEncoding.ASCII.GetString(dec);
            }
            catch (Exception o)
            {
                byte[] dec = new byte[0];

              //  validuser = false;
                return ASCIIEncoding.ASCII.GetString(dec);
            }
        }
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        private void button2_Click(object sender, EventArgs e)
        {
            //textBox1.Clear(); textBox2.Clear(); textBox3.Clear();
            //textBox5.Clear(); textBox4.Clear();
            if (textBox1.Text == "AEWSERVER"&&comboBox1.SelectedItem.ToString()!="Other")
            {
                textBox2.Text = comboBox1.SelectedItem.ToString();
                con = new OleDbConnection(ConnectionString);

                con.Open();
                string sql = "DELETE FROM Security WHERE [BoardName] = @BoardName";

                using (OleDbCommand cmd = new OleDbCommand(sql, con))
                {
                    // Add parameter to avoid SQL injection
                    cmd.Parameters.AddWithValue("@BoardName", textBox2.Text.Trim());
                    cmd.ExecuteNonQuery(); // Use ExecuteNonQuery for DELETE
                }
                con.Close();
                string filePath = @"C:\AEWBCS\Smart_BCS\1PH\Board.txt";
                string tempFilePath = @"C:\AEWBCS\Smart_BCS\1PH\Board_temp.txt";
                if (File.Exists(filePath))
                {
                    var lines = File.ReadAllLines(filePath);
                    var filteredLines = lines
                        .Where(line =>
                        {
                            if (!string.IsNullOrWhiteSpace(line))
                            {
                                string decryptedLine = Decrypt(line); // Decrypt the line
                                string[] parts = decryptedLine.Split('#').Select(p => p.Trim()).ToArray();
                                if (parts.Length >= 4)
                                {
                                    string boardName = parts[0];
                                    return !boardName.Equals(textBox2.Text, StringComparison.OrdinalIgnoreCase); // Keep lines that don't match
                                }
                            }
                            return true; // Keep malformed or empty lines
                        })
                        .ToArray();

                    // Rewrite the file with filtered lines
                    File.WriteAllLines(tempFilePath, filteredLines);

                    // Replace the original file with the updated file
                    File.Delete(filePath);
                    File.Move(tempFilePath, filePath);
                }
                textBox1.Clear(); textBox2.Clear(); textBox3.Clear();
                textBox5.Clear(); textBox4.Clear();
                boardss();
                MessageBox.Show("Board Delete Sucessfully.....");
            }
            else
            {
                MessageBox.Show("Wrong Password Plz Try with Right Password");
            }
        }
        public static int selboard = -1;
        public static string IV = "ALLIEDSIDDHANT12";
        public static string Key = "123edfgthyujkiolpo0987yhnbgfvcaa";
        public string Encrypt(string decrypted)
        {
            //  decrypted = "BEFA3155CA87063D6F7110FBE24D793B3B77D8516EC90383418E7F";
            byte[] textbytes = ASCIIEncoding.ASCII.GetBytes(decrypted);
            AesCryptoServiceProvider encdec = new AesCryptoServiceProvider();
            encdec.BlockSize = 128;
            //encdec.KeySize = 256;
            encdec.KeySize = 128;
            encdec.Key = ASCIIEncoding.ASCII.GetBytes(Key);
            encdec.IV = ASCIIEncoding.ASCII.GetBytes(IV);
            encdec.Padding = PaddingMode.PKCS7;
            encdec.Mode = CipherMode.CBC;

            ICryptoTransform icrypt = encdec.CreateEncryptor(encdec.Key, encdec.IV);
            byte[] enc = icrypt.TransformFinalBlock(textbytes, 0, textbytes.Length);
            icrypt.Dispose();
            return Convert.ToBase64String(enc);
        }
        OleDbConnection con;
        OleDbCommand cmd;
        private void button1_Click(object sender, EventArgs e)
        {
            if (textBox1.Text == "AEWSERVER"&&comboBox1.SelectedItem.ToString()=="Other")
            {
                con = new OleDbConnection(ConnectionString);
                con.Open();
                string IndexValue = "INSERT INTO Security ([BoardName],[LLS],[HLS],[EK/AK]) VALUES('" + textBox2.Text + "','" + textBox3.Text + "','" + textBox5.Text + "','" + textBox4.Text + "')";
                cmd = new OleDbCommand(IndexValue, con);
                cmd.ExecuteReader();
                con.Close();
                string df = textBox2.Text + "#" + textBox3.Text + "#" + textBox5.Text + "#" + textBox4.Text;
                string encusr = Encrypt(df);
                if (!File.Exists(@"C:\AEWBCS\Smart_BCS\1PH\Board.txt"))
                {
                    using (FileStream fss = new FileStream(@"C:\AEWBCS\Smart_BCS\1PH\Board.txt", FileMode.OpenOrCreate))
                    {
                        StreamWriter sw = new StreamWriter(fss);
                        sw.WriteLine(encusr.ToString());
                        sw.Close();
                    }

                }
                else
                {
                    using (StreamWriter sw = new StreamWriter(@"C:\AEWBCS\Smart_BCS\1PH\Board.txt", true)) // 'true' enables append mode
                    {
                        sw.WriteLine(encusr.ToString());
                    }
                }
                textBox1.Clear(); textBox2.Clear(); textBox3.Clear();
                textBox5.Clear(); textBox4.Clear();
                boardss();
                MessageBox.Show("Board Created Sucessfully.....");

            }
            else
            {
                MessageBox.Show("Wrong Password Plz Try with Right Password");
            }
        }

        private void button3_Click(object sender, EventArgs e)
        {
            if (textBox1.Text == "AEWSERVER"&&comboBox1.SelectedItem.ToString()!="Other")
            {
                textBox2.Text = comboBox1.SelectedItem.ToString();
                con = new OleDbConnection(ConnectionString);

                con.Open();
                string sql = "UPDATE  Security SET [LLS] =('" + textBox3.Text + "'),[HLS] =('" + textBox5.Text + "'),[EK/AK] =('" + textBox4.Text + "') WHERE [BoardName]=('" + textBox2.Text + "')";

                cmd = new OleDbCommand(sql, con);
                cmd.ExecuteReader();
                con.Close();
                textBox1.Clear(); textBox2.Clear(); textBox3.Clear();
                textBox5.Clear(); textBox4.Clear();
                boardss();
                MessageBox.Show("Board Updated Sucessfully.....");
            }
            else
            {
                MessageBox.Show("Wrong Password Plz Try with Right Password");
            }
        }
        public void boardss()
        {
            comboBox1.Items.Clear();
            con = new OleDbConnection(ConnectionString);
            con.Open();
            string IndexValue1 = "Select (BoardName) from Security";

            OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
            DataTable tempdtt11 = new DataTable();
            tempdaa11.Fill(tempdtt11);
            foreach (DataRow row in tempdtt11.Rows)
            {
                comboBox1.Items.Add(row["BoardName"].ToString());
            }
            int index = comboBox1.Items.IndexOf("Admin");
            if (index != -1)
            {

            }
            else
            {
                comboBox1.Items.Add("Admin");
            }
            comboBox1.Items.Add("Other");
            con.Close();
        }
        private void Board_Load(object sender, EventArgs e)
        {
            boardss();
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            if(comboBox1.SelectedItem.ToString()!="Other")
            {
                textBox2.Text = comboBox1.SelectedItem.ToString();
            }
        }
    }
}

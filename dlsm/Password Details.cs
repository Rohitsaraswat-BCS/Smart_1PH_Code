using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO;


namespace dlsm
{
    public partial class Password_Details : Form
    {
        public Password_Details()
        {
            InitializeComponent();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            Hide();
            PUSH_EVENT gg = new PUSH_EVENT(textBox2.Text,Convert.ToInt32(textBox1.Text));
            int height = Screen.PrimaryScreen.Bounds.Height;
            int width = Screen.PrimaryScreen.Bounds.Width;
            gg.Width = width;
            gg.Height = height;
            gg.Show();
        }

        private void Password_Details_Load(object sender, EventArgs e)
        {
            string eventpath = @"C:\PUSH\event";
            if (!Directory.Exists(eventpath))
            {
                DirectoryInfo di = Directory.CreateDirectory(eventpath);
            }
            if (!File.Exists("C:\\PUSH\\event\\setting.txt"))
            {
                FileStream fs = new FileStream(@"C:\PUSH\event\setting.txt", FileMode.OpenOrCreate);
                                   
                    fs.Close();
            }
            //if (Login_Page.boardname == "intellismart")
            //{
               
            //    textBox2.Text = "AEW_AKEK_X_SMART";
            //}
            //if (Login_Page.boardname == "MGVCL")
            //{
               
            //    textBox2.Text = "MgVcL02iNt29SmPj";
            //}
            //if (Login_Page.boardname == "DGVCL")
            //{

            //    textBox2.Text = "DgVcL03iNt18SmPj";
            //}
            //if (Login_Page.boardname == "GMR")
            //{
               
            //    textBox2.Text = "AEW_PWR_AK_EK_24";
            //}
            //if (Login_Page.boardname == "MSEDCL")
            //{

            //    textBox2.Text = "AEW_MTC_Smart_24";
            //}
            textBox2.Text = MDIParent1.ekak;
          
        }
       string result;
        private void button3_Click(object sender, EventArgs e)
        {
            if (File.Exists(@"C:\PUSH\event\setting.txt"))
            {
                string []ll = File.ReadAllLines(@"C:\PUSH\event\setting.txt");
                int sr = ll.Length + 1;
                string tt = sr.ToString()+"#"+textBox3.Text + "#" + comboBox1.SelectedItem.ToString() + "#" + textBox2.Text + "#" + textBox4.Text;
                File.AppendAllText(@"C:\PUSH\event\setting.txt", Convert.ToString(tt) + "\r\n");
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            using (OpenFileDialog ofd = new OpenFileDialog()
            {
                InitialDirectory = @"C:\",
                Title = "Browse File",
                CheckFileExists = true,
                CheckPathExists = true,
                Filter = "All files (*.*)|*.*",
                FilterIndex = 2,
                RestoreDirectory = true,
            })
            {
                if (ofd.ShowDialog() == DialogResult.OK)
                {
                    textBox4.Text = ofd.FileName;
                }
            }
        }

        private void textBox4_TextChanged(object sender, EventArgs e)
        {

        }
    }
}

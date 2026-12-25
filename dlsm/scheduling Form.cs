using System;
using System.Text;
using System.Windows.Forms;
using System.IO;

namespace dlsm
{
    public partial class scheduling_Form : Form
    {
        public scheduling_Form()
        {
            if (!Directory.Exists(@"C:\AEWBCS"))
            {
                Directory.CreateDirectory(@"C:\AEWBCS");
            }
            File.Delete(@"C:\AEWBCS\scheduling.txt");

            InitializeComponent();
        }
        string savesche = "";
        string stringbuild = "";
        StringBuilder sb = new StringBuilder();
        // StreamWriter sw = new StreamWriter();
        private void button1_Click(object sender, EventArgs e)
        {

            string textsave = textBox1.Text + "#" + textBox2.Text + "#" + comboBox1.Text.ToString() + "#" + comboBox3.Text.ToString() + "#" + comboBox2.SelectedItem.ToString();

            if (!checkBox1.Checked)
            {
                File.Delete(@"C:\AEWBCS\midnight.txt");
                if (!File.Exists(@"C:\AEWBCS\scheduling.txt"))
                {
                    using (FileStream fs = new FileStream(@"C:\AEWBCS\scheduling.txt", FileMode.OpenOrCreate))
                    {
                        using (var sw = new StreamWriter(fs))
                        {
                            sw.WriteLine(textsave);
                        }
                    }
                }
                else
                {
                    using (FileStream fs = new FileStream(@"C:\AEWBCS\scheduling.txt", FileMode.Append))
                    {
                        using (var sw = new StreamWriter(fs))
                        {
                            sw.WriteLine(textsave);
                        }
                    }

                }
            }
            else
            {
                File.Delete(@"C:\AEWBCS\scheduling.txt");
                File.Delete(@"C:\AEWBCS\midnight.txt");
                if (!File.Exists(@"C:\AEWBCS\midnight.txt"))
                {
                    using (FileStream fs = new FileStream(@"C:\AEWBCS\midnight.txt", FileMode.OpenOrCreate))
                    {
                        using (var sw = new StreamWriter(fs))
                        {

                            sw.WriteLine(textsave);

                        }
                    }
                }
            }
            comboBox1.SelectedIndex = 0;
            comboBox2.SelectedIndex = 0;
            comboBox3.SelectedIndex = 0;
            MessageBox.Show("Scheduling Setting Sucesfully......", "MESSAGE", MessageBoxButtons.OK, MessageBoxIcon.Information);

        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {

        }
        bool savedata = false;
        private void button2_Click(object sender, EventArgs e)
        {
            if (textBox1.Text != "" && textBox2.Text != "" && comboBox1.SelectedIndex != -1 && comboBox3.SelectedIndex != -1 && comboBox2.SelectedIndex != -1)
            {
                savedata = true;
                savesche = textBox1.Text + "#" + textBox2.Text + "#" + comboBox1.SelectedItem.ToString() + "#" + comboBox3.SelectedItem.ToString() + "#" + comboBox2.SelectedItem.ToString();
                //  string stringbuild = "";
                sb = new StringBuilder(stringbuild);
                // string textsave = textBox1.Text + "#" + textBox2.Text + "#" + comboBox1.SelectedItem.ToString() + "#" + comboBox3.SelectedItem.ToString() + "#" + comboBox2.SelectedItem.ToString();

                sb.Append(savesche);
                //sb.Clear();
                MessageBox.Show("details save sucesfully....", "MESSAGE", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            else
            {
                MessageBox.Show("Fill all the details!!!!!!!", "MESSAGE", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void scheduling_Form_Load(object sender, EventArgs e)
        {

        }
    }
}

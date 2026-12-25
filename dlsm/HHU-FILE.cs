using System;
using System.Windows.Forms;
using System.IO;
using System.IO.Ports;


namespace dlsm
{
    public partial class HHU_FILE : Form
    {

        public HHU_FILE(string pcc)
        {
            mode = pcc;
            InitializeComponent();
            comboBox2.DropDown += comboBox2_DropDown;   // naya
        }
        string mode;
        string port;
        int buad;
        string enckey;
        bool commtcp = false;
        private const string ConfigPath = @"C:\AEWBCS\SMARTBCS\1PH\CONFIGURATION.txt";

        //private void FillSerialPorts()
        //{
        //    if (comboBox2.Items.Count > 0)
        //        return;

        //    foreach (string availablePort in SerialPort.GetPortNames())
        //    {
        //        Array.Resize(ref formports, formports.Length + 1);
        //        formports[formports.Length - 1] = availablePort;
        //        comboBox2.Items.Add(availablePort);
        //    }
        //}

        private void ShowCommunicationSettings()
        {
            FillSerialPorts();
            groupBox2.Visible = false;
            groupBox1.Visible = true;
            button1.Visible = true;
            AcceptButton = button1;
            PrefillFromConfig();
        }

        private void PrefillFromConfig()
        {
            if (!File.Exists(ConfigPath))
                return;

            try
            {
                string[] de = File.ReadAllText(ConfigPath).Trim().Split('#', '/');
                if (de.Length < 7)
                    return;

                textBox1.Text = de[0];
                textBox3.Text = de[5];

                if (comboBox1.Items.Contains(de[1]))
                    comboBox1.SelectedItem = "";
                else
                    comboBox1.Text = de[1];

                textBox1.Text = de[0];
                textBox3.Text = de[5];

                bool tcp = string.Equals(de[6], "True", StringComparison.OrdinalIgnoreCase);
                if (tcp)
                {
                    checkBox2.Checked = true;
                    textBox4.Text = de[3];
                    textBox5.Text = de[4];
                }
                else
                {
                    checkBox1.Checked = true;
                    if (!string.IsNullOrEmpty(de[3]))
                    {
                        if (!comboBox2.Items.Contains(de[3]))
                            comboBox2.Items.Add(de[3]);
                        comboBox2.SelectedItem = de[3];
                    }
                    if (!string.IsNullOrEmpty(de[4]) && comboBox3.Items.Contains(de[4]))
                        comboBox3.SelectedItem = de[4];
                }
            }
            catch
            {
            }
        }
        private void FillSerialPorts()
        {
            RefreshSerialPorts();
        }

        private void RefreshSerialPorts()
        {
            string previouslySelected = comboBox2.SelectedItem as string;
            string[] currentPorts = SerialPort.GetPortNames();

            foreach (string p in currentPorts)
            {
                if (!comboBox2.Items.Contains(p))
                    comboBox2.Items.Add(p);
            }

            for (int i = comboBox2.Items.Count - 1; i >= 0; i--)
            {
                string existing = comboBox2.Items[i].ToString();
                if (Array.IndexOf(currentPorts, existing) == -1)
                    comboBox2.Items.RemoveAt(i);
            }

            formports = currentPorts;

            if (!string.IsNullOrEmpty(previouslySelected) && comboBox2.Items.Contains(previouslySelected))
            {
                comboBox2.SelectedItem = previouslySelected;
            }
            else
            {
                // selected port ab plugged nahi hai - box khali kar do
                comboBox2.SelectedIndex = -1;
                comboBox2.Text = "";
            }
        }

        private void comboBox2_DropDown(object sender, EventArgs e)
        {
            RefreshSerialPorts();
        }

        private void OpenProgrammingPage()
        {
            Form frm;
            if (mode == "SMARTMETER")
                frm = new Smart_Setting(textBox1.Text, comboBox1.SelectedItem.ToString(), mode, port, buad, enckey);
            else
                frm = new CMRI_Setting(mode);

            if (this.MdiParent != null)
                frm.MdiParent = this.MdiParent;
            frm.Show();
            this.Hide();
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (textBox1.Text == "" || comboBox1.SelectedIndex == -1)
            {
                MessageBox.Show("Please select meter make and enter password.", "Missing information",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!checkBox1.Checked && !checkBox2.Checked)
            {
                MessageBox.Show("Please select Optical or TCP communication.", "Missing information",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string pass = textBox1.Text;
            string make = comboBox1.SelectedItem.ToString();
            enckey = textBox3.Text;

            try
            {
                if (checkBox1.Checked)
                {
                    if (comboBox2.SelectedIndex == -1 || comboBox3.SelectedIndex == -1)
                    {
                        MessageBox.Show("Please select serial port and baud rate.", "Missing information",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    port = comboBox2.SelectedItem.ToString();
                    buad = int.Parse(comboBox3.SelectedItem.ToString());
                    commtcp = false;
                }
                else
                {
                    if (string.IsNullOrWhiteSpace(textBox4.Text) || string.IsNullOrWhiteSpace(textBox5.Text))
                    {
                        MessageBox.Show("Please enter IP address and port.", "Missing information",
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    commtcp = true;
                    port = textBox4.Text;
                    buad = Convert.ToInt32(textBox5.Text);
                }
            }
            catch
            {
                MessageBox.Show("Invalid communication settings.", "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (mode == "SMARTMETER")
            {
                OpenProgrammingPage();
                return;
            }

            try
            {
                string folder = Path.GetDirectoryName(ConfigPath);
                if (!Directory.Exists(folder))
                    Directory.CreateDirectory(folder);

                string modeToSave = mode;
                if (mode == "change" && File.Exists(ConfigPath))
                {
                    try
                    {
                        string[] old = File.ReadAllText(ConfigPath).Trim().Split('#', '/');
                        if (old.Length > 2 && (old[2] == "METER" || old[2] == "CMRI" || old[2] == "SMARTMETER"))
                            modeToSave = old[2];
                    }
                    catch
                    {
                    }
                }
                if (mode == "change")
                {
                  mode =  modeToSave = "METER";

                }

                if (File.Exists(ConfigPath))
                    File.Delete(ConfigPath);

                File.WriteAllText(ConfigPath, pass + "#" + make + "#" + modeToSave + "#" + port + "#" + buad + "#" + enckey + "#" + commtcp);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not save configuration file.\n" + ex.Message, "Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (mode == "change")
            {
                //this.Hide();
                //return;
            }

            OpenProgrammingPage();
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

            if (comboBox1.SelectedIndex != -1)
            {

                if (comboBox1.SelectedItem.ToString() == "ALLIED")
                {
                    textBox1.Text = MDIParent1.hls;
                    textBox3.Text = MDIParent1.ekak;
                    textBox1.Enabled = true;
                    textBox3.Enabled = true;

                }

            }
        }
        string[] formports = new string[0];
        private void HHU_FILE_Load(object sender, EventArgs e)
        {

            FillSerialPorts();
            if (mode == "change")
            {
                ShowCommunicationSettings();
            }
            else
            {
                groupBox2.Visible = true;
                groupBox1.Visible = false;
                button1.Visible = false;
            }
            textBox1.Enabled = false;
            textBox3.Enabled = false;
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            serialPort1.PortName = comboBox2.SelectedItem.ToString();
        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {
            serialPort1.BaudRate = int.Parse(comboBox3.SelectedItem.ToString());
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (textBox2.Text.ToUpper() == "AEW1PHCNFG")
            {
                ShowCommunicationSettings();
            }
            else if (textBox2.Text.ToUpper() == "AEWPUNJAB" && mode == "METER")
            {
                Credential frm = new Credential();
                frm.Show();
                this.Hide();
            }
            else
            {
                MessageBox.Show("Enter Correct Password");
                textBox2.Clear();
            }
        }

        private void checkBox2_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox2.Checked)
            {
                textBox1.Enabled = false;
                textBox3.Enabled = false;
                textBox1.Clear();
                textBox3.Clear();
                comboBox2.Enabled = false;
                comboBox3.Enabled = false;
                textBox4.Clear();
                textBox5.Clear();
                textBox4.Enabled = true;
                textBox5.Enabled = true;
                checkBox1.Checked = false;
                comboBox1.SelectedIndex = -1;
                //  checkBox2.Checked =false;
            }
        }

        private void checkBox1_CheckedChanged(object sender, EventArgs e)
        {
            if (checkBox1.Checked)
            {
                textBox1.Enabled = false;
                textBox3.Enabled = false;
                textBox1.Clear();
                textBox3.Clear();
                textBox4.Clear();
                textBox5.Clear();
                textBox4.Enabled = false;
                textBox5.Enabled = false;
                comboBox2.Enabled = true;
                comboBox3.Enabled = true;
                checkBox2.Checked = false;
                comboBox1.SelectedIndex = -1;
                // checkBox1.Checked = false;
            }
        }

        private void textBox2_TextChanged(object sender, EventArgs e)
        {

        }

        private void textBox2_Enter(object sender, EventArgs e)
        {

        }

        private void textBox2_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true; 

                string enteredText = textBox2.Text.Trim();

                if (enteredText.ToUpper() == "AEW1PHCNFG")
                {
                    ShowCommunicationSettings();
                }
                else if (enteredText == "AEWPUNJAB" && mode == "METER")
                {
                    Credential frm = new Credential();
                    frm.Show();
                    this.Hide();
                }
                else
                {
                    MessageBox.Show("Enter Correct Password");
                    textBox2.Clear();
                }
            }
        }
    }
}

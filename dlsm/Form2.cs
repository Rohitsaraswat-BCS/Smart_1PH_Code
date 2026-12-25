using System;
using System.Collections.Generic;
using System.IO;
using System.Management;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;

namespace dlsm
{
    public partial class Form2 : Form
    {

        private const string LICENSE_FOLDER = @"C:\AEWBCS\SMARTBCS\CREDENTIAL";
        private const string LICENSE_KEY_PATH = LICENSE_FOLDER + @"\ae.txt";
        private const string COMBO_PATH = LICENSE_FOLDER + @"\Combo.txt";

        public static int selboard = -1;
        public static string IV;
        public static string Key = "123edfgthyujkiolpo0987yhnbgfvcaa";

        private string srnu; // hardware/serial id

        public Form2()
        {
            InitializeComponent();
        }

        private void Form2_Load(object sender, EventArgs e)
        {
            textBox4.Enabled = textBox3.Enabled = textBox2.Enabled = textBox1.Enabled = comboBox1.Enabled = button1.Enabled = false;
            comboBox2.Focus(); textBox1.Text = "";
            IV = "ALLIEDSIDDHANT12";

            comboBox1.Items.Clear();
            if (Login_Page.BoardList != null)
            {
                comboBox1.Items.AddRange(Login_Page.BoardList);
            }


            srnu = Login_Page.srnu;

            if (string.IsNullOrEmpty(srnu) || srnu.Length != 16)
            {
                srnu = HardwareId();
            }
        }


        private string HardwareId()
        {
            try
            {
                var builder = new StringBuilder();
                using (var searcher = new ManagementObjectSearcher("SELECT * FROM Win32_BIOS"))
                {
                    foreach (ManagementObject item in searcher.Get())
                    {
                        builder.Append(Convert.ToString(item["Manufacturer"]));
                        builder.Append(':');
                        builder.Append(Convert.ToString(item["SerialNumber"]));
                    }
                }

                string id = builder.ToString();
                if (id.Length < 16)
                    id = id.PadLeft(16, '0');

                return id;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Hardware ID read error: " + ex.Message);
                return "0000000000000000"; // safe fallback, crash mat karo
            }
        }

        public string Encrypt(string decrypted)
        {
            try
            {
                byte[] textBytes = Encoding.ASCII.GetBytes(decrypted);

                using (var aes = new AesCryptoServiceProvider())
                {
                    aes.BlockSize = 128;
                    aes.KeySize = 128;
                    aes.Key = Encoding.ASCII.GetBytes(Key);
                    aes.IV = Encoding.ASCII.GetBytes(IV);
                    aes.Padding = PaddingMode.PKCS7;
                    aes.Mode = CipherMode.CBC;

                    using (ICryptoTransform encryptor = aes.CreateEncryptor(aes.Key, aes.IV))
                    {
                        byte[] enc = encryptor.TransformFinalBlock(textBytes, 0, textBytes.Length);
                        return Convert.ToBase64String(enc);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Encryption failed: " + ex.Message);
                return null;
            }
        }


        private bool IsPasswordValid(string password)
        {
            return password == "DLMSKEY" || password == "AEW&RND" || password == "AEW&QA" || password == "AEW&KEY";
        }

        private void button1_Click(object sender, EventArgs e)
        {
            bool allFieldsFilled = textBox1.Text != "" && textBox2.Text != "" &&
                                    textBox3.Text != "" && comboBox1.SelectedIndex != -1;

            if (allFieldsFilled && IsPasswordValid(textBox1.Text))
            {
                if (SaveLicenseKey(textBox3.Text))
                {
                    MessageBox.Show
                    (
                        "LICENSE KEY GENERATED AND SAVED SUCCESSFULLY.",
                        "LICENSE KEY GENERATED",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information
                    );
                    this.Close();
                    Login_Page lp = new Login_Page();
                    lp.Show();
                }
            }
            else
            {
                textBox1.Clear();
                MessageBox.Show
                (
                    "PLEASE ENTER A VALID PASSWORD.",
                    "INVALID PASSWORD",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
            }
        }


        private bool SaveLicenseKey(string content)
        {
            try
            {
                Directory.CreateDirectory(LICENSE_FOLDER);
                File.WriteAllText(LICENSE_KEY_PATH, content);
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show
                (
                    "COULD NOT SAVE THE LICENSE KEY.\n\nDETAILS: " +
                    ex.Message.ToUpperInvariant(),
                    "LICENSE KEY SAVE ERROR",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                return false;
            }
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            bool requiredFieldsFilled = textBox1.Text != "" && comboBox1.SelectedIndex != -1 && textBox4.Text != "";

            if (requiredFieldsFilled && IsPasswordValid(textBox1.Text))
            {
                string dateStamp = DateTime.Now.ToString("ddMMyyyy");
                string dataToEncrypt = srnu + "#" + dateStamp + "#" + textBox4.Text;
                string encryptedResult = Encrypt(dataToEncrypt);

                if (encryptedResult == null)
                    return;

                textBox2.Text = encryptedResult;
                selboard = comboBox1.SelectedIndex;

                if (textBox1.Text != "")
                {
                    string comboValue = comboBox1.SelectedItem?.ToString();
                    string deptValue = comboBox2.SelectedItem?.ToString();

                    SaveSelection(comboValue, deptValue);
                }

                MessageBox.Show
                (
                    "KEY GENERATED SUCCESSFULLY.\n\nPLEASE CONTACT THE AUTHORIZED PERSON FOR ACTIVATION.",
                    "SUCCESS",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
                textBox2.Enabled = true; textBox3.Enabled = true; button1.Enabled = true;
            }
            else
            {
                textBox1.Clear();
                MessageBox.Show
                 (
                    "PLEASE ENTER A VALID PASSWORD.",
                    "INVALID PASSWORD",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                 );
            }
        }

        private void SaveSelection(string selectedItem, string department)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(selectedItem))
                {
                    MessageBox.Show(
                        "PLEASE SELECT A VALID BOARD.",
                        "BOARD REQUIRED",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );
                    return;
                }

                if (string.IsNullOrWhiteSpace(department))
                {
                    MessageBox.Show
                    (
                       "PLEASE SELECT A VALID DEPARTMENT.",
                       "DEPARTMENT REQUIRED",
                       MessageBoxButtons.OK,
                       MessageBoxIcon.Warning
                    );
                    return;
                }

                
                Directory.CreateDirectory(LICENSE_FOLDER);

                // ENSURE COMBO PATH DIRECTORY EXISTS
                string comboDirectory = Path.GetDirectoryName(COMBO_PATH);

                if (!string.IsNullOrWhiteSpace(comboDirectory))
                {
                    Directory.CreateDirectory(comboDirectory);
                }

                // DEPARTMENT FILE PATH
                string departmentPath = Path.Combine
                (
                   LICENSE_FOLDER,
                   "Department.txt"
                );

                // SAVE VALUES
                File.WriteAllText
                (
                   COMBO_PATH,
                   selectedItem.Trim() + Environment.NewLine
                );

                File.WriteAllText
                (
                   departmentPath,
                   department.Trim() + Environment.NewLine
                );
            }
            
            catch (Exception ex)
            {
                MessageBox.Show(
                    "AN UNEXPECTED ERROR OCCURRED.\n\nDETAILS: " +
                    ex.Message.ToUpperInvariant(),
                    "ERROR",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }

        private static readonly Dictionary<int, string> DeptPasswords = new Dictionary<int, string>
        {
            { 0, "AEW&RND" },
            { 1, "AEW&QA" },
            { 2, "DLMSKEY" },
            { 3, "AEW&KEY" }
        };

        private const int MaxValidityDays = 366;

        private void textBox4_TextChanged(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox4.Text))
                return;

            
            if (!int.TryParse(textBox4.Text.Trim(), out int validityDays))
            {
                MessageBox.Show("PLEASE ENTER A VALID NUMBER !..", "WARNING",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                textBox4.Text = string.Empty;
                return;
            }

            
            if (validityDays <= 0 || validityDays > MaxValidityDays)
            {
                MessageBox.Show("YOU CAN REGISTER BCS UPTO ONE YEAR ONLY !..", "⚠️ WARNING",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                textBox4.Text = string.Empty;
                return;
            }

            
            if (comboBox2.SelectedIndex < 0 || !DeptPasswords.ContainsKey(comboBox2.SelectedIndex))
            {
                MessageBox.Show("PLEASE SELECT A VALID DEPARTMENT !..", "WARNING",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            
            if (comboBox2.SelectedIndex == 2 && comboBox1.Items.Contains("ADMIN"))
            {
                comboBox1.Items.Remove("ADMIN");
            }

            
            string expectedPassword = DeptPasswords[comboBox2.SelectedIndex];
            string enteredPassword = (textBox1.Text ?? string.Empty).Trim().ToUpper();

            if (enteredPassword == expectedPassword)
            {
                comboBox1.Enabled = true;
               // comboBox1.Focus();
            }
            else
            {
                MessageBox.Show("PLEASE CHECK PASSWORD !..", "WARNING",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                textBox4.Text = string.Empty;
                textBox1.Focus();
            }
        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            textBox4.Enabled = textBox3.Enabled = textBox2.Enabled = textBox1.Enabled = comboBox1.Enabled = button1.Enabled = false;
            if (comboBox2.SelectedIndex != -1)
            {
                textBox1.Enabled = true;
                if (comboBox2.SelectedIndex == 0 || comboBox2.SelectedIndex == 1 || comboBox2.SelectedIndex == 3)
                {
                    textBox1.Text = textBox4.Text = "";
                }
                else 
                {
                    textBox1.Text = "DLMSKEY"; textBox4.Text = "";
                }
                textBox1.Focus();
            }

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            
            if (comboBox1.SelectedIndex != -1)
            {
                MessageBox.Show("PLEASE SELECT A DEPARTMENT BEFORE CONTINUING.", "DEPARTMENT REQUIRED",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                comboBox2.Focus();
                textBox1.Text = string.Empty;
                return;
            }

            
            if (comboBox2.SelectedIndex < 0 || !DeptPasswords.ContainsKey(comboBox2.SelectedIndex))
            {
                return;
            }

            string expectedPassword = DeptPasswords[comboBox2.SelectedIndex];
            string enteredPassword = (textBox1.Text ?? string.Empty).ToUpper();

            if (enteredPassword == expectedPassword)
            {
                textBox4.Text = string.Empty;
                textBox4.Enabled = true;
                textBox4.Focus();
            }
        }
    }
}
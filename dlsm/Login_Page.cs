using System;
using System.Data;
using System.Data.OleDb;
using System.IO;
using System.Configuration;
using System.Management;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;

namespace dlsm
{
    public partial class Login_Page : Form
    {
        // ---------- Fixed settings ----------
        private const string LicenseFilePath = @"C:\AEWBCS\SMARTBCS\CREDENTIAL\ae.txt";
        private const string ComboFilePath = @"C:\AEWBCS\SMARTBCS\CREDENTIAL\Combo.txt";
        private static string AppVersion = "V1.0.60.7";

        // Keys used to decrypt the license file (kept same as before)
        private static readonly string LicenseKey = "123edfgthyujkiolpo0987yhnbgfvcaa";
        private static readonly string LicenseIV = "ALLIEDSIDDHANT12";

        private readonly string connectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;

        
        public static string username;
        public static string boardname;
        public static string srnu;
        public static string bcsver;
        public static string bcsversion;
        public static string comboValue = "";
        public static string departmentValue = "";
        public static object[] BoardList;

        
        private int wrongAttempts = 0;   //Login attempt
        private uint SecondsLeft = 60;   // lockout state

        
        private bool licenseDecryptedOk = false;

        
        private string hardwareId = string.Empty; // unique ID of this PC, read from the BIOS

        public Login_Page()
        {
            InitializeComponent();
        }

        //private void Login_Page_Load(object sender, EventArgs e) // LOAD FORM
        //{
        //    try
        //    {
        //        ReadComboValue();
        //        LoadBoard();

        //        hardwareId = GetHardwareId();
        //        srnu = hardwareId;

        //        if (!IsLicensedValid())
        //        {
        //            LicenseActivation();
        //            return;
        //        }

        //        label7.Text = "TERRA " + AppVersion;
        //        bcsver = AppVersion;
        //        bcsversion = AppVersion;
        //    }
        //    catch (Exception ex)
        //    {
        //        MessageBox.Show(
        //            "Something went wrong while starting the app: " + ex.Message,
        //            "Startup error", MessageBoxButtons.OK, MessageBoxIcon.Error);
        //    }
        //}

        private bool pendingLicenseActivation = false;

        private bool txtread()
        {
            string DepartmentFilePath = @"C:\AEWBCS\SMARTBCS\CREDENTIAL\Department.txt";

            // Step 1: check both files exist
            if (!File.Exists(ComboFilePath) || !File.Exists(DepartmentFilePath))
            {
                MessageBox.Show(
                    "PLEASE REGISTER YOUR BCS AGAIN.",
                    "REGISTRATION REQUIRED",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
                if (File.Exists(LicenseFilePath))
                    File.Delete(LicenseFilePath);
                return false;
            }

            // Step 2: check both files are not empty
            string comboText = File.ReadAllText(ComboFilePath).Trim();
            string departmentText = File.ReadAllText(DepartmentFilePath).Trim();

            if (string.IsNullOrEmpty(comboText) || string.IsNullOrEmpty(departmentText))
            {
                MessageBox.Show(
                    "PLEASE REGISTER YOUR BCS AGAIN.",
                    "REGISTRATION REQUIRED",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning
                );
                if (File.Exists(LicenseFilePath))
                    File.Delete(LicenseFilePath);
                return false;
            }

            // Step 3: save values in variables
            comboValue = comboText;
            departmentValue = departmentText;
            return true;
        }

        private void Login_Page_Load(object sender, EventArgs e)
        {
            try
            {
                ReadComboValue();
                LoadBoard();
                hardwareId = GetHardwareId();
                srnu = hardwareId;

                if (!IsLicensedValid())
                {
                    pendingLicenseActivation = true;
                    return;
                }

                if (!txtread())
                {
                    pendingLicenseActivation = true;
                    return;
                }

                label7.Text = "TERRA " + AppVersion;
                //if (departmentValue=="RND")
                //{
                //    AppVersion = AppVersion;
                //}
                bcsver = AppVersion;
                bcsversion = AppVersion;
                if (comboValue!="ADMIN")
                {
                    comboBox1.Items.Clear();
                    comboBox1.Items.Add(comboValue);
                    comboBox1.SelectedIndex = 0;
                    comboBox1.Enabled = false;
                }
                else
                {
                    comboBox1.Items.Remove("ADMIN");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Something went wrong while starting the app: " + ex.Message,
                    "Startup error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
        private void Login_Page_Shown(object sender, EventArgs e)
        {
            if (pendingLicenseActivation)
            {
                pendingLicenseActivation = false;

                DialogResult result = MessageBox.Show(
                    "Your system is not registered. Do you want to register now?",
                    "REGISTRATION REQUIRED",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);

                if (result == DialogResult.Yes)
                {
                    LicenseActivation();
                }
                else
                {
                    pendingLicenseActivation = true; 
                }   
            }
        }
        private void button1_Click(object sender, EventArgs e)  //  Login button
        {
            string Username = textBox1.Text.Trim().ToLower();
            string Password = textBox2.Text.ToLower();

            if (string.IsNullOrEmpty(Username) || string.IsNullOrEmpty(Password))
            {
                MessageBox.Show("Please enter both username and password.", "Missing information",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (comboBox1.SelectedIndex == -1)
            {
                MessageBox.Show("Please select a Board Name.", "Missing information",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (wrongAttempts >= 3)
            {
                MessageBox.Show("Too many failed attempts. Please wait for the timer to finish.",
                    "Locked out", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                if (!IsPasswordCorrect(Username, Password))
                {
                    wrongAttempts++;
                    MessageBox.Show("Incorrect password. Please try again.", "Login failed",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);

                    if (wrongAttempts >= 3)
                        StartLockoutTimer();

                    return;
                }

                if (!IsLicensedValid())
                {
                  
                    DialogResult result = MessageBox.Show(
                        "YOUR SYSTEM IS NOT REGISTERED. DO YOU WANT TO REGISTER NOW?",
                        "REGISTRATION REQUIRED",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);

                    if (result == DialogResult.Yes)
                    {
                        LicenseActivation();
                    }
                    else
                    {
                         
                    }
                    return;
                }

                username = Username;
                boardname = comboBox1.SelectedItem?.ToString() ?? string.Empty;

                MDIParent1 mainForm = new MDIParent1(boardname);
                mainForm.Show();
                this.Hide();
            }
            catch (OleDbException ex)
            {
                MessageBox.Show("Could not check your login details in the database: " + ex.Message,
                    "Database error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Unexpected error while logging in: " + ex.Message,
                    "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                textBox2.Clear();
                textBox2.Focus();
            }
        }
        
        private bool IsPasswordCorrect(string username, string password)  // CHECK PASSWORD FROM DATABASE
        {
            using (OleDbConnection connection = new OleDbConnection(connectionString))
            {
                connection.Open();

                string sql = "SELECT [Password] FROM Login WHERE [UserName] = ?";
                using (OleDbCommand command = new OleDbCommand(sql, connection))
                {
                    command.Parameters.AddWithValue("@UserName", username);
                    object result = command.ExecuteScalar();

                    if (result == null)
                        return false;

                    string storedPassword = Convert.ToString(result);
                    return storedPassword == password;
                }
            }
        }

        
        private void LoadBoard()  //BOARD NAME LOAD FROM DATABASE
        {
            comboBox1.Items.Clear();

            using (OleDbConnection connection = new OleDbConnection(connectionString))
            {
                connection.Open();
                string sql = "SELECT * FROM Security ORDER BY BoardName ASC";

                using (OleDbDataAdapter adapter = new OleDbDataAdapter(sql, connection))
                {
                    DataTable boardTable = new DataTable();
                    adapter.Fill(boardTable);

                    foreach (DataRow row in boardTable.Rows)
                        comboBox1.Items.Add(row["BoardName"].ToString().ToUpper());
                }
            }

            if (!comboBox1.Items.Contains("ADMIN"))
                comboBox1.Items.Add("ADMIN");

            BoardList = new object[comboBox1.Items.Count];
            for (int i = 0; i < comboBox1.Items.Count; i++)
                BoardList[i] = comboBox1.Items[i];
        }

        private string GetHardwareId() //  Hardware ID
        {
            try
            {
                StringBuilder idBuilder = new StringBuilder();

                using (ManagementObjectSearcher searcher =
                    new ManagementObjectSearcher("SELECT * FROM Win32_BIOS"))
                {
                    foreach (ManagementObject item in searcher.Get())
                    {
                        idBuilder.Append(Convert.ToString(item["Manufacturer"]));
                        idBuilder.Append(':');
                        idBuilder.Append(Convert.ToString(item["SerialNumber"]));
                    }
                }

                string id = idBuilder.ToString();

                
                if (id.Length < 16)
                    id = id.PadLeft(16, '0');

                return id;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not read this computer's hardware ID: " + ex.Message,
                    "Hardware check failed", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return string.Empty;
            }
        }

        private bool IsLicensedValid()  //  License file check
        {
            if (!File.Exists(LicenseFilePath))
                return false;

            try
            {
                string[] lines = File.ReadAllLines(LicenseFilePath);
                if (lines.Length == 0)
                    return false;

                string decrypted = DecryptLicenseLine(lines[0]);
                if (!licenseDecryptedOk)
                    return false;

                string[] parts = decrypted.Split('#', '\r');
                if (parts.Length != 4)
                {
                    MessageBox.Show("Your license key is invalid.", "License error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    File.Delete(LicenseFilePath);
                    return false;
                }

                string licenseHardwareId = parts[0];
                string licenseTag = parts[1];
                string expiryDatePart = parts[2]; // format: ddMMyyyy
                int allowedDays = Convert.ToInt32(parts[3]);

                string day = expiryDatePart.Substring(0, 2);
                string month = expiryDatePart.Substring(2, 2);
                string year = expiryDatePart.Substring(4, 4);
                DateTime expiryDate = DateTime.Parse($"{day}/{month}/{year}");

                int daysSinceExpiry = (DateTime.Now - expiryDate).Days;

                if (daysSinceExpiry < 0 || daysSinceExpiry > allowedDays)
                {
                    MessageBox.Show("Your registration has expired.", "License expired",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    File.Delete(LicenseFilePath);
                    return false;
                }

                if (!licenseTag.Contains("ALLIED") || licenseHardwareId != hardwareId)
                {
                    MessageBox.Show("This license does not match this computer.", "License error",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    File.Delete(LicenseFilePath);
                    return false;
                }

                int daysLeft = allowedDays - daysSinceExpiry;
                label3.Text = $"Your license expires in {daysLeft} day(s)";
                return true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not read the license file: " + ex.Message,
                    "License error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
        }

        private void LicenseActivation()
        {
            try
            {
                Form2 licenseForm = new Form2();
                licenseForm.Show();
            }
            catch (Exception ex)
            {
                MessageBox.Show("License form error: " + ex.Message);
            }
            finally
            {
                this.Hide();
            }
        }

        private string DecryptLicenseLine(string encryptedText)  //  DecryptLicense
        {
            licenseDecryptedOk = false;

            try
            {
                byte[] encryptedBytes = Convert.FromBase64String(encryptedText);

                using (AesCryptoServiceProvider aes = new AesCryptoServiceProvider())
                {
                    aes.BlockSize = 128;
                    aes.KeySize = 256;
                    aes.Key = Encoding.ASCII.GetBytes(LicenseKey);
                    aes.IV = Encoding.ASCII.GetBytes(LicenseIV);
                    aes.Padding = PaddingMode.PKCS7;
                    aes.Mode = CipherMode.CBC;

                    using (ICryptoTransform decryptor = aes.CreateDecryptor())
                    {
                        byte[] decryptedBytes =
                            decryptor.TransformFinalBlock(encryptedBytes, 0, encryptedBytes.Length);
                        licenseDecryptedOk = true;
                        return Encoding.ASCII.GetString(decryptedBytes);
                    }
                }
            }
            catch
            {
                licenseDecryptedOk = false;
                return string.Empty;
            }
        }

        private void StartLockoutTimer()  //  Failed-attempt
        {
            textBox2.Enabled = false;
            label5.Visible = true;
            SecondsLeft = 60;
            timer1.Start();
        }

        private void timer1_Tick(object sender, EventArgs e)
        {
            SecondsLeft--;
            label5.Text = "Time left 00:" + SecondsLeft.ToString("00");

            if (SecondsLeft == 0)
            {
                timer1.Stop();
                textBox2.Enabled = true;
                label5.Visible = false;
                wrongAttempts = 0;
            }
        }

        private void ReadComboValue()
        {
            comboValue = string.Empty;

            try
            {
                if (!File.Exists(ComboFilePath))
                    return;

                string content = File.ReadAllText(ComboFilePath).Trim();
                if (!string.IsNullOrEmpty(content))
                    comboValue = content;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not read saved settings: " + ex.Message,
                    "Warning", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void linkLabel1_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            Changepassword changePasswordForm = new Changepassword();
            changePasswordForm.Show();
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            //if (Form2.selboard != -1)
            //{
            //    comboBox1.SelectedIndex = Form2.selboard;
            //    comboBox1.Enabled = false;
            //}
        }

        // ---------- Shared Triple-DES helpers used elsewhere in the project ----------
        public static string Encrypt(string input, string key)
        {
            byte[] inputBytes = Encoding.UTF8.GetBytes(input);

            using (TripleDESCryptoServiceProvider tripleDes = new TripleDESCryptoServiceProvider())
            {
                tripleDes.Key = Encoding.UTF8.GetBytes(key);
                tripleDes.Mode = CipherMode.ECB;
                tripleDes.Padding = PaddingMode.PKCS7;

                using (ICryptoTransform encryptor = tripleDes.CreateEncryptor())
                {
                    byte[] resultBytes = encryptor.TransformFinalBlock(inputBytes, 0, inputBytes.Length);
                    return Convert.ToBase64String(resultBytes);
                }
            }
        }

        public static string Decrypt(string input, string key)
        {
            byte[] inputBytes = Convert.FromBase64String(input);

            using (TripleDESCryptoServiceProvider tripleDes = new TripleDESCryptoServiceProvider())
            {
                tripleDes.Key = Encoding.UTF8.GetBytes(key);
                tripleDes.Mode = CipherMode.ECB;
                tripleDes.Padding = PaddingMode.PKCS7;

                using (ICryptoTransform decryptor = tripleDes.CreateDecryptor())
                {
                    byte[] resultBytes = decryptor.TransformFinalBlock(inputBytes, 0, inputBytes.Length);
                    return Encoding.UTF8.GetString(resultBytes);
                }
                //string m;
            }
        }

        private void label7_Click(object sender, EventArgs e)
        {

        }

        private void pictureBox1_Click(object sender, EventArgs e)
        {

        }
    }
}

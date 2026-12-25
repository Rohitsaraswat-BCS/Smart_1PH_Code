using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.OleDb;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows.Forms;

namespace dlsm
{
    public partial class MDIParent1 : Form
    {
        private int childFormNumber = 0;

        public MDIParent1(string boad)
        {
            boardd = boad;
            InitializeComponent();
        }
        
        public static string boardd;
        private void ShowNewForm(object sender, EventArgs e)
        {
            Form childForm = new Form();
            childForm.MdiParent = this;
            childForm.Text = "Window" + childFormNumber++;
            childForm.Show();
        }

        private void OpenFile(object sender, EventArgs e)
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Personal);
            openFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*";
            if (openFileDialog.ShowDialog(this) == DialogResult.OK)
            {
                string FileName = openFileDialog.FileName;
            }
        }

        private void SaveAsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            SaveFileDialog saveFileDialog = new SaveFileDialog();
            saveFileDialog.InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Personal);
            saveFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*";
            if (saveFileDialog.ShowDialog(this) == DialogResult.OK)
            {
                string FileName = saveFileDialog.FileName;
            }
        }

        private void ExitToolsStripMenuItem_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void CutToolStripMenuItem_Click(object sender, EventArgs e)
        {
        }

        private void CopyToolStripMenuItem_Click(object sender, EventArgs e)
        {
        }

        private void PasteToolStripMenuItem_Click(object sender, EventArgs e)
        {
        }
        private bool ShowOrActivateMdiChild<T>(Func<T> create) where T : Form
        {
            foreach (Form child in this.MdiChildren)
            {
                if (child is T && !child.IsDisposed)
                {
                    if (child.WindowState == FormWindowState.Minimized)
                        child.WindowState = FormWindowState.Normal;
                    child.Show();
                    child.Activate();
                    child.BringToFront();
                    child.Focus();
                    return true;
                }
            }

            T form = create();
            form.MdiParent = this;
            form.Show();
            return false;
        }
        private void ToolBarToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ShowOrActivateMdiChild(() => new DLSM_GUI("METER"));
            //   string dt = "METER";
            //   DLSM_GUI newMDIChild = new DLSM_GUI(dt);
            //     // Set the Parent Form of the Child window.
            //     newMDIChild.MdiParent =this;
            //     // Display the new form.
            //     newMDIChild.Show();
            ////DLSM_GUI frm = new DLSM_GUI();
            //// frm.Show();
            //// this.Hide();
        }

        private void StatusBarToolStripMenuItem_Click(object sender, EventArgs e)
        {
            CMRI_DUMP newMDIChild = new CMRI_DUMP();
            // Set the Parent Form of the Child window.
            newMDIChild.MdiParent = this;
            // Display the new form.
            newMDIChild.Show();
        }

        private void CascadeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            LayoutMdi(MdiLayout.Cascade);
        }

        private void TileVerticalToolStripMenuItem_Click(object sender, EventArgs e)
        {
            LayoutMdi(MdiLayout.TileVertical);
        }

        private void TileHorizontalToolStripMenuItem_Click(object sender, EventArgs e)
        {
            LayoutMdi(MdiLayout.TileHorizontal);
        }

        private void ArrangeIconsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            pc = "CMRI";
            HHU_FILE newMDIChild = new HHU_FILE(pc);
            // Set the Parent Form of the Child window.
            newMDIChild.MdiParent = this;

            // Display the new form.
            newMDIChild.Show();
        }

        private void CloseAllToolStripMenuItem_Click(object sender, EventArgs e)
        {
            foreach (Form childForm in MdiChildren)
            {
                childForm.Close();
            }
        }

        private void viewMenu_Click(object sender, EventArgs e)
        {

        }
        public static string lls;
        public static string hls;
        public static string ekak;
        OleDbConnection con;
        OleDbCommand cmd;
        string ConnectionString = ConfigurationManager.ConnectionStrings["ConnectionString"].ConnectionString;
        private void MDIParent1_Load(object sender, EventArgs e)
        {
            //string DataInHex2 =
            dtbase();
            string strHex = "";
            string strBinary = "00011010000100000000000000000000000000000000000000010000000000000000000000000000011111110000000000000000000000000000000000000000";
            for (int i = 0; i < strBinary.Length; i = i + 8)
            {
                string hh = strBinary.Substring(i, 8);
                strHex = strHex+Convert.ToInt32(hh, 2).ToString("X");
            }
            if (Login_Page.boardname!="ADMIN")
            {
                con = new OleDbConnection(ConnectionString);
                con.Open();

                string IndexValue1 = "Select * from Security where [BoardName]='" + Login_Page.boardname + "'";

                OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
                DataTable tempdtt11 = new DataTable();
                tempdaa11.Fill(tempdtt11);
                lls = tempdtt11.Rows[0]["LLS"].ToString();
                ekak = tempdtt11.Rows[0]["EK/AK"].ToString();
                hls = tempdtt11.Rows[0]["HLS"].ToString();
                con.Close();
            }
            else
            {
                lls = "";
                ekak = "";
                hls = "";
            }
            
            this.Text = "MDI  " + Login_Page.bcsversion + "  _ " + Login_Page.boardname;
        }

        private void dtbase()
        {
           
            if (Login_Page.comboValue != "ADMIN" && Login_Page.departmentValue == "BOARD")
            {
                try
                {
                    using (OleDbConnection conn = new OleDbConnection(ConnectionString))
                    {
                        conn.Open();
                        string query = "DELETE FROM Security WHERE BoardName <> ?";

                        using (OleDbCommand cmd = new OleDbCommand(query, conn))
                        {
                            cmd.Parameters.AddWithValue("?", Login_Page.comboValue);
                            cmd.ExecuteNonQuery();
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Database error: " + ex.Message,
                        "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void optionsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Report_Page newMDIChild = new Report_Page();
            // Set the Parent Form of the Child window.
            newMDIChild.MdiParent = this;
            // Display the new form.
            newMDIChild.Show();
        }

        private void contentsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ProcessStartInfo sInfo = new ProcessStartInfo("http://www.aewinfra.com");
            Process.Start(sInfo);
        }

        private void aboutToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ProcessStartInfo sInfo = new ProcessStartInfo("http://www.aewinfra.com");
            Process.Start(sInfo);
        }

        private void searchToolStripMenuItem_Click(object sender, EventArgs e)
        {
            ProcessStartInfo sInfo = new ProcessStartInfo("http://www.google.com");
            Process.Start(sInfo);
        }

        private void changePasswordToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Changepassword cP = new Changepassword();
            cP.Show();
        }

        private void dATAConversionToolStripMenuItem_Click(object sender, EventArgs e)
        {
            CONVERSION_PAGE cP = new CONVERSION_PAGE();
            cP.Show();
        }

        private void consumerDetailsToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Consumer_Details cP = new Consumer_Details();
            cP.Show();
        }

        private void indexToolStripMenuItem_Click(object sender, EventArgs e)
        {
          //  string strhelp = "C:/AEWBCS/Smart_BCS/ESSEL/Terra_V1.0.5/help.pdf";
          //  Help.ShowHelp(this, strhelp);
        }
        string pc;
        private void gggToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (Login_Page.departmentValue == "RND" || Login_Page.departmentValue == "QUALITY")
            {
                CMRI_Setting existingCmri = null;
                HHU_FILE existingHhu = null;

                foreach (Form f in this.MdiChildren)
                {
                    if (f is CMRI_Setting && f.Visible)
                        existingCmri = (CMRI_Setting)f;
                    else if (f is HHU_FILE && f.Visible)
                        existingHhu = (HHU_FILE)f;
                }

                if (existingCmri != null)
                {
                    if (existingCmri.WindowState == FormWindowState.Minimized)
                        existingCmri.WindowState = FormWindowState.Normal;
                    existingCmri.Activate();
                    existingCmri.BringToFront();
                }
                else if (existingHhu != null)
                {
                    if (existingHhu.WindowState == FormWindowState.Minimized)
                        existingHhu.WindowState = FormWindowState.Normal;
                    existingHhu.Activate();
                    existingHhu.BringToFront();
                }
                else
                {
                    pc = "METER";
                    HHU_FILE newMDIChild = new HHU_FILE(pc);
                    newMDIChild.MdiParent = this;
                    newMDIChild.Show();
                }
            }
            else
            {
                MessageBox.Show("You are not valid USER...");
            }

        }

        private void graphToolStripMenuItem_Click(object sender, EventArgs e)
        {
            //Phaser cP = new Phaser();
            //cP.Show();
        }

        private void licenseKeyToolStripMenuItem_Click(object sender, EventArgs e)
        {
            License gg = new License();
            gg.Show();
        }

        private void kEYGeneratorToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Form2 gg = new Form2();
            gg.Show();
        }

        private void toolsToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void sANDSEXEToolStripMenuItem_Click(object sender, EventArgs e)
        {
        
            //ProcessStartInfo sInfo = new ProcessStartInfo("https://drive.google.com/drive/folders/1LCtQpwvc8Bph9aSj2G38f3wL2qoxcfhO?usp=sharing");
            //Process.Start(sInfo);
            ProcessStartInfo sInfo = new ProcessStartInfo("http://122.176.61.28/patchsdk/");
            Process.Start(sInfo);
        }

        private void docklightToolStripMenuItem_Click(object sender, EventArgs e)
        {

            ProcessStartInfo sInfo = new ProcessStartInfo("https://drive.google.com/file/d/1h0nkut06frD5xkZxXRl66fgTBXYzwJnu/view?usp=sharing");
            Process.Start(sInfo);
        }

        private void logoutToolStripMenuItem_Click(object sender, EventArgs e)
        {
            // Application.Exit();
            if (Login_Page.departmentValue == "RND")
            {
                Exit fg = new Exit();
                fg.Show();
                this.Hide(); 
            }
            else
            {
                Application.Exit();
            }

            //Login_Page fg = new Login_Page();
            //fg.Show();
            //this.Hide();
        }
         

        private void calCToolStripMenuItem_Click(object sender, EventArgs e)
        {
          //  Process exe = new Process();
           // exe.StartInfo.FileName = @"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\CRRuntime_32bit_13_0_1.msi";
          //  exe.Start();

            ProcessStartInfo sInfo = new ProcessStartInfo("https://drive.google.com/file/d/1aiVmXihL0I2BP2NHgjtTKWoDY8m3msW6/view?usp=sharing");
            Process.Start(sInfo);

            
        }

        private void calToolStripMenuItem_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("calc.exe");
        }

        private void notepadToolStripMenuItem_Click(object sender, EventArgs e)
        {
            System.Diagnostics.Process.Start("notepad.exe");
        }

        private void toolsMenu_Click(object sender, EventArgs e)
        {
          
            //REPORT_VIEW newMDIChild = new REPORT_VIEW();
           
            //newMDIChild.MdiParent = this;
           
            //newMDIChild.Show();
        }

        private void statusStrip_ItemClicked(object sender, ToolStripItemClickedEventArgs e)
        {

        }

        private void windowsMenu_Click(object sender, EventArgs e)
        {

        }

        private void MDIParent1_FormClosed(object sender, FormClosedEventArgs e)
        {
            this.Dispose();
         //   this.Close();
            Application.Exit();
        }

        private void MDIParent1_FormClosing(object sender, FormClosingEventArgs e)
        {
           // this.Dispose();
          //  this.Close();
        }

        private void smartSettingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            pc = "SMARTMETER";
            HHU_FILE newMDIChild = new HHU_FILE(pc);
            // Set the Parent Form of the Child window.
            newMDIChild.MdiParent = this;
            // Display the new form.
            newMDIChild.Show();
        }

        private void hESToolStripMenuItem_Click(object sender, EventArgs e)
        {
            HES gg = new HES();
            gg.Show();
        }

        private void pUSHDATAToolStripMenuItem_Click(object sender, EventArgs e)
        {
           
            //Password_Details gg = new Password_Details();
            //gg.Show();
        }

        private void viewToolStripMenuItem_Click(object sender, EventArgs e)
        {
            //REPORT_VIEW newMDIChild = new REPORT_VIEW();

            //newMDIChild.MdiParent = this;

            //newMDIChild.Show();
            ShowOrActivateMdiChild(() => new REPORT_VIEW());
        }

        private void criticalSettingToolStripMenuItem_Click(object sender, EventArgs e)
        {
          //  Process exe = new Process();
           // exe.StartInfo.FileName = @"C:\AEWBCS\Smart_BCS\ESSEL\Terra_V1.0.5\SmartMeterGUI.exe";
           // exe.Start();
        }

        private void schudleToolStripMenuItem_Click(object sender, EventArgs e)
        {
            scheduling_Form gg = new scheduling_Form();
            gg.Show();
        }

        private void bootLoaderToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Port_Setting gg = new Port_Setting();
            gg.Show();
        }

        private void tampersToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (File.Exists(@"C:\AEWBCS\Smart_BCS\1PH\test.txt"))
            {
                Tampers gg = new Tampers();
                gg.Show();
            }
        }

        private void selectiveAcessToolStripMenuItem_Click(object sender, EventArgs e)
        {
            //SelectiveAcess gg = new SelectiveAcess();
            //gg.Show();
        }

        private void boardToolStripMenuItem_Click(object sender, EventArgs e)
        {
            if (Login_Page.comboValue =="ADMIN")
            {
                Board gg = new Board();
                gg.Show();
            }
            else
            {
                Application.Exit();
            }

        }

        private void credentialToolStripMenuItem_Click(object sender, EventArgs e)
        {
            pc = "METER";
            HHU_FILE newMDIChild = new HHU_FILE(pc);
            // Set the Parent Form of the Child window.
            newMDIChild.MdiParent = this;
            // Display the new form.
            newMDIChild.Show();
        }
    }
}

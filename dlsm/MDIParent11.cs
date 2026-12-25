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
using System.IO.Ports;
using System.Data.OleDb;

namespace dlsm
{
    public partial class MDIParent11 : Form
    {
        private int childFormNumber = 0;

        public MDIParent11(string Board)
        {
            Boardd = Board;
            InitializeComponent();
        }
        string Boardd = "";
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

        private void ToolBarToolStripMenuItem_Click(object sender, EventArgs e)
        {
              string dt = "METER";
              DLSM_GUI_1PH newMDIChild = new DLSM_GUI_1PH(dt);
                // Set the Parent Form of the Child window.
                newMDIChild.MdiParent =this;
                // Display the new form.
                newMDIChild.Show();
           //DLSM_GUI frm = new DLSM_GUI();
           // frm.Show();
           
           // this.Hide();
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

        private void MDIParent1_Load(object sender, EventArgs e)
        {
           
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
            ProcessStartInfo sInfo = new ProcessStartInfo("http://www.aewinfra.blogspot.com");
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
            string strhelp = "C:/AEWBCS/TANGEDCO_V1.0.1/help.pdf";
            Help.ShowHelp(this, strhelp);
        }
        string pc;
        private void gggToolStripMenuItem_Click(object sender, EventArgs e)
        {
            pc = "METER";
            HHU_FILE newMDIChild = new HHU_FILE(pc);
            // Set the Parent Form of the Child window.
            newMDIChild.MdiParent = this;
            // Display the new form.
            newMDIChild.Show();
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
            Process exe = new Process();
            exe.StartInfo.FileName = @"C:\AEWBCS\TANGEDCO_V1.0.1\WinMAS.Exe";
            exe.Start();
        }

        private void docklightToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Process exe = new Process();
            exe.StartInfo.FileName = @"C:\AEWBCS\TANGEDCO_V1.0.1\dotNetFx40_Full_x86_x64.exe";
            exe.Start();
        }

        private void logoutToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

        private void calCToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Process exe = new Process();
            exe.StartInfo.FileName = @"C:\AEWBCS\TANGEDCO_V1.0.1\CRRuntime_32bit_13_0_1.msi";
            exe.Start();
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
          ////  Report_Page newMDIChild = new Report_Page();
          //  REPORT_VIEW newMDIChild = new REPORT_VIEW(Boardd);
          //  // Set the Parent Form of the Child window.
          //  newMDIChild.MdiParent = this;
          //  // Display the new form.
          //  newMDIChild.Show();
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
       // string data;
        public void ObisCode(string obiscode)
        {
            data = "";
            if (obiscode == "00005E5B0BFF")
            { data = "Category"; }
            if (obiscode == "0100600500FF")
            { data = "selfDiagnostic"; }
            if (obiscode == "0100600501FF")
            { data = "Phase Sequence"; }
            if (obiscode == "0100600502FF")
            { data = "Voltage Sequence"; }
            if (obiscode == "00005E5B0CFF")
            { data = "Meter Rating"; }
            if (obiscode == "0000000100FF")
            { data = "BILLING PERIOD COUNTER"; }
            if (obiscode == "0000000101FF")
            { data = "AVAILABLE BILLINGPERIOD"; }

            if (obiscode == "BILLING PERIOD")
            { data = "0.0.0.1.2.255"; }  ///
            if (obiscode == "BILLING Date")
            { data = "0.0.0.1.2.255"; }
            if (obiscode == "Meter RTC")///
            { data = "0.0.1.0.0.255"; }

            //if (obiscode == "00000d0000ff")
            //{ data = "ACTIVITY CALENDER"; }

            if (obiscode == "00000F0000FF")
            { data = "END BILLING PERIOD"; }

            if (obiscode == "0000160000FF")
            { data = "IEC HDLC setup"; }

            if (obiscode == "0000280000FF")
            { data = "CURRENT ASSOCIATION"; }

            if (obiscode == "0000280002FF")
            { data = "ASSOCIATION LS"; }

            //if (obiscode == "00002a0000ff")
            //{ data = "CL DEVICE NAME"; }

            if (obiscode == "CUMULATIVE TAMP COUNT")///
            { data = "0.0.94.91.0.255"; }

            if (obiscode == "Cumulative Power Failure Duration")///
            { data = "0.0.94.91.8.255"; }

            if (obiscode == "00005E5B09FF")
            { data = "METER TYPE"; }
            if (obiscode == "00002A0000FF")
            //   { data = "METER Make"; }
            { data = "Logical Device name"; }
            if (obiscode == "MeterSerialNo")///
            { data = "0.0.96.1.0.255"; }

            if (obiscode == "0000600101FF")
            { data = "MeterDetail"; }

            if (obiscode == "0000600104FF")
            { data = "MANUFACTURE YEAR"; }

            if (obiscode == "0000600200FF")
            { data = "Cumulative Programming Count"; }
            if (obiscode == "0000600700FF")
            { data = "Power Failures Count"; }
            if (obiscode == "0000600B00FF")
            { data = "VOLTAGE TAMP PROFILE"; }
            if (obiscode == "0000600B01FF")
            { data = "CURRENT TAMP EVENT"; }
            if (obiscode == "0000600B02FF")
            { data = "POWER TAMPER EVENT"; }
            if (obiscode == "0000600B03FF")
            { data = "TRANSACTION TAMP EVENT"; }
            if (obiscode == "0000600B04FF")
            { data = "OTHER TAMPER EVENT"; }
            if (obiscode == "0000600B05FF")
            { data = "NONROLLOVER TAMP EVENT"; }
            if (obiscode == "0000636200FF")
            { data = "VOLTAGE TAMPER LOG"; }
            if (obiscode == "0000636201FF")
            { data = "CURRENT TAMPER LOG"; }
            if (obiscode == "0000636202FF")
            { data = "POWER TAMPER LOG"; }
            if (obiscode == "0000636203FF")
            { data = "TRANSACTION TAMPER LOG"; }
            if (obiscode == "0000636204FF")
            { data = "OTHER TAMPER LOG"; }
            if (obiscode == "0000636205FF")
            { data = "NONROLLOVER TAMPER LOG"; }

            if (obiscode == "0100000200FF")
            { data = "MeterVersion"; }
            if (obiscode == "0100000402FF")
            { data = "CT RATIO"; }
            if (obiscode == "0100000403FF")
            { data = "PT RATIO"; }
            if (obiscode == "0100000800FF")
            { data = "Demand Period"; }
            if (obiscode == "0100000804FF")
            { data = "Profile Period"; }
            if (obiscode == "0100010700FF")
            { data = "Active Power (kW)"; }

            if (obiscode == "Block energy Kvarh-lag")  ///
            { data = "1.0.5.29.0.255"; }
            if (obiscode == "Block energy Kvarh-lead")///
            { data = "1.0.8.29.0.255"; }

            if (obiscode == "Cumulative Energy kWh(I)")//
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh(I)")//
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "0100030700FF")
            { data = "Signed Reactive Power-kVAr(+Lag,-Lead)"; }
            ///

            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ1(I)")//
            { data = "1.0.8.8.1.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ2(I)")//
            { data = "1.0.8.8.2.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ3(I)")//
            { data = "1.0.8.8.3.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ4(I)")//
            { data = "1.0.8.8.4.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ5(I)")//
            { data = "1.0.8.8.5.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ6(I)")//
            { data = "1.0.8.8.6.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ7(I)")//
            { data = "1.0.8.8.7.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ8(I)")//
            { data = "1.0.8.8.8.255"; }
            ///

            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ1(E)")//
            { data = "1.0.8.8.1.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ2(E)")//
            { data = "1.0.8.8.2.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ3(E)")//
            { data = "1.0.8.8.3.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ4(E)")//
            { data = "1.0.8.8.4.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ5(E)")//
            { data = "1.0.8.8.5.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ6(E)")//
            { data = "1.0.8.8.6.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ7(E)")//
            { data = "1.0.8.8.7.255"; }
            if (obiscode == "CUMM ENERGY KVARH LEAD-TZ8(E)")//
            { data = "1.0.8.8.8.255"; }

            if (obiscode == "0100090700FF")
            { data = "Apparent Power(KVA)"; }
            if (obiscode == "Cumulative Energy KVARH LAG(I)")//
            { data = "1.0.5.8.0.255"; }
            if (obiscode == "Cumulative Energy KVARH LEAD(I)")//
            { data = "1.0.8.8.0.255"; }
            if (obiscode == "Cumulative Energy KVARH LAG(E)")//
            { data = "1.0.7.8.0.255"; }
            if (obiscode == "Cumulative Energy KVARH LEAD(E)")//
            { data = "1.0.6.8.0.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ1")//
            { data = "1.0.5.8.1.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ2")//
            { data = "1.0.5.8.2.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ3")//
            { data = "1.0.5.8.3.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ4")//
            { data = "1.0.5.8.4.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ5")//
            { data = "1.0.5.8.5.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ6")//
            { data = "1.0.5.8.6.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ7")//
            { data = "1.0.5.8.7.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG-TZ8")//
            { data = "1.0.5.8.8.255"; }
            //if (obiscode == "01000D0700FF")
            //{ data = "INSTANT 3-PHASE PF"; }
            if (obiscode == "01000E0700FF")
            { data = "INSTANT FREQUENCY"; }
            if (obiscode == "Current Ir")///
            { data = "1.0.31.7.0.255"; }
            if (obiscode == "Voltage Vr")
            { data = "1.0.32.7.255"; }
            if (obiscode == "01001F1B00FF")
            { data = "Avg CURRENT(Ir)"; }
            if (obiscode == "0100201B00FF")
            { data = "Avg VOLTAGE(Vr)"; }
            if (obiscode == "System Power Factor(R-phase)")///
            { data = "1.0.33.7.0.255"; }
            if (obiscode == "Current Iy")
            { data = "1.0.51.7.0.255"; }
            if (obiscode == "Voltage Vy")
            { data = "1.0.52.7.0.255"; }
            if (obiscode == "0100331B00FF")
            { data = "Avg CURRENT(Iy)"; }
            if (obiscode == "0100341B00FF")
            { data = "Avg VOLTAGE(Vy)"; }
            if (obiscode == "System Power Factor(Y-phase)")
            { data = "1.0.53.7.0.255"; }
            if (obiscode == "Current Ib")
            { data = "1.0.71.7.0.255"; }
            if (obiscode == "Voltage Vb")//
            { data = "1.0.72.7.0.255"; }
            if (obiscode == "0100471B00FF")
            { data = "Avg CURRENT(Ib)"; }
            if (obiscode == "0100481B00FF")
            { data = "Avg VOLTAGE(Vb) "; }
            if (obiscode == "System Power Factor(B-phase)")///
            { data = "1.0.73.7.0.255"; }
            ///
            if (obiscode == "Average PF(I)")///
            { data = "1.0.13.0.0.255"; }
            if (obiscode == "Average PF(E)")///
            { data = "1.0.13.0.128.255"; }
            //
            if (obiscode == "01005E5B00FF")
            { data = "Instantaneous profile"; }
            if (obiscode == "01005E5B03FF")
            { data = "Instantaneous scaler profile"; }
            if (obiscode == "01005E5B04FF")
            { data = "LOAD SURVEY SCALER"; }
            if (obiscode == "01005E5B05FF")
            { data = "Day load PROFILE SCALER"; }
            if (obiscode == "01005E5B06FF")
            { data = "BILLING SCALER"; }
            if (obiscode == "01005E5B07FF")
            { data = "TAMPER SCALER"; }
            if (obiscode == "0100620100FF")
            { data = "BILLING PROFILE"; }
            if (obiscode == "0100630100FF")
            { data = "LOAD PROFILE"; }
            if (obiscode == "0100630200FF")
            { data = "Day load PROFILE"; }
            if (obiscode == "00000D0000FF")
            { data = "TOD Active"; }
            if (obiscode == "0000280001FF")
            { data = "ASSOCIATION"; }
            if (obiscode == "0000600102FF")
            { data = "DEVICE ID"; }
            if (obiscode == "0000290000FF")
            { data = "SAP ASSIGNMENT"; }
            if (obiscode == "Meter RTC")//
            { data = "0.0.1.0.0.255"; }
            if (obiscode == "01000C0700FF")
            { data = "Voltage"; }
            if (obiscode == "01000C1B00FF")
            { data = "Average Voltage"; }


            if (obiscode == "01000B0700FF")
            { data = "Phase Current"; }
            if (obiscode == "Neutral Current")///
            { data = "1.0.91.7.0.255"; }
            if (obiscode == "Signed Power Factor")///
            { data = "1.0.13.7.0.255"; }
            if (obiscode == "Frequency")//
            { data = "1.0.14.7.0.255"; }
            if (obiscode == "Apparent power (kVA)")//
            { data = "1.0.9.7.0.255"; }
            ///
            if (obiscode == "R-Ph Apparent Power")//
            { data = "1.0.29.7.0.255"; }
            if (obiscode == "Y-Ph Apparent Power")//
            { data = "1.0.49.7.0.255"; }
            if (obiscode == "B-Ph Apparent Power")//
            { data = "1.0.69.7.0.255"; }
            ////R-Ph Reactive Power
            if (obiscode == "R-Ph Active Power")//
            { data = "1.0.21.7.0.255"; }
            if (obiscode == "Y-Ph Active Power")//
            { data = "1.0.41.7.0.255"; }
            if (obiscode == "B-Ph Active Power")//
            { data = "1.0.61.7.0.255"; }
            //
            if (obiscode == "R-Ph Reactive Power")//
            { data = "1.0.23.7.0.255"; }
            if (obiscode == "Y-Ph Reactive Power")//
            { data = "1.0.43.7.0.255"; }
            if (obiscode == "B-Ph Reactive Power")//
            { data = "1.0.63.7.0.255"; }
            ///Signed Reactive Power-kVAr
            if (obiscode == "Signed Reactive Power-kVAr(+Lag,-Lead)")//
            { data = "1.0.3.7.0.255"; }
            if (obiscode == "Billing Date")//
            { data = "0.0.0.1.2.255"; }
            if (obiscode == "Power Failures Count")//
            { data = "0.0.96.7.0.255"; }
            if (obiscode == "Signed Active Power(+I,-E)")///
            { data = "1.0.1.7.0.255"; }
            if (obiscode == "Cumulative Energy kWh(I)")
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ1(I)")
            { data = "1.0.1.8.1.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ2(I)")
            { data = "1.0.1.8.2.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ3(I)")
            { data = "1.0.1.8.3.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ4(I)")
            { data = "1.0.1.8.4.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ5(I)")
            { data = "1.0.1.8.5.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ6(I)")
            { data = "1.0.1.8.6.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ7(I)")
            { data = "1.0.1.8.7.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ8(I)")
            { data = "1.0.1.8.8.255"; }
            if (obiscode == "Cumulative Energy kVAh(I)")
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ1(I)")
            { data = "1.0.9.8.1.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ2(I)")
            { data = "1.0.9.8.2.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ3(I)")
            { data = "1.0.9.8.3.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ4(I)")
            { data = "1.0.9.8.4.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ5(I)")
            { data = "1.0.9.8.5.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ6(I)")
            { data = "1.0.9.8.6.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ7(I)")
            { data = "1.0.9.8.7.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ8(I)")
            { data = "1.0.9.8.8.255"; }
            if (obiscode == "Maximum Demand - kW(I)")
            { data = "1.0.1.6.0.255"; }
            if (obiscode == "MD kW -Date & Time(I)")
            { data = "1.0.1.6.0.255"; }
            if (obiscode == "Maximum Demand kW-TZ1(I)")
            { data = "1.0.1.6.1.255"; }
            if (obiscode == "MD TZ1kW -Date & Time(I)")
            { data = "1.0.1.6.1.255"; }
            if (obiscode == "Maximum Demand kW-TZ2(I)")
            { data = "1.0.1.6.2.255"; }
            if (obiscode == "MD TZ2kW -Date & Time(I)")
            { data = "1.0.1.6.2.255"; }
            if (obiscode == "Maximum Demand kW-TZ3(I)")
            { data = "1.0.1.6.3.255"; }
            if (obiscode == "MD TZ3kW -Date & Time(I)")
            { data = "1.0.1.6.3.255"; }
            if (obiscode == "Maximum Demand kW-TZ4(I)")
            { data = "1.0.1.6.4.255"; }
            if (obiscode == "MD TZ4kW -Date & Time(I)")
            { data = "1.0.1.6.4.255"; }
            if (obiscode == "Maximum Demand kW-TZ5(I)")
            { data = "1.0.1.6.5.255"; }
            if (obiscode == "MD TZ5kW -Date & Time(I)")
            { data = "1.0.1.6.5.255"; }
            if (obiscode == "Maximum Demand kW-TZ6(I)")
            { data = "1.0.1.6.6.255"; }
            if (obiscode == "MD TZ6kW -Date & Time(I)")
            { data = "1.0.1.6.6.255"; }
            if (obiscode == "Maximum Demand kW-TZ7(I)")
            { data = "1.0.1.6.7.255"; }
            if (obiscode == "MD TZ7kW -Date & Time(I)")
            { data = "1.0.1.6.7.255"; }
            if (obiscode == "Maximum Demand kW-TZ8(I)")
            { data = "1.0.1.6.8.255"; }
            if (obiscode == "MD TZ8kW -Date & Time(I)")
            { data = "1.0.1.6.8.255"; }
            if (obiscode == "Maximum Demand -  kVA(I)")
            { data = "1.0.9.6.0.255"; }
            if (obiscode == "MD kVA  -Date & Time(I)")
            { data = "1.0.9.6.0.255"; }

            if (obiscode == "Maximum Demand kVA-TZ1(I)")
            { data = "1.0.9.6.1.255"; }
            if (obiscode == "MD TZ1kVA  -Date & Time(I)")
            { data = "1.0.9.6.1.255"; }
            if (obiscode == "Maximum Demand kVA-TZ2(I)")
            { data = "1.0.9.6.2.255"; }
            if (obiscode == "MD TZ2kVA  -Date & Time(I)")
            { data = "1.0.9.6.2.255"; }
            if (obiscode == "Maximum Demand kVA-TZ3(I)")
            { data = "1.0.9.6.3.255"; }
            if (obiscode == "MD TZ3kVA  -Date & Time(I)")
            { data = "1.0.9.6.3.255"; }
            if (obiscode == "Maximum Demand kVA-TZ4(I)")
            { data = "1.0.9.6.4.255"; }
            if (obiscode == "MD TZ4kVA  -Date & Time(I)")
            { data = "1.0.9.6.4.255"; }
            if (obiscode == "Maximum Demand kVA-TZ5(I)")
            { data = "1.0.9.6.5.255"; }
            if (obiscode == "MD TZ5kVA  -Date & Time(I)")
            { data = "1.0.9.6.5.255"; }
            if (obiscode == "Maximum Demand kVA-TZ6(I)")
            { data = "1.0.9.6.6.255"; }
            if (obiscode == "MD TZ6kVA  -Date & Time(I)")
            { data = "1.0.9.6.6.255"; }
            if (obiscode == "Maximum Demand kVA-TZ7(I)")
            { data = "1.0.9.6.7.255"; }
            if (obiscode == "MD TZ7kVA  -Date & Time(I)")
            { data = "1.0.9.6.7.255"; }
            if (obiscode == "Maximum Demand kVA-TZ8(I)")
            { data = "1.0.9.6.8.255"; }
            if (obiscode == "MD TZ8kVA  -Date & Time(I)")
            { data = "1.0.9.6.8.255"; }
            ////export//
            if (obiscode == "Cumulative Energy kWh(E)")
            { data = "1.0.2.8.0.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ1(E)")
            { data = "1.0.2.8.1.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ2(E)")
            { data = "1.0.2.8.2.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ3(E)")
            { data = "1.0.2.8.3.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ4(E)")
            { data = "1.0.2.8.4.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ5(E)")
            { data = "1.0.2.8.5.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ6(E)")
            { data = "1.0.2.8.6.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ7(E)")
            { data = "1.0.2.8.7.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ8(E)")
            { data = "1.0.2.8.8.255"; }
            if (obiscode == "Cumulative Energy kVAh(E)")
            { data = "1.0.10.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ1(E)")
            { data = "1.0.10.8.1.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ2(E)")
            { data = "1.0.10.8.2.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ3(E)")
            { data = "1.0.10.8.3.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ4(E)")
            { data = "1.0.10.8.4.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ5(E)")
            { data = "1.0.10.8.5.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ6(E)")
            { data = "1.0.10.8.6.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ7(E)")
            { data = "1.0.10.8.7.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ8(E)")
            { data = "1.0.10.8.8.255"; }
            if (obiscode == "Maximum Demand - kW(E)")
            { data = "1.0.2.6.0.255"; }
            if (obiscode == "MD kW -Date & Time(E)")
            { data = "1.0.2.6.0.255"; }
            if (obiscode == "Maximum Demand kW-TZ1(E)")
            { data = "1.0.2.6.1.255"; }
            if (obiscode == "MD TZ1kW -Date & Time(E)")
            { data = "1.0.2.6.1.255"; }
            if (obiscode == "Maximum Demand kW-TZ2(E)")
            { data = "1.0.2.6.2.255"; }
            if (obiscode == "MD TZ2kW -Date & Time(E)")
            { data = "1.0.2.6.2.255"; }
            if (obiscode == "Maximum Demand kW-TZ3(E)")
            { data = "1.0.2.6.3.255"; }
            if (obiscode == "MD TZ3kW -Date & Time(E)")
            { data = "1.0.2.6.3.255"; }
            if (obiscode == "Maximum Demand kW-TZ4(E)")
            { data = "1.0.2.6.4.255"; }
            if (obiscode == "MD TZ4kW -Date & Time(E)")
            { data = "1.0.2.6.4.255"; }
            if (obiscode == "Maximum Demand kW-TZ5(E)")
            { data = "1.0.2.6.5.255"; }
            if (obiscode == "MD TZ5kW -Date & Time(E)")
            { data = "1.0.2.6.5.255"; }
            if (obiscode == "Maximum Demand kW-TZ6(E)")
            { data = "1.0.2.6.6.255"; }
            if (obiscode == "MD TZ6kW -Date & Time(E)")
            { data = "1.0.2.6.6.255"; }
            if (obiscode == "Maximum Demand kW-TZ7(E)")
            { data = "1.0.2.6.7.255"; }
            if (obiscode == "MD TZ7kW -Date & Time(E)")
            { data = "1.0.2.6.7.255"; }
            if (obiscode == "Maximum Demand kW-TZ8(E)")
            { data = "1.0.2.6.8.255"; }
            if (obiscode == "MD TZ8kW -Date & Time(E)")
            { data = "1.0.2.6.8.255"; }
            if (obiscode == "Maximum Demand -  kVA(E)")
            { data = "1.0.10.6.0.255"; }
            if (obiscode == "MD kVA  -Date & Time(E)")
            { data = "1.0.10.6.0.255"; }

            if (obiscode == "Maximum Demand kVA-TZ1(E)")
            { data = "1.0.10.6.1.255"; }
            if (obiscode == "MD TZ1kVA  -Date & Time(E)")
            { data = "1.0.10.6.1.255"; }
            if (obiscode == "Maximum Demand kVA-TZ2(E)")
            { data = "1.0.10.6.2.255"; }
            if (obiscode == "MD TZ2kVA  -Date & Time(E)")
            { data = "1.0.10.6.2.255"; }
            if (obiscode == "Maximum Demand kVA-TZ3(E)")
            { data = "1.0.10.6.3.255"; }
            if (obiscode == "MD TZ3kVA  -Date & Time(E)")
            { data = "1.0.10.6.3.255"; }
            if (obiscode == "Maximum Demand kVA-TZ4(E)")
            { data = "1.0.10.6.4.255"; }
            if (obiscode == "MD TZ4kVA  -Date & Time(E)")
            { data = "1.0.10.6.4.255"; }
            if (obiscode == "Maximum Demand kVA-TZ5(E)")
            { data = "1.0.10.6.5.255"; }
            if (obiscode == "MD TZ5kVA  -Date & Time(E)")
            { data = "1.0.10.6.5.255"; }
            if (obiscode == "Maximum Demand kVA-TZ6(E)")
            { data = "1.0.10.6.6.255"; }
            if (obiscode == "MD TZ6kVA  -Date & Time(E)")
            { data = "1.0.10.6.6.255"; }
            if (obiscode == "Maximum Demand kVA-TZ7(E)")
            { data = "1.0.10.6.7.255"; }
            if (obiscode == "MD TZ7kVA  -Date & Time(E)")
            { data = "1.0.10.6.7.255"; }
            if (obiscode == "Maximum Demand kVA-TZ8(E)")
            { data = "1.0.10.6.8.255"; }
            if (obiscode == "MD TZ8kVA  -Date & Time(E)")
            { data = "1.0.10.6.8.255"; }
            ////
            if (obiscode == "Rising Demand - kW(I)")
            { data = "1.0.20.6.0.255"; }
            if (obiscode == "Rising Demand kW Time(I)")
            { data = "1.0.20.6.0.255"; }
            if (obiscode == "Rising Demand - kW(E)")
            { data = "1.0.21.6.0.255"; }
            if (obiscode == "Rising Demand kW Time(E)")
            { data = "1.0.21.6.0.255"; }
            //
            if (obiscode == "Rising Demand - kva(I)")
            { data = "1.0.30.6.0.255"; }
            if (obiscode == "Rising Demand kva Time(I)")
            { data = "1.0.30.6.0.255"; }
            if (obiscode == "Rising Demand - kva(E)")
            { data = "1.0.31.6.0.255"; }
            if (obiscode == "Rising Demand kva Time(E)")
            { data = "1.0.31.6.0.255"; }
            //Cumulative Kw MD(I)
            if (obiscode == "Cumulative Kw MD(I)")
            { data = "1.0.40.6.0.255"; }
            if (obiscode == "Cumulative Kw MD(E)")
            { data = "1.0.41.6.0.255"; }
            if (obiscode == "Cumulative Kva MD(I)")
            { data = "1.0.50.6.0.255"; }
            if (obiscode == "Cumulative Kva MD(E)")
            { data = "1.0.51.6.0.255"; }
            if (obiscode == "Cumulative Net kWh")
            { data = "1.0.16.8.0.255"; }
            if (obiscode == "Cumulative Net kVAH")
            { data = "1.0.20.6.10.255"; }
            if (obiscode == "00005E5B0EFF")
            { data = "POH"; }
            // if (obiscode == "Tamper Count")
            // { data = "0.0.254.251.0.255"; }//
            if (obiscode == "Cumulative Tamper Count")
            { data = "0.0.94.91.0.255"; }//
            if (obiscode == "00005E5BFBFF")
            { data = "Monthly Tamper Count"; }
            if (obiscode == "Cumulative Billing Count")///
            { data = "0.0.0.1.0.255"; }
            if (obiscode == "Cumulative Programming Count")///
            { data = "0.0.96.2.0.255"; }
            if (obiscode == "0100011D00FF")
            { data = "Block Kwh"; }
            if (obiscode == "0100091D00FF")
            { data = "Block Kvah"; }
            if (obiscode == "Average Power Factor for Billing Period")//
            { data = "1.0.13.0.0.255"; }
            if (obiscode == "Average PF for Billing Period Export")//
            { data = "1.0.13.0.128.255"; }
            if (obiscode == "01005E5B0EFF")
            { data = "Active ccurrent"; }
            if (obiscode == "Total power on time")//
            { data = "0.0.94.91.13.255"; }
            if (obiscode == "00000F0000FF")
            { data = "Billday"; }
            if (obiscode == "POH(RPh)")//
            { data = "0.0.94.91.252.255"; }
            if (obiscode == "POH(YPh)")//
            { data = "0.0.94.91.253.255"; }
            if (obiscode == "POH(BPh)")//
            { data = "0.0.94.91.254.255"; }
            if (obiscode == "MinVolatge")//
            { data = "1.0.12.254.0.255"; }
            if (obiscode == "Reset Billing Period")//
            { data = "0.0.96.7.128.255"; }
            if (obiscode == "Reset Mode")//
            { data = "0.128.173.128.128.255"; }
        }
        OleDbCommand cmd;
        string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\TANGEDCO_V1.0.1\\base.mdb;Jet OLEDB:Database Password=aewsiddhant";
        // string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        OleDbConnection con;
        string data;
        private void toolStripMenuItem1_Click(object sender, EventArgs e)
        {
            string g = dlsm.REPORT_VIEW1.mtrnoss;
            
            con = new OleDbConnection(ConnectionString);

            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";
            DataSet ds = new DataSet();

            if (g.ToString() != "" && g.ToString() != "All Meter" && g != null)
            {

                if (g.Length < 7)
                {


                    mtr = g.Substring(0, 6);
                    gg = g.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = g.Split(' ', '\r');

                    mtr = hh[0];
                    if (hh.Length > 2)
                    {
                        if (hh[2] == "")
                        {
                            gg = hh[1] + "  " + hh[3];
                        }
                        else
                        {
                            gg = hh[1] + " " + hh[2];
                        }
                    }
                    else
                    {
                        if (hh[1] == "")
                        {

                        }
                    }
                }
                con.Open();
                string sq = "SELECT * FROM UniMode1Auto";
                OleDbDataAdapter da = new OleDbDataAdapter(sq, con);
                da.Fill(ds, "checktable");
                if (ds.Tables["checktable"].Rows.Count > 0)
                {
                    //   string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                    //  OleDbCommand cmd1 = new OleDbCommand(query, con);
                    //  string checkindbill1 = (cmd1.ExecuteScalar().ToString());
                    string qy = "Select [Real Time Clock (Date and Time)] from UniMode1Auto where [Real Time Clock (Date and Time)] = '" + gg + "'";

                    OleDbCommand c1 = new OleDbCommand(qy, con);
                    string checkrtc = (c1.ExecuteScalar().ToString());


                    //checkrtc = checkrtc.Replace("DD/MM/YYYY HH:MM:SS", "");
                    if (checkrtc != gg)
                    {
                        string dbQy1 = "DELETE * FROM Unimode2";
                        cmd = new OleDbCommand(dbQy1, con);
                        cmd.ExecuteNonQuery();
                        string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                        OleDbCommand cmd1 = new OleDbCommand(query, con);
                        string checkindbill1 = (cmd1.ExecuteScalar().ToString());

                        string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql, con);
                        da.Fill(ds, "GeneralTbl");

                        string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing1");
                        string dbQy11 = "DELETE * FROM UniMode1Auto";
                        cmd = new OleDbCommand(dbQy11, con);
                        cmd.ExecuteNonQuery();
                        string dbQy12 = "DELETE * FROM UniMode2push";
                        cmd = new OleDbCommand(dbQy12, con);
                        cmd.ExecuteNonQuery();
                        string dbQy13 = "DELETE * FROM BiMode1Auto";
                        cmd = new OleDbCommand(dbQy13, con);
                        cmd.ExecuteNonQuery();
                        string dbQy14 = "DELETE * FROM BiMode2push";
                        cmd = new OleDbCommand(dbQy14, con);
                        cmd.ExecuteNonQuery();
                        string Ind = "INSERT INTO UniMode1Auto ([Index]) VALUES(" + checkindbill1.ToString() + ")";
                        cmd = new OleDbCommand(Ind, con);
                        cmd.ExecuteScalar();

                        Ind = "INSERT INTO UniMode2push ([Index]) VALUES(" + checkindbill1.ToString() + ")";
                        cmd = new OleDbCommand(Ind, con);
                        cmd.ExecuteScalar();
                        Ind = "INSERT INTO BiMode1Auto ([Index]) VALUES(" + checkindbill1.ToString() + ")";
                        cmd = new OleDbCommand(Ind, con);
                        cmd.ExecuteScalar();
                        Ind = "INSERT INTO BiMode2push ([Index]) VALUES(" + checkindbill1.ToString() + ")";
                        cmd = new OleDbCommand(Ind, con);
                        cmd.ExecuteScalar();


                        int u = 0;
                        string hissss = "Bill";
                        int Rnum = 0;

                        for (int Cnum = 0; Cnum < ds.Tables["Billing1"].Columns.Count; Cnum++)
                        {
                            string name = ds.Tables["Billing1"].Columns[Cnum].ColumnName.ToString();


                            if (name != "Index" && name != "Timesec")
                            {
                                if (name != "" && ds.Tables["Billing1"].Rows[Rnum][Cnum].ToString() != "")
                                {

                                    ObisCode(name);


                                    try
                                    {
                                        if (name == "Meter RTC")
                                        {
                                            query = "UPDATE UniMode1Auto SET [" + name + "]=('" + gg.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(query, con);
                                            cmd.ExecuteScalar();
                                        }
                                        else
                                        {

                                            query = "UPDATE UniMode1Auto SET [" + name + "]=('" + ds.Tables["Billing1"].Rows[Rnum][name].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(query, con);
                                            cmd.ExecuteScalar();
                                        }
                                    }
                                    catch (Exception o)
                                    {

                                    }
                                    try
                                    {
                                        if (name == "Meter RTC")
                                        {
                                            query = "UPDATE UniMode2push SET [" + name + "]=('" + gg + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(query, con);
                                            cmd.ExecuteScalar();
                                        }
                                        else
                                        {
                                            query = "UPDATE UniMode2push SET [" + name + "]=('" + ds.Tables["Billing1"].Rows[Rnum][name].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(query, con);
                                            cmd.ExecuteScalar();
                                        }
                                    }
                                    catch (Exception o)
                                    {

                                    }
                                    try
                                    {
                                        if (name == "Meter RTC")
                                        {
                                            query = "UPDATE BiMode1Auto SET [" + name + "]=('" + gg + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(query, con);
                                            cmd.ExecuteScalar();
                                        }
                                        else
                                        {
                                            query = "UPDATE BiMode1Auto SET [" + name + "]=('" + ds.Tables["Billing1"].Rows[Rnum][name].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(query, con);
                                            cmd.ExecuteScalar();
                                        }
                                    }
                                    catch (Exception o)
                                    {

                                    }
                                    try
                                    {
                                        if (name == "Meter RTC")
                                        {
                                            query = "UPDATE BiMode2push SET [" + name + "]=('" + gg + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(query, con);
                                            cmd.ExecuteScalar();
                                        }
                                        else
                                        {
                                            query = "UPDATE BiMode2push SET [" + name + "]=('" + ds.Tables["Billing1"].Rows[Rnum][name].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                            cmd = new OleDbCommand(query, con);
                                            cmd.ExecuteScalar();
                                        }
                                    }
                                    catch (Exception o)
                                    {

                                    }

                                }

                            }
                            // Bi1++;
                        }
                        string v = "OK";
                        query = "UPDATE UniMode2push SET [LCD Check]=('" + v.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                        cmd = new OleDbCommand(query, con);
                        cmd.ExecuteScalar();
                        query = "UPDATE BiMode2push SET [LCD Check]=('" + v.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                        cmd = new OleDbCommand(query, con);
                        cmd.ExecuteScalar();
                        // Bi1 = 1;
                        u++;
                        ds = new DataSet();
                        string[] arry = new string[13] { "Present", "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12" };

                        sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing12");
                        for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                        {


                            for (int Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                            {
                                string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                                // if (name != "History" && Rnum == 0 && name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "" && name != "Timesec")
                                // {

                                //  hissss = "Current Bill";
                                hissss = ds.Tables["Billing12"].Rows[Rnum]["History"].ToString();
                                // }

                                if (name != "History" && name != "Timesec")
                                {
                                    if (name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "")
                                    {
                                        ObisCode(name);
                                        if (hissss == "Present" && (name == "Cumulative Energy kWh(I)" || name == "Cumulative Energy kWh-TZ1(I)" || name == "Cumulative Energy kWh-TZ2(I)" || name == "Cumulative Energy kWh-TZ3(I)" || name == "Cumulative Energy kWh-TZ4(I)" || name == "Cumulative Energy kWh-TZ5(I)" || name == "Average Power Factor for Billing Period" || name == "Maximum Demand - kW(I)" || name == "Total power on time"))
                                        {

                                            string IndexValue = "UPDATE  UniMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                        if (hissss == "Present" && (name == "Cumulative Energy kWh(I)" || name == "Cumulative Energy kWh(E)" || name == "Cumulative Energy kWh-TZ1(I)" || name == "Cumulative Energy kWh-TZ1(E)" || name == "Cumulative Energy kWh-TZ2(I)" || name == "Cumulative Energy kWh-TZ2(E)" || name == "Cumulative Energy kWh-TZ3(I)" || name == "Cumulative Energy kWh-TZ3(E)" || name == "Cumulative Energy kWh-TZ4(I)" || name == "Cumulative Energy kWh-TZ4(E)" || name == "Cumulative Energy kWh-TZ5(I)" || name == "Cumulative Energy kWh-TZ5(E)" || name == "Average Power Factor for Billing Period" || name == "Average PF for Billing Period Export" || name == "Maximum Demand - kW(I)" || name == "Maximum Demand - kW(E)" || name == "Total power on time"))
                                        {

                                            string IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                        if (hissss == "H1" && (name == "Cumulative Energy kWh(I)" || name == "Cumulative Energy kWh-TZ1(I)" || name == "Cumulative Energy kWh-TZ2(I)" || name == "Cumulative Energy kWh-TZ3(I)" || name == "Cumulative Energy kWh-TZ4(I)" || name == "Cumulative Energy kWh-TZ5(I)" || name == "Average Power Factor for Billing Period" || name == "MD kW -Date & Time(I)" || name == "Maximum Demand - kW(I)" || name == "Total power on time" || name == "Cumulative Energy kVAh(I)"))
                                        {
                                            name = "H1 " + name;
                                            string IndexValue = "UPDATE  UniMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                            IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                        if (hissss == "H1" && (name == "Cumulative Energy kWh(E)" || name == "Cumulative Energy kWh-TZ1(E)" || name == "Cumulative Energy kWh-TZ2(E)" || name == "Cumulative Energy kWh-TZ3(E)" || name == "Cumulative Energy kWh-TZ4(E)" || name == "Cumulative Energy kWh-TZ5(E)" || name == "Average PF for Billing Period Export" || name == "MD kW -Date & Time(E)" || name == "Maximum Demand - kW(E)" || name == "Total power on time" || name == "Cumulative Energy kVAh(E)"))
                                        {
                                            name = "H1 " + name;
                                            string IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                        if (hissss == "H2" && (name == "Cumulative Energy kWh(I)" || name == "Average Power Factor for Billing Period" || name == "Maximum Demand - kW(I)" || name == "Total power on time" || name == "Cumulative Energy kVAh(I)"))
                                        {
                                            name = "H2 " + name;
                                            string IndexValue = "UPDATE  UniMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                            IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                        if (hissss == "H2" && (name == "Cumulative Energy kWh(E)" || name == "Average PF for Billing Period Export" || name == "Maximum Demand - kW(E)" || name == "Total power on time" || name == "Cumulative Energy kVAh(E)"))
                                        {
                                            name = "H2 " + name;
                                            string IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                    }

                                }
                                //  BillIndex1++;
                            }



                            u++;
                            //  hissss = "Bill" + u;

                        }

                    }
                }
                else
                {
                    string dbQy1 = "DELETE * FROM Unimode2";
                    cmd = new OleDbCommand(dbQy1, con);
                    cmd.ExecuteNonQuery();
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                    OleDbCommand cmd1 = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd1.ExecuteScalar().ToString());

                    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql, con);
                    da.Fill(ds, "GeneralTbl");

                    string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                    string dbQy11 = "DELETE * FROM UniMode1Auto";
                    cmd = new OleDbCommand(dbQy11, con);
                    cmd.ExecuteNonQuery();
                    string dbQy12 = "DELETE * FROM UniMode2push";
                    cmd = new OleDbCommand(dbQy12, con);
                    cmd.ExecuteNonQuery();
                    string dbQy13 = "DELETE * FROM BiMode1Auto";
                    cmd = new OleDbCommand(dbQy13, con);
                    cmd.ExecuteNonQuery();
                    string dbQy14 = "DELETE * FROM BiMode2push";
                    cmd = new OleDbCommand(dbQy14, con);
                    cmd.ExecuteNonQuery();
                    string Ind = "INSERT INTO UniMode1Auto ([Index]) VALUES(" + checkindbill1.ToString() + ")";
                    cmd = new OleDbCommand(Ind, con);
                    cmd.ExecuteScalar();

                    Ind = "INSERT INTO UniMode2push ([Index]) VALUES(" + checkindbill1.ToString() + ")";
                    cmd = new OleDbCommand(Ind, con);
                    cmd.ExecuteScalar();
                    Ind = "INSERT INTO BiMode1Auto ([Index]) VALUES(" + checkindbill1.ToString() + ")";
                    cmd = new OleDbCommand(Ind, con);
                    cmd.ExecuteScalar();
                    Ind = "INSERT INTO BiMode2push ([Index]) VALUES(" + checkindbill1.ToString() + ")";
                    cmd = new OleDbCommand(Ind, con);
                    cmd.ExecuteScalar();


                    int u = 0;
                    string hissss = "Bill";
                    int Rnum = 0;

                    for (int Cnum = 0; Cnum < ds.Tables["Billing1"].Columns.Count; Cnum++)
                    {
                        string name = ds.Tables["Billing1"].Columns[Cnum].ColumnName.ToString();


                        if (name != "Index" && name != "Timesec")
                        {
                            if (name != "" && ds.Tables["Billing1"].Rows[Rnum][Cnum].ToString() != "")
                            {

                                ObisCode(name);


                                try
                                {
                                    if (name == "Meter RTC")
                                    {
                                        query = "UPDATE UniMode1Auto SET [" + name + "]=('" + gg.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                    else
                                    {
                                        query = "UPDATE UniMode1Auto SET [" + name + "]=('" + ds.Tables["Billing1"].Rows[Rnum][name].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                }
                                catch (Exception o)
                                {

                                }
                                try
                                {
                                    if (name == "Meter RTC")
                                    {
                                        query = "UPDATE UniMode2push SET [" + name + "]=('" + gg.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                    else
                                    {
                                        query = "UPDATE UniMode2push SET [" + name + "]=('" + ds.Tables["Billing1"].Rows[Rnum][name].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                }
                                catch (Exception o)
                                {

                                }
                                try
                                {
                                    if (name == "Meter RTC")
                                    {
                                        query = "UPDATE BiMode1Auto SET [" + name + "]=('" + gg.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                    else
                                    {
                                        query = "UPDATE BiMode1Auto SET [" + name + "]=('" + ds.Tables["Billing1"].Rows[Rnum][name].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                }
                                catch (Exception o)
                                {

                                }
                                try
                                {
                                    if (name == "Meter RTC")
                                    {
                                        query = "UPDATE BiMode2push SET [" + name + "]=('" + gg.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                    else
                                    {
                                        query = "UPDATE BiMode2push SET [" + name + "]=('" + ds.Tables["Billing1"].Rows[Rnum][name].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                                        cmd = new OleDbCommand(query, con);
                                        cmd.ExecuteScalar();
                                    }
                                }
                                catch (Exception o)
                                {

                                }

                            }

                        }
                        // Bi1++;
                    }

                    // Bi1 = 1;
                    string v = "OK";
                    query = "UPDATE UniMode2push SET [LCD Check]=('" + v.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                    query = "UPDATE BiMode2push SET [LCD Check]=('" + v.ToString() + "') WHERE [Index]=(" + ds.Tables["Billing1"].Rows[Rnum]["Index"].ToString() + ")";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                    u++;
                    ds = new DataSet();
                    string[] arry = new string[13] { "Present", "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12" };

                    sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing12");
                    for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                    {

                        for (int Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                        {
                            string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                            // if (name != "History" && Rnum == 0 && name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "" && name != "Timesec")
                            //  {

                            //  hissss = "Current Bill";
                            hissss = ds.Tables["Billing12"].Rows[Rnum]["History"].ToString();
                            // }

                            if (name != "History" && name != "Timesec")
                            {
                                if (name != "" && ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() != "")
                                {

                                    ObisCode(name);

                                    if (hissss == "Present" && (name == "Cumulative Energy kWh(I)"|| name == "Average Power Factor for Billing Period" || name == "Maximum Demand - kW(I)" || name == "Total power on time"))
                                    {

                                        string IndexValue = "UPDATE  UniMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                    if (hissss == "Present" && (name == "Cumulative Energy kWh(I)" || name == "Cumulative Energy kWh(E)" || name == "Average Power Factor for Billing Period" || name == "Average PF for Billing Period Export" || name == "Maximum Demand - kW(I)" || name == "Maximum Demand - kW(E)" || name == "Total power on time"))
                                    {

                                        string IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                    if (hissss == "H1" && (name == "Cumulative Energy kWh(I)" || name == "Average Power Factor for Billing Period" || name == "MD kW -Date & Time(I)" || name == "Maximum Demand - kW(I)" || name == "Total power on time" || name == "Cumulative Energy kVAh(I)"))
                                    {
                                        name = "H1 " + name;
                                        string IndexValue = "UPDATE  UniMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                        IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                    if (hissss == "H1" && (name == "Cumulative Energy kWh(E)"  || name == "Average PF for Billing Period Export" || name == "MD kW -Date & Time(E)" || name == "Maximum Demand - kW(E)" || name == "Total power on time" || name == "Cumulative Energy kVAh(E)"))
                                    {
                                        name = "H1 " + name;
                                        string IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                    if (hissss == "H2" && (name == "Cumulative Energy kWh(I)" || name == "Average Power Factor for Billing Period" || name == "Maximum Demand - kW(I)" || name == "Total power on time" || name == "Cumulative Energy kVAh(I)"))
                                    {
                                        name = "H2 " + name;
                                        string IndexValue = "UPDATE  UniMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                        IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                    if (hissss == "H2" && (name == "Cumulative Energy kWh(E)" || name == "Average PF for Billing Period Export" || name == "Maximum Demand - kW(E)" || name == "Total power on time" || name == "Cumulative Energy kVAh(E)"))
                                    {
                                        name = "H2 " + name;
                                        string IndexValue = "UPDATE  BiMode2push SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum]["Index"].ToString() + ")";

                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                }

                            }
                            //  BillIndex1++;
                        }

                        u++;
                        //  hissss = "Bill" + u;
                    }
                }
            }
            else
            {
                MessageBox.Show("Plz select the meter from Report Page!!!!!!");
            }
            con.Close();
        }

        private void mode1ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string g = dlsm.REPORT_VIEW1.mtrnoss; ;
            con = new OleDbConnection(ConnectionString);
            con.Open();
            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";

            string[] hhh = new string[0];
            string[] ar = new string[1] { " " };

            hhh = g.Split(' ', '\r');

            mtr = hhh[0];
            if (hhh.Length > 2)
            {
                if (hhh[2] == "")
                {
                    gg = hhh[1] + "  " + hhh[3];
                }
                else
                {
                    gg = hhh[1] + " " + hhh[2];
                }
            }


            DataSet ds = new DataSet();
            Int32 checkindbill1 = 1;
            string sql1 = "SELECT * FROM UniMode1Auto WHERE [Index] = " + checkindbill1 + "";
            OleDbDataAdapter da = new OleDbDataAdapter(sql1, con);
            da.Fill(ds, "UniMode1Auto");
            string s1 = "SELECT * FROM Unimode1 WHERE [Index] = " + checkindbill1 + "";
            da = new OleDbDataAdapter(s1, con);
            da.Fill(ds, "Unimode1");
            if (ds.Tables["Unimode1"].Rows.Count > 0)
            {
                string checkmtr = ds.Tables["Unimode1"].Rows[0][2].ToString();
                string checkrtc = ds.Tables["Unimode1"].Rows[1][2].ToString().Replace("DD/MM/YYYY HH:MM:SS", "");
                if (checkmtr != mtr && checkrtc != gg)
                {
                    string dbQy1 = "DELETE * FROM Unimode1";
                    cmd = new OleDbCommand(dbQy1, con);
                    cmd.ExecuteNonQuery();
                    Int32 Bi1 = 1;
                    Int32 Rnum = 0;
                    for (int Cnum = 0; Cnum < ds.Tables["UniMode1Auto"].Columns.Count; Cnum++)
                    {
                        string name = ds.Tables["UniMode1Auto"].Columns[Cnum].ColumnName.ToString();


                        if (name != "Index")
                        {
                            if (name != "" && ds.Tables["UniMode1Auto"].Rows[Rnum][Cnum].ToString() != "")
                            {
                                string IndexValue = "INSERT INTO Unimode1 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string[] hh = new string[0];
                                string hhg = "";
                                if (name.Contains("H1 "))
                                {

                                    name = name.Replace("H1 ", "");

                                    ObisCode(name);

                                }
                                if (name.Contains("H2 "))
                                {

                                    name = name.Replace("H2 ", "");

                                    ObisCode(name);

                                }
                                else
                                {
                                    ObisCode(name);
                                }
                                IndexValue = "UPDATE  Unimode1 SET [Parameter]=('" + ds.Tables["UniMode1Auto"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                //ObisCode(name);

                                IndexValue = "UPDATE  Unimode1 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                IndexValue = "UPDATE  Unimode1 SET [Current Bill]=('" + ds.Tables["UniMode1Auto"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();

                            }
                            else
                            {
                                string IndexValue = "INSERT INTO Unimode1 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string[] hh = new string[0];
                                string hhg = "";
                                if (name.Contains("H1 "))
                                {

                                    name = name.Replace("H1 ", "");

                                    ObisCode(name);

                                }
                                if (name.Contains("H2 "))
                                {
                                    name = name.Replace("H2 ", "");
                                    ObisCode(name);
                                }
                                else
                                {
                                    ObisCode(name);
                                }
                                IndexValue = "UPDATE  Unimode1 SET [Parameter]=('" + ds.Tables["UniMode1Auto"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                //  ObisCode(name);

                                IndexValue = "UPDATE  Unimode1 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string vl = "Nil";
                                IndexValue = "UPDATE  Unimode1 SET [Current Bill]=('" + vl + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }

                        }
                        Bi1++;
                    }
                }
            }
            else
            {
                string dbQy1 = "DELETE * FROM Unimode1";
                cmd = new OleDbCommand(dbQy1, con);
                cmd.ExecuteNonQuery();
                Int32 Bi1 = 1;
                Int32 Rnum = 0;
                for (int Cnum = 0; Cnum < ds.Tables["UniMode1Auto"].Columns.Count; Cnum++)
                {
                    string name = ds.Tables["UniMode1Auto"].Columns[Cnum].ColumnName.ToString();


                    if (name != "Index")
                    {
                        if (name != "" && ds.Tables["UniMode1Auto"].Rows[Rnum][Cnum].ToString() != "")
                        {
                            string IndexValue = "INSERT INTO Unimode1 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] hh = new string[0];
                            string hhg = "";
                            if (name.Contains("H1 "))
                            {

                                name = name.Replace("H1 ", "");

                                ObisCode(name);

                            }
                            if (name.Contains("H2 "))
                            {

                                name = name.Replace("H2 ", "");

                                ObisCode(name);

                            }
                            else
                            {
                                ObisCode(name);
                            }
                            IndexValue = "UPDATE  Unimode1 SET [Parameter]=('" + ds.Tables["UniMode1Auto"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            //ObisCode(name);

                            IndexValue = "UPDATE  Unimode1 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            IndexValue = "UPDATE  Unimode1 SET [Current Bill]=('" + ds.Tables["UniMode1Auto"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();

                        }
                        else
                        {
                            string IndexValue = "INSERT INTO Unimode1 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] hh = new string[0];
                            string hhg = "";
                            if (name.Contains("H1 "))
                            {

                                name = name.Replace("H1 ", "");

                                ObisCode(name);

                            }
                            if (name.Contains("H2 "))
                            {

                                name = name.Replace("H2 ", "");

                                ObisCode(name);

                            }
                            else
                            {
                                ObisCode(name);
                            }
                            IndexValue = "UPDATE  Unimode1 SET [Parameter]=('" + ds.Tables["UniMode1Auto"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            //  ObisCode(name);

                            IndexValue = "UPDATE  Unimode1 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string vl = "Nil";
                            IndexValue = "UPDATE  Unimode1 SET [Current Bill]=('" + vl + "') WHERE [Index]=(" + ds.Tables["UniMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }
                    Bi1++;
                }
            }
            con.Close();
            string reporttype = "show";
            string mt = dlsm.REPORT_VIEW1.mtrnoss;
            string[] reports = new string[0];
            //  string mtrnoo = treeView1.SelectedNode.Text.ToString();
            string reportmode = "Uni-Directional MODE 1";

           // Viewer vv = new Viewer(reporttype, mt, reportmode);
           // vv.Show();
            

        }

        private void uniDirectionalModeToolStripMenuItem_Click(object sender, EventArgs e)
        {

        }

        private void mode2ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string g = dlsm.REPORT_VIEW1.mtrnoss; ;
            con = new OleDbConnection(ConnectionString);
            con.Open();
            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";

            string[] hhh = new string[0];
            string[] ar = new string[1] { " " };

            hhh = g.Split(' ', '\r');

            mtr = hhh[0];
            if (hhh.Length > 2)
            {
                if (hhh[2] == "")
                {
                    gg = hhh[1] + "  " + hhh[3];
                }
                else
                {
                    gg = hhh[1] + " " + hhh[2];
                }
            }
            Int32 checkindbill1 = 1;
            DataSet ds = new DataSet();
            string sql1 = "SELECT * FROM UniMode2push WHERE [Index] = " + checkindbill1 + "";
            OleDbDataAdapter da = new OleDbDataAdapter(sql1, con);
            da.Fill(ds, "UniMode2push");
            string s1 = "SELECT * FROM Unimode2 WHERE [Index] = " + checkindbill1 + "";
            da = new OleDbDataAdapter(s1, con);
            da.Fill(ds, "Unimode2");
            if (ds.Tables["Unimode2"].Rows.Count > 1)
            {
                string checkmtr = ds.Tables["Unimode2"].Rows[1][2].ToString();
                string checkrtc = ds.Tables["Unimode2"].Rows[2][2].ToString().Replace("DD/MM/YYYY HH:MM:SS", "");
                if (checkmtr != mtr && checkrtc != gg)
                {
                    string dbQy1 = "DELETE * FROM Unimode2";
                    cmd = new OleDbCommand(dbQy1, con);
                    cmd.ExecuteNonQuery();

                    Int32 Bi1 = 1;

                    Int32 Rnum = 0;
                    for (int Cnum = 0; Cnum < ds.Tables["UniMode2push"].Columns.Count; Cnum++)
                    {
                        string name = ds.Tables["UniMode2push"].Columns[Cnum].ColumnName.ToString();


                        if (name != "Index")
                        {
                            if (name != "" && ds.Tables["UniMode2push"].Rows[Rnum][Cnum].ToString() != "")
                            {
                                string IndexValue = "INSERT INTO Unimode2 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string[] hh = new string[0];
                                string hhg = "";
                                if (name.Contains("H1 "))
                                {

                                    name = name.Replace("H1 ", "");

                                    ObisCode(name);
                                    // name = "H1 "+

                                }
                                if (name.Contains("H2 "))
                                {

                                    name = name.Replace("H2 ", "");

                                    ObisCode(name);

                                }
                                else
                                {
                                    ObisCode(name);
                                }
                                IndexValue = "UPDATE  Unimode2 SET [Parameter]=('" + ds.Tables["UniMode2push"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                //  ObisCode(name);

                                IndexValue = "UPDATE  Unimode2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                IndexValue = "UPDATE  Unimode2 SET [Current Bill]=('" + ds.Tables["UniMode2push"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();

                            }
                            else
                            {
                                string IndexValue = "INSERT INTO Unimode2 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string[] hh = new string[0];
                                string hhg = "";
                                if (name.Contains("H1 "))
                                {
                                    name = name.Replace("H1 ", "");
                                    ObisCode(name);
                                }
                                if (name.Contains("H2 "))
                                {
                                    name = name.Replace("H2 ", "");
                                    ObisCode(name);
                                }
                                else
                                {
                                    ObisCode(name);
                                }
                                IndexValue = "UPDATE  Unimode2 SET [Parameter]=('" + ds.Tables["UniMode2push"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                //  ObisCode(name);

                                IndexValue = "UPDATE  Unimode2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string vl = "Nil";
                                IndexValue = "UPDATE  Unimode2 SET [Current Bill]=('" + vl + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }

                        }
                        Bi1++;
                    }
                }
            }
            else
            {
                string dbQy1 = "DELETE * FROM Unimode2";
                cmd = new OleDbCommand(dbQy1, con);
                cmd.ExecuteNonQuery();

                Int32 Bi1 = 1;

                Int32 Rnum = 0;
                for (int Cnum = 0; Cnum < ds.Tables["UniMode2push"].Columns.Count; Cnum++)
                {
                    string name = ds.Tables["UniMode2push"].Columns[Cnum].ColumnName.ToString();


                    if (name != "Index")
                    {
                        if (name != "" && ds.Tables["UniMode2push"].Rows[Rnum][Cnum].ToString() != "")
                        {
                            string IndexValue = "INSERT INTO Unimode2 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] hh = new string[0];
                            string hhg = "";
                            if (name.Contains("H1 "))
                            {

                                name = name.Replace("H1 ", "");

                                ObisCode(name);
                                // name = "H1 "+

                            }
                            if (name.Contains("H2 "))
                            {

                                name = name.Replace("H2 ", "");

                                ObisCode(name);

                            }
                            else
                            {
                                ObisCode(name);
                            }
                            IndexValue = "UPDATE  Unimode2 SET [Parameter]=('" + ds.Tables["UniMode2push"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            //  ObisCode(name);

                            IndexValue = "UPDATE  Unimode2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            IndexValue = "UPDATE  Unimode2 SET [Current Bill]=('" + ds.Tables["UniMode2push"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();

                        }
                        else
                        {
                            string IndexValue = "INSERT INTO Unimode2 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] hh = new string[0];
                            string hhg = "";
                            if (name.Contains("H1 "))
                            {

                                name = name.Replace("H1 ", "");

                                ObisCode(name);

                            }
                            if (name.Contains("H2 "))
                            {

                                name = name.Replace("H2 ", "");

                                ObisCode(name);

                            }
                            else
                            {
                                ObisCode(name);
                            }
                            IndexValue = "UPDATE  Unimode2 SET [Parameter]=('" + ds.Tables["UniMode2push"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            //  ObisCode(name);

                            IndexValue = "UPDATE  Unimode2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string vl = "Nil";
                            IndexValue = "UPDATE  Unimode2 SET [Current Bill]=('" + vl + "') WHERE [Index]=(" + ds.Tables["UniMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }
                    Bi1++;
                }
            }
            con.Close();
          
            string reporttype = "Show";
            string mt = dlsm.REPORT_VIEW1.mtrnoss;
            string reportmode = "Uni-Directional MODE 2";
           // Viewer vv = new Viewer(reporttype, mt, reportmode);
           // vv.Show();
        }

        private void mode3ToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string reporttype = "Show";
            string mtr = dlsm.REPORT_VIEW1.mtrnoss;
            string reportmode = "Uni-Directional MODE 3";
          //  Viewer vv = new Viewer(reporttype, mtr, reportmode);
          //  vv.Show();
        }

        private void modeToolStripMenuItem_Click(object sender, EventArgs e)
        {
            string g = dlsm.REPORT_VIEW1.mtrnoss; ;
            con = new OleDbConnection(ConnectionString);
            con.Open();
            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";

            string[] hhh = new string[0];
            string[] ar = new string[1] { " " };

            hhh = g.Split(' ', '\r');

            mtr = hhh[0];
            if (hhh.Length > 2)
            {
                if (hhh[2] == "")
                {
                    gg = hhh[1] + "  " + hhh[3];
                }
                else
                {
                    gg = hhh[1] + " " + hhh[2];
                }
            }
            Int32 checkindbill1 = 1;
            DataSet ds = new DataSet();
            //string   sql1 = "SELECT * FROM BiMode2push WHERE [Index] = " + checkindbill1 + "";
            //OleDbDataAdapter da = new OleDbDataAdapter(sql1, con);
            //  da.Fill(ds, "BiMode2push");
            //  sql1 = "SELECT * FROM BiMode1Auto WHERE [Index] = " + checkindbill1 + "";
            //  da = new OleDbDataAdapter(sql1, con);
            //  da.Fill(ds, "BiMode1Auto");
            //string  dbQy1 = "DELETE * FROM Bimode1";
            //  cmd = new OleDbCommand(dbQy1, con);
            //  cmd.ExecuteNonQuery();
            //  dbQy1 = "DELETE * FROM Bimode2";
            //  cmd = new OleDbCommand(dbQy1, con);
            //  cmd.ExecuteNonQuery();

            string sql1 = "SELECT * FROM BiMode1Auto WHERE [Index] = " + checkindbill1 + "";
            OleDbDataAdapter da = new OleDbDataAdapter(sql1, con);
            da.Fill(ds, "BiMode1Auto");
            string s1 = "SELECT * FROM Bimode1 WHERE [Index] = " + checkindbill1 + "";
            da = new OleDbDataAdapter(s1, con);
            da.Fill(ds, "Bimode1");
            if (ds.Tables["Bimode1"].Rows.Count > 1)
            {
                string checkmtr = ds.Tables["Bimode1"].Rows[0][2].ToString();
                string checkrtc = ds.Tables["Bimode1"].Rows[1][2].ToString().Replace("DD/MM/YYYY HH:MM:SS", "");
                if (checkmtr != mtr && checkrtc != gg)
                {
                    string dbQy1 = "DELETE * FROM Bimode1";
                    cmd = new OleDbCommand(dbQy1, con);
                    cmd.ExecuteNonQuery();
                    Int32 Bi1 = 1;
                    Int32 Rnum = 0;
                    for (int Cnum = 0; Cnum < ds.Tables["BiMode1Auto"].Columns.Count; Cnum++)
                    {
                        string name = ds.Tables["BiMode1Auto"].Columns[Cnum].ColumnName.ToString();


                        if (name != "Index")
                        {
                            if (name != "" && ds.Tables["BiMode1Auto"].Rows[Rnum][Cnum].ToString() != "")
                            {
                                string IndexValue = "INSERT INTO Bimode1 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string[] hh = new string[0];
                                string hhg = "";
                                if (name.Contains("H1 "))
                                {

                                    name = name.Replace("H1 ", "");

                                    ObisCode(name);

                                }
                                if (name.Contains("H2 "))
                                {

                                    name = name.Replace("H2 ", "");

                                    ObisCode(name);

                                }
                                else
                                {
                                    ObisCode(name);
                                }
                                IndexValue = "UPDATE  Bimode1 SET [Parameter]=('" + ds.Tables["BiMode1Auto"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                //   ObisCode(name);

                                IndexValue = "UPDATE  Bimode1 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                IndexValue = "UPDATE  Bimode1 SET [Current Bill]=('" + ds.Tables["BiMode1Auto"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();

                            }
                            else
                            {
                                string IndexValue = "INSERT INTO Bimode1 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string[] hh = new string[0];
                                string hhg = "";
                                if (name.Contains("H1 "))
                                {

                                    name = name.Replace("H1 ", "");

                                    ObisCode(name);

                                }
                                if (name.Contains("H2 "))
                                {

                                    name = name.Replace("H2 ", "");

                                    ObisCode(name);

                                }
                                else
                                {
                                    ObisCode(name);
                                }
                                IndexValue = "UPDATE  Bimode1 SET [Parameter]=('" + ds.Tables["BiMode1Auto"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                //  ObisCode(name);

                                IndexValue = "UPDATE  Bimode1 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string vl = "Nil";
                                IndexValue = "UPDATE  Bimode1 SET [Current Bill]=('" + vl + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }

                        }
                        Bi1++;
                    }
                }
            }
            else
            {
                string dbQy1 = "DELETE * FROM Bimode1";
                cmd = new OleDbCommand(dbQy1, con);
                cmd.ExecuteNonQuery();
                Int32 Bi1 = 1;
                Int32 Rnum = 0;
                for (int Cnum = 0; Cnum < ds.Tables["BiMode1Auto"].Columns.Count; Cnum++)
                {
                    string name = ds.Tables["BiMode1Auto"].Columns[Cnum].ColumnName.ToString();


                    if (name != "Index")
                    {
                        if (name != "" && ds.Tables["BiMode1Auto"].Rows[Rnum][Cnum].ToString() != "")
                        {
                            string IndexValue = "INSERT INTO Bimode1 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] hh = new string[0];
                            string hhg = "";
                            if (name.Contains("H1 "))
                            {

                                name = name.Replace("H1 ", "");

                                ObisCode(name);

                            }
                            if (name.Contains("H2 "))
                            {

                                name = name.Replace("H2 ", "");

                                ObisCode(name);

                            }
                            else
                            {
                                ObisCode(name);
                            }
                            IndexValue = "UPDATE  Bimode1 SET [Parameter]=('" + ds.Tables["BiMode1Auto"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            //   ObisCode(name);

                            IndexValue = "UPDATE  Bimode1 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            IndexValue = "UPDATE  Bimode1 SET [Current Bill]=('" + ds.Tables["BiMode1Auto"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();

                        }
                        else
                        {
                            string IndexValue = "INSERT INTO Bimode1 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] hh = new string[0];
                            string hhg = "";
                            if (name.Contains("H1 "))
                            {

                                name = name.Replace("H1 ", "");

                                ObisCode(name);

                            }
                            if (name.Contains("H2 "))
                            {

                                name = name.Replace("H2 ", "");

                                ObisCode(name);

                            }
                            else
                            {
                                ObisCode(name);
                            }
                            IndexValue = "UPDATE  Bimode1 SET [Parameter]=('" + ds.Tables["BiMode1Auto"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            //  ObisCode(name);

                            IndexValue = "UPDATE  Bimode1 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string vl = "Nil";
                            IndexValue = "UPDATE  Bimode1 SET [Current Bill]=('" + vl + "') WHERE [Index]=(" + ds.Tables["BiMode1Auto"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }
                    Bi1++;
                }
            }
            con.Close();
            
            string reporttype = "Show";
            string mt = dlsm.REPORT_VIEW1.mtrnoss;
            string reportmode = "Bi-Directional MODE 1";
           // Viewer vv = new Viewer(reporttype, mt, reportmode);
           // vv.Show();
        }

        private void mode2ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            
            string g = dlsm.REPORT_VIEW1.mtrnoss; ;
            con = new OleDbConnection(ConnectionString);
            con.Open();
            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";

            string[] hhh = new string[0];
            string[] ar = new string[1] { " " };

            hhh = g.Split(' ', '\r');

            mtr = hhh[0];
            if (hhh.Length > 2)
            {
                if (hhh[2] == "")
                {
                    gg = hhh[1] + "  " + hhh[3];
                }
                else
                {
                    gg = hhh[1] + " " + hhh[2];
                }
            }
            Int32 checkindbill1 = 1;
            DataSet ds = new DataSet();
         

            string sql1 = "SELECT * FROM BiMode2push WHERE [Index] = " + checkindbill1 + "";
            OleDbDataAdapter da = new OleDbDataAdapter(sql1, con);
            da.Fill(ds, "BiMode2push");
            string s1 = "SELECT * FROM Bimode2 WHERE [Index] = " + checkindbill1 + "";
            da = new OleDbDataAdapter(s1, con);
            da.Fill(ds, "Bimode2");
            if (ds.Tables["Bimode2"].Rows.Count > 1)
            {
                string checkmtr = ds.Tables["Bimode2"].Rows[0][2].ToString();
                string checkrtc = ds.Tables["Bimode2"].Rows[1][2].ToString().Replace("DD/MM/YYYY HH:MM:SS", "");
                if (checkmtr != mtr && checkrtc != gg)
                {
                    string dbQy1 = "DELETE * FROM Bimode2";
                    cmd = new OleDbCommand(dbQy1, con);
                    cmd.ExecuteNonQuery();
                    Int32 Bi1 = 1;
                    Int32 Rnum = 0;
                    for (int Cnum = 0; Cnum < ds.Tables["BiMode2push"].Columns.Count; Cnum++)
                    {
                        string name = ds.Tables["BiMode2push"].Columns[Cnum].ColumnName.ToString();


                        if (name != "Index")
                        {
                            if (name != "" && ds.Tables["BiMode2push"].Rows[Rnum][Cnum].ToString() != "")
                            {
                                string IndexValue = "INSERT INTO Bimode2 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string[] hh = new string[0];
                                string hhg = "";
                                if (name.Contains("H1 "))
                                {

                                    name = name.Replace("H1 ", "");

                                    ObisCode(name);

                                }
                                if (name.Contains("H2 "))
                                {

                                    name = name.Replace("H2 ", "");

                                    ObisCode(name);

                                }
                                else
                                {
                                    ObisCode(name);
                                }
                                IndexValue = "UPDATE  Bimode2 SET [Parameter]=('" + ds.Tables["BiMode2push"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                //  ObisCode(name);

                                IndexValue = "UPDATE  Bimode2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                IndexValue = "UPDATE  Bimode2 SET [Current Bill]=('" + ds.Tables["BiMode2push"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();

                            }
                            else
                            {
                                string IndexValue = "INSERT INTO Bimode2 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string[] hh = new string[0];
                                string hhg = "";
                                if (name.Contains("H1 "))
                                {

                                    name = name.Replace("H1 ", "");

                                    ObisCode(name);

                                }
                                if (name.Contains("H2 "))
                                {

                                    name = name.Replace("H2 ", "");

                                    ObisCode(name);

                                }
                                else
                                {
                                    ObisCode(name);
                                }
                                IndexValue = "UPDATE  Bimode2 SET [Parameter]=('" + ds.Tables["BiMode2push"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                //  ObisCode(name);

                                IndexValue = "UPDATE  Bimode2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                string vl = "Nil";
                                IndexValue = "UPDATE  Bimode2 SET [Current Bill]=('" + vl + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                            }

                        }
                        Bi1++;
                    }
                }
            }
            else
            {
                string dbQy1 = "DELETE * FROM Bimode2";
                cmd = new OleDbCommand(dbQy1, con);
                cmd.ExecuteNonQuery();
                Int32 Bi1 = 1;
                Int32 Rnum = 0;
                for (int Cnum = 0; Cnum < ds.Tables["BiMode2push"].Columns.Count; Cnum++)
                {
                    string name = ds.Tables["BiMode2push"].Columns[Cnum].ColumnName.ToString();


                    if (name != "Index")
                    {
                        if (name != "" && ds.Tables["BiMode2push"].Rows[Rnum][Cnum].ToString() != "")
                        {
                            string IndexValue = "INSERT INTO Bimode2 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] hh = new string[0];
                            string hhg = "";
                            if (name.Contains("H1 "))
                            {

                                name = name.Replace("H1 ", "");

                                ObisCode(name);

                            }
                            if (name.Contains("H2 "))
                            {

                                name = name.Replace("H2 ", "");

                                ObisCode(name);

                            }
                            else
                            {
                                ObisCode(name);
                            }
                            IndexValue = "UPDATE  Bimode2 SET [Parameter]=('" + ds.Tables["BiMode2push"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            //  ObisCode(name);

                            IndexValue = "UPDATE  Bimode2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            IndexValue = "UPDATE  Bimode2 SET [Current Bill]=('" + ds.Tables["BiMode2push"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();

                        }
                        else
                        {
                            string IndexValue = "INSERT INTO Bimode2 ([Temp_Index],[Index]) VALUES(" + Bi1 + "," + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ")";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string[] hh = new string[0];
                            string hhg = "";
                            if (name.Contains("H1 "))
                            {

                                name = name.Replace("H1 ", "");

                                ObisCode(name);

                            }
                            if (name.Contains("H2 "))
                            {

                                name = name.Replace("H2 ", "");

                                ObisCode(name);

                            }
                            else
                            {
                                ObisCode(name);
                            }
                            IndexValue = "UPDATE  Bimode2 SET [Parameter]=('" + ds.Tables["BiMode2push"].Columns[Cnum].ColumnName.ToString() + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            //  ObisCode(name);

                            IndexValue = "UPDATE  Bimode2 SET [Obsiscode]=('" + data + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                            string vl = "Nil";
                            IndexValue = "UPDATE  Bimode2 SET [Current Bill]=('" + vl + "') WHERE [Index]=(" + ds.Tables["BiMode2push"].Rows[Rnum]["Index"].ToString() + ") and [Temp_Index] = (" + Bi1 + ")";

                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();
                        }

                    }
                    Bi1++;
                }
            }
            con.Close();
            string reporttype = "Show";
            string mt = dlsm.REPORT_VIEW1.mtrnoss;
            string reportmode = "Bi-Directional MODE 2";
          //  Viewer vv = new Viewer(reporttype, mt, reportmode);
          //  vv.Show();
        }

        private void mode3ToolStripMenuItem1_Click(object sender, EventArgs e)
        {
            string reporttype = "Show";
            string mtr = dlsm.REPORT_VIEW1.mtrnoss;
            string reportmode = "Bi-Directional MODE 3";
          //  Viewer vv = new Viewer(reporttype, mtr, reportmode);
          //  vv.Show();
        }

        private void compareMeterToolStripMenuItem_Click(object sender, EventArgs e)
        {
            Meter_Analyser cP = new Meter_Analyser();
            cP.Show();
        }

        private void viewToolStripMenuItem_Click(object sender, EventArgs e)
        {
            REPORT_VIEW1 newMDIChild = new REPORT_VIEW1(Boardd);
            // Set the Parent Form of the Child window.
            newMDIChild.MdiParent = this;
            // Display the new form.
            newMDIChild.Show();
        }

        private void accuracyTestToolStripMenuItem_Click(object sender, EventArgs e)
        {
          
            //AccuracyTest cP = new Form1();
            //cP.Show();
        }

        private void displaySettingToolStripMenuItem_Click(object sender, EventArgs e)
        {
            display cp = new display();
            cp.Show();
           //cP = new Form1();
           // cP.Show();
        }
    }
}

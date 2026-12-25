using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using System.IO.Ports;
using System.Data.OleDb;
using System.IO;
using System.Diagnostics;
using CrystalDecisions.CrystalReports.Engine;
using Excel = Microsoft.Office.Interop.Excel;
using CrystalDecisions.CrystalReports;
using CrystalDecisions.Shared;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Reflection;
using NewProtoBCS;


namespace dlsm
{
    public partial class Report_Page : Form
    {
        public Report_Page()
        {
            InitializeComponent();
        }
        string mtrrtc = "", mtrrtc1 = "", cmmtr = "";
      //  string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\AEWDLMS\\AewDLMSBase.mdb;Jet OLEDB:Database Password=dcdtripurary";
        // string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\Ordain_V1.1.10\\base.mdb;Jet OLEDB:Database Password=aewsiddhant";
        // string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        OleDbConnection con;
        OleDbCommand cmd;
        string data;
        string obsiatt;
        public void ObisCodeunit(string obiscode)
        {
            data = "";
            if (obiscode == "Category")
            { data = "0.0.94.91.11.255"; }
            if (obiscode == "selfDiagnostic")
            { data = "1.0.96.5.0.255"; }
            if (obiscode == "Phase Sequence")
            { data = "1.0.96.5.1.255"; }
            if (obiscode == "Voltage Sequence")
            { data = "1.0.96.5.2.255"; }
            if (obiscode == "Meter Rating")
            { data = "0.0.94.91.12.255"; }
            if (obiscode == "BILLING PERIOD COUNTER")
            { data = "0.0.0.1.0.255"; }
            if (obiscode == "AVAILABLE BILLINGPERIOD")
            { data = "0.0.0.1.1.255"; }

            if (obiscode == "BILLING PERIOD")
            { data = "0.0.0.1.2.255"; }  ///
            if (obiscode == "BILLING Date")
            { data = "0.0.0.1.2.255"; }
            if (obiscode == "0000010000FF")
            { data = "Real Time Clock (Date and Time)"; }

            //if (obiscode == "00000d0000ff")
            //{ data = "ACTIVITY CALENDER"; }

            if (obiscode == "END BILLING PERIOD")
            { data = "0.0.15.0.0.255"; }

            if (obiscode == "IEC HDLC setup")
            { data = "0.0.22.0.0.255"; }

            if (obiscode == "CURRENT ASSOCIATION")
            { data = "0.0.40.0.0.255"; }

            if (obiscode == "ASSOCIATION LS")
            { data = "0.0.40.0.2.255"; }

            //if (obiscode == "00002a0000ff")
            //{ data = "CL DEVICE NAME"; }

            if (obiscode == "CUMULATIVE TAMP COUNT")
            { data = "0.0.94.91.0.255"; }

            if (obiscode == "POWER FAILURE DURATION")
            { data = "0.0.94.91.8.255"; }

            if (obiscode == "METER TYPE")
            { data = "0.0.94.91.9.255"; }
            if (obiscode == "Logical Device name")
            //   { data = "METER Make"; }
            { data = "0.0.42.0.0.255"; }
            if (obiscode == "MeterSerialNo")
            { data = "0.0.96.1.0.255"; }

            if (obiscode == "MeterDetail")
            { data = "0.0.96.1.1.255"; }

            if (obiscode == "MANUFACTURE YEAR")
            { data = "0.0.96.1.4.255"; }

            if (obiscode == "PROGRAMING COUNT")
            { data = "0.0.96.2.0.255"; }
            if (obiscode == "POWER FAILURES COUNT 3P")
            { data = "0.0.96.7.0.255"; }
            if (obiscode == "VOLTAGE TAMP PROFILE")
            { data = "0.0.96.11.0.255"; }
            if (obiscode == "CURRENT TAMP EVENT")
            { data = "0.0.96.11.1.255"; }
            if (obiscode == "POWER TAMPER EVENT")
            { data = "0.0.96.11.2.255"; }
            if (obiscode == "TRANSACTION TAMP EVENT")
            { data = "0.0.96.11.3.255"; }
            if (obiscode == "OTHER TAMPER EVENT")
            { data = "0.0.96.11.4.255"; }
            if (obiscode == "NONROLLOVER TAMP EVENT")
            { data = "0.0.96.11.5.255"; }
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

            if (obiscode == "MeterVersion")
            { data = "1.0.0.2.0.255"; }
            if (obiscode == "CT RATIO")
            { data = "1.0.0.4.2.255"; }
            if (obiscode == "PT RATIO")
            { data = "1.0.0.4.3.255"; }
            if (obiscode == "Demand Period")
            { data = "1.0.0.8.0.255"; }
            if (obiscode == "Profile Period")
            { data = "1.0.0.8.4.255"; }
            if (obiscode == "Active Power (kW)")
            { data = "1.0.1.7.0.255"; }

            if (obiscode == "Block energy Kvarh-lag")  ///
            { data = "1.0.5.29.0.255"; }
            if (obiscode == "Block energy Kvarh-lead")///
            { data = "1.0.8.29.0.255"; }

            if (obiscode == "Cumulative Energy kWh")//
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh")//
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "0100030700FF")
            { data = "REACTIVE POWER(Kvar)"; }

            if (obiscode == "CUMM ENERGY KVARH LEAD")//
            { data = "1.0.8.8.0.255"; }
            if (obiscode == "APPARENT POWER(KVA)")
            { data = "1.0.9.7.0.255"; }
            if (obiscode == "CUMM ENERGY KVARH LAG")//
            { data = "1.0.5.8.0.255"; }
            //if (obiscode == "01000D0700FF")
            //{ data = "INSTANT 3-PHASE PF"; }
            if (obiscode == "INSTANT FREQUENCY")
            { data = "1.0.14.7.0.255"; }
            if (obiscode == "CURRENT(Ir)")
            { data = "1.0.31.7.0.255"; }
            if (obiscode == "VOLTAGE(Vr)")
            { data = "1.0.32.7.0.255"; }
            if (obiscode == "Avg CURRENT(Ir)")
            { data = "1.0.31.27.0.255"; }
            if (obiscode == "Avg VOLTAGE(Vr)")
            { data = "1.0.32.27.0.255"; }
            if (obiscode == "SIGNED PF(R-PHASE)")
            { data = "1.0.33.7.0.255"; }
            if (obiscode == "CURRENT(Iy)")
            { data = "1.0.51.7.0.255"; }
            if (obiscode == "VOLTAGE(Vy)")
            { data = "1.0.52.7.0.255"; }
            if (obiscode == "Avg CURRENT(Iy)")
            { data = "1.0.51.27.0.255"; }
            if (obiscode == "Avg VOLTAGE(Vy)")
            { data = "1.0.52.27.00.255"; }
            if (obiscode == "SIGNED PF(Y-PHASE)")
            { data = "1.0.53.7.0.255"; }
            if (obiscode == "CURRENT(Ib)")
            { data = "1.0.71.7.0.255"; }
            if (obiscode == "VOLTAGE(Vb)")
            { data = "1.0.72.7.0.255"; }
            if (obiscode == "Avg CURRENT(Ib)")
            { data = "1.0.71.27.0.255"; }
            if (obiscode == "Avg VOLTAGE(Vb)")
            { data = "1.0.72.27.0.255"; }
            if (obiscode == "SIGNED PF(B-PHASE)")
            { data = "1.0.73.7.0.255"; }

            if (obiscode == "Instantaneous profile")
            { data = "1.0.94.91.0.255"; }
            if (obiscode == "Instantaneous scaler profile")
            { data = "1.0.94.91.3.255"; }
            if (obiscode == "LOAD SURVEY SCALER")
            { data = "1.0.94.91.4.255"; }
            if (obiscode == "Day load PROFILE SCALER")
            { data = "1.0.94.91.5.255"; }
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
            if (obiscode == "Real Time Clock (Date and Time)")
            { data = "0.0.1.0.0.255"; }
            if (obiscode == "Voltage")
            { data = "1.0.12.7.0.255"; }
            if (obiscode == "Average Voltage")
            { data = "1.0.193.176.255"; }


            if (obiscode == "Phase Current")
            { data = "1.0.11.7.0.255"; }
            if (obiscode == "Neutral Current")
            { data = "1.0.91.0.0.255"; }
            if (obiscode == "Power Factor")
            { data = "1.0.13.7.0.255"; }
            if (obiscode == "Frequency")
            { data = "1.0.14.7.0.255"; }
            if (obiscode == "Apparent power")
            { data = "1.0.9.7.0.255"; }
            if (obiscode == "Active power")
            { data = "1.0.1.7.0.255"; }
            if (obiscode == "Cumulative Energy kWh")
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ1")
            { data = "1.0.1.8.1.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ2")
            { data = "1.0.1.8.2.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ3")
            { data = "1.0.1.8.3.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ4")
            { data = "1.0.1.8.4.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ5")
            { data = "1.0.1.8.5.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ6")
            { data = "1.0.1.8.6.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ7")
            { data = "1.0.1.8.7.255"; }
            if (obiscode == "Cumulative Energy kWh-TZ8")
            { data = "1.0.1.8.8.255"; }
            if (obiscode == "Cumulative Energy kVAh")
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ1")
            { data = "1.0.9.8.1.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ2")
            { data = "1.0.9.8.2.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ3")
            { data = "1.0.9.8.3.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ4")
            { data = "1.0.9.8.4.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ5")
            { data = "1.0.9.8.5.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ6")
            { data = "1.0.9.8.6.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ7")
            { data = "1.0.9.8.7.255"; }
            if (obiscode == "Cumulative Energy kVAh-TZ8")
            { data = "1.0.9.8.8.255"; }
            if (obiscode == "Maximum Demand - kW")
            { data = "1.0.1.6.0.255"; }
            if (obiscode == "MD kW -Date & Time")
            { data = "1.0.1.6.0.255"; }
            if (obiscode == "Maximum Demand kW-TZ1")
            { data = "1.0.1.6.1.255"; }
            if (obiscode == "MD TZ1kW -Date & Time")
            { data = "1.0.1.6.1.255"; }
            if (obiscode == "Maximum Demand kW-TZ2")
            { data = "1.0.1.6.2.255"; }
            if (obiscode == "MD TZ2kW -Date & Time")
            { data = "1.0.1.6.2.255"; }
            if (obiscode == "Maximum Demand kW-TZ3")
            { data = "1.0.1.6.3.255"; }
            if (obiscode == "MD TZ3kW -Date & Time")
            { data = "1.0.1.6.3.255"; }
            if (obiscode == "Maximum Demand kW-TZ4")
            { data = "1.0.1.6.4.255"; }
            if (obiscode == "MD TZ4kW -Date & Time")
            { data = "1.0.1.6.4.255"; }
            if (obiscode == "Maximum Demand kW-TZ5")
            { data = "1.0.1.6.5.255"; }
            if (obiscode == "MD TZ5kW -Date & Time")
            { data = "1.0.1.6.5.255"; }
            if (obiscode == "Maximum Demand kW-TZ6")
            { data = "1.0.1.6.6.255"; }
            if (obiscode == "MD TZ6kW -Date & Time")
            { data = "1.0.1.6.6.255"; }
            if (obiscode == "Maximum Demand kW-TZ7")
            { data = "1.0.1.6.7.255"; }
            if (obiscode == "MD TZ7kW -Date & Time")
            { data = "1.0.1.6.7.255"; }
            if (obiscode == "Maximum Demand kW-TZ8")
            { data = "1.0.1.6.8.255"; }
            if (obiscode == "MD TZ8kW -Date & Time")
            { data = "1.0.1.6.8.255"; }
            if (obiscode == "Maximum Demand -  kVA")
            { data = "1.0.9.6.0.255"; }
            if (obiscode == "MD kVA  -Date & Time")
            { data = "1.0.9.6.0.255"; }

            if (obiscode == "Maximum Demand kVA-TZ1")
            { data = "1.0.9.6.1.255"; }
            if (obiscode == "MD TZ1kVA  -Date & Time")
            { data = "1.0.9.6.1.255"; }
            if (obiscode == "Maximum Demand kVA-TZ2")
            { data = "1.0.9.6.2.255"; }
            if (obiscode == "MD TZ2kVA  -Date & Time")
            { data = "1.0.9.6.2.255"; }
            if (obiscode == "Maximum Demand kVA-TZ3")
            { data = "1.0.9.6.3.255"; }
            if (obiscode == "MD TZ3kVA  -Date & Time")
            { data = "1.0.9.6.3.255"; }
            if (obiscode == "Maximum Demand kVA-TZ4")
            { data = "1.0.9.6.4.255"; }
            if (obiscode == "MD TZ4kVA  -Date & Time")
            { data = "1.0.9.6.4.255"; }
            if (obiscode == "Maximum Demand kVA-TZ5")
            { data = "1.0.9.6.5.255"; }
            if (obiscode == "MD TZ5kVA  -Date & Time")
            { data = "1.0.9.6.5.255"; }
            if (obiscode == "Maximum Demand kVA-TZ6")
            { data = "1.0.9.6.6.255"; }
            if (obiscode == "MD TZ6kVA  -Date & Time")
            { data = "1.0.9.6.6.255"; }
            if (obiscode == "Maximum Demand kVA-TZ7")
            { data = "1.0.9.6.7.255"; }
            if (obiscode == "MD TZ7kVA  -Date & Time")
            { data = "1.0.9.6.7.255"; }
            if (obiscode == "Maximum Demand kVA-TZ8")
            { data = "1.0.9.6.8.255"; }
            if (obiscode == "MD TZ8kVA  -Date & Time")
            { data = "1.0.9.6.8.255"; }

            if (obiscode == "00005E5B0EFF")
            { data = "Cumulative Power ON Duration(Min)"; }
            // if (obiscode == "Tamper Count")
            // { data = "0.0.254.251.0.255"; }//
            if (obiscode == "Tamper Count")
            { data = "0.0.94.91.0.255"; }//
            if (obiscode == "Monthly Tamper Count")
            { data = "0.0.94.91.251.255"; }
            if (obiscode == "Billing Count")
            { data = "0.0.0.1.0.255"; }
            if (obiscode == "Programing Count")
            { data = "0.0.96.2.0.255"; }
            if (obiscode == "Block Kwh")
            { data = "1.0.1.29.0.255"; }
            if (obiscode == "Block Kvah")
            { data = "1.0.9.29.0.255"; }
            if (obiscode == "BP Average power factor")//
            { data = "1.0.13.0.0.255"; }
            if (obiscode == "Active ccurrent")
            { data = "1.0.94.91.14.255"; }
            if (obiscode == "Total power on time")//
            { data = "0.0.94.91.13.255"; }
            if (obiscode == "Billday")
            { data = "0.0.15.0.0.255"; }
            if (obiscode == "POH(RPh)")//
            { data = "0.0.94.91.252.255"; }
            if (obiscode == "POH")//
            { data = "0.0.94.91.14.255"; }
            if (obiscode == "POH(YPh)")//
            { data = "0.0.94.91.253.255"; }
            if (obiscode == "POH(BPh)")//
            { data = "0.0.94.91.254.255"; }
            if (obiscode == "MinVolatge")//
            { data = "1.0.12.254.0.255"; }
            if (obiscode == "Cumulative Earth kWh")
            { data = "1.0.96.5.3.255"; }//0100600503FF
            if (obiscode == "Cumulative Reverse kWh")//
            { data = "1.0.96.5.4.255"; }
            if (obiscode == "Cumulative Neutral Loss kWh")//
            { data = "1.0.96.5.5.255"; }
            if (obiscode == "Load Limit value, in kW")
            { data = "0.0.17.0.0.255"; }
            if (obiscode == "Load limit function status")
            { data = "0.0.96.31.0.255"; }
            if (obiscode == "Cumulative Energy kWh-Export")
            { data = "1.0.2.8.0.255"; }
            if (obiscode == "Cumulative Energy kVAh-Export")
            { data = "1.0.10.8.0.255"; }
            if (obiscode == "Cumulative energy kVAh-Import")
            { data = "1.0.9.8.0.255"; }
            if (obiscode == "Cumulative energy kWh-Import")
            { data = "1.0.1.8.0.255"; }
            if (obiscode == "Cumulative Energy kvarh-Q1")
            { data = "1.0.5.8.0.255"; }
            if (obiscode == "Cumulative Energy kvarh-Q2")
            { data = "1.0.6.8.0.255"; }
            if (obiscode == "Cumulative Energy kvarh-Q3")
            { data = "1.0.7.8.0.255"; }
            if (obiscode == "Cumulative Energy kvarh-Q4")
            { data = "1.0.8.8.0.255"; }

        }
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

            //  if (obiscode == "0000000102FF")
            //  { data = "BILLING PERIOD"; }
            if (obiscode == "0000000102FF")
            { data = "BILLING Date"; }
            if (obiscode == "0000010000FF")
            { data = "Real Time Clock (Date and Time)"; }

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

            if (obiscode == "00005E5B00FF")
            { data = "CUMULATIVE TAMP COUNT"; }

            if (obiscode == "00005E5B08FF")
            { data = "POWER FAILURE DURATION"; }

            if (obiscode == "00005E5B09FF")
            { data = "METER TYPE"; }
            if (obiscode == "00002A0000FF")
            //   { data = "METER Make"; }
            { data = "Logical Device name"; }
            if (obiscode == "0000600100FF")
            { data = "MeterSerialNo"; }

            if (obiscode == "0000600101FF")
            { data = "MeterDetail"; }

            if (obiscode == "0000600104FF")
            { data = "MANUFACTURE YEAR"; }

            if (obiscode == "0000600200FF")
            { data = "PROGRAMING COUNT"; }
            if (obiscode == "0000600700FF")
            { data = "POWER FAILURES COUNT 3P"; }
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
            //if (obiscode == "0000600B01FF")
            //{ data = "Event_Code"; }
            //if (obiscode == "0000600B00FF")
            //{ data = "Event_Code"; }
            //if (obiscode == "0000600B02FF")
            //{ data = "Event_Code"; }
            //if (obiscode == "0000600B03FF")
            //{ data = "Event_Code"; }
            //if (obiscode == "0000600B04FF")
            //{ data = "Event_Code"; }
            //if (obiscode == "0000600B05FF")
            //{ data = "Event_Code"; }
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
            //   if (obiscode == "0100010800FF")
            // { data = "CUMMULATIVE KWH"; }
            ///////pause/////
            //if (obiscode == "01001F1B00FF")
            //{ data = "Average CURRENT(Ir)"; }
            //if (obiscode == "0100331B00FF")
            //{ data = "AVERAGE CURRENT(Iy)"; }
            //if (obiscode == "0100471B00FF")
            //{ data = "AVERAGE CURRENT(Ib)"; }
            //if (obiscode == "0100201B00FF")
            //{ data = "Average Voltage-Vrn"; }
            //if (obiscode == "0100341B00FF")
            //{ data = "Average Voltage-Vyn"; }
            //if (obiscode == "0100481B00FF")
            //{ data = "Average Voltage-Vbn"; }
            ////////pausend
            if (obiscode == "0100051D00FF")
            { data = "Block energy Kvarh-lag"; }
            if (obiscode == "0100081D00FF")
            { data = "Block energy Kvarh-lead"; }

            if (obiscode == "0100030700FF")
            { data = "REACTIVE POWER(Kvar)"; }

            if (obiscode == "0100080800FF")
            { data = "CUMM ENERGY KVARH LEAD"; }
            if (obiscode == "0100090700FF")
            { data = "APPARENT POWER(KVA)"; }
            if (obiscode == "0100050800FF")
            { data = "CUMM ENERGY KVARH LAG"; }
            //if (obiscode == "01000D0700FF")
            //{ data = "INSTANT 3-PHASE PF"; }
            if (obiscode == "01000E0700FF")
            { data = "INSTANT FREQUENCY"; }
            if (obiscode == "01001F0700FF")
            { data = "CURRENT(Ir)"; }
            if (obiscode == "0100200700FF")
            { data = "VOLTAGE(Vr)"; }
            if (obiscode == "01001F1B00FF")
            { data = "Avg CURRENT(Ir)"; }
            if (obiscode == "0100201B00FF")
            { data = "Avg VOLTAGE(Vr)"; }
            if (obiscode == "0100210700FF")
            { data = "SIGNED PF(R-PHASE)"; }
            if (obiscode == "0100330700FF")
            { data = "CURRENT(Iy)"; }
            if (obiscode == "0100340700FF")
            { data = "VOLTAGE(Vy)"; }
            if (obiscode == "0100331B00FF")
            { data = "Avg CURRENT(Iy)"; }
            if (obiscode == "0100341B00FF")
            { data = "Avg VOLTAGE(Vy)"; }
            if (obiscode == "0100350700FF")
            { data = "SIGNED PF(Y-PHASE)"; }
            if (obiscode == "0100470700FF")
            { data = "CURRENT(Ib)"; }
            if (obiscode == "0100480700FF")
            { data = "VOLTAGE(Vb)"; }
            if (obiscode == "0100471B00FF")
            { data = "Avg CURRENT(Ib)"; }
            if (obiscode == "0100481B00FF")
            { data = "Avg VOLTAGE(Vb) "; }
            if (obiscode == "0100490700FF")
            { data = "SIGNED PF(B-PHASE)"; }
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
            if (obiscode == "0000010000FF")
            { data = "Real Time Clock (Date and Time)"; }
            if (obiscode == "01000C0700FF")
            { data = "Voltage"; }
            if (obiscode == "01000C1B00FF")
            { data = "Average Voltage"; }
            //if (obiscode == "0100200700FF")
            //{ data = "Voltage(Vrn)"; }
            //if (obiscode == "0100340700FF")
            //{ data = "Voltage(Vyn)"; }
            //if (obiscode == "0100340700FF")
            //{ data = "Voltage(Vbn)"; }

            if (obiscode == "01000B0700FF")
            { data = "Phase Current"; }
            if (obiscode == "01005B0700FF")
            { data = "Neutral Current"; }
            if (obiscode == "01000D0700FF")
            { data = "Power Factor"; }
            if (obiscode == "01000E0700FF")
            { data = "Frequency"; }
            if (obiscode == "0100090700FF")
            { data = "Apparent power"; }
            if (obiscode == "0100010700FF")
            { data = "Active power"; }
            if (obiscode == "0100010800FF")
            { data = "Cumulative Energy kWh"; }
            if (obiscode == "0100010801FF")
            { data = "Cumulative Energy TZ1kWh"; }
            if (obiscode == "0100010802FF")
            { data = "Cumulative Energy TZ2kWh"; }
            if (obiscode == "0100010803FF")
            { data = "Cumulative Energy TZ3kWh"; }
            if (obiscode == "0100010804FF")
            { data = "Cumulative Energy TZ4kWh"; }
            if (obiscode == "0100010805FF")
            { data = "Cumulative Energy TZ5kWh"; }
            if (obiscode == "0100010806FF")
            { data = "Cumulative Energy TZ6kWh"; }
            if (obiscode == "0100010807FF")
            { data = "Cumulative Energy TZ7kWh"; }
            if (obiscode == "0100010808FF")
            { data = "Cumulative Energy TZ8kWh"; }
            if (obiscode == "0100090800FF")
            { data = "Cumulative Energy kVAh"; }
            if (obiscode == "0100090801FF")
            { data = "Cumulative Energy TZ1kVAh"; }
            if (obiscode == "0100090802FF")
            { data = "Cumulative Energy TZ2kVAh"; }
            if (obiscode == "0100090803FF")
            { data = "Cumulative Energy TZ3kVAh"; }
            if (obiscode == "0100090804FF")
            { data = "Cumulative Energy TZ4kVAh"; }
            if (obiscode == "0100090805FF")
            { data = "Cumulative Energy TZ5kVAh"; }
            if (obiscode == "0100090806FF")
            { data = "Cumulative Energy TZ6kVAh"; }
            if (obiscode == "0100090807FF")
            { data = "Cumulative Energy TZ7kVAh"; }
            if (obiscode == "0100090808FF")
            { data = "Cumulative Energy TZ8kVAh"; }
            if (obiscode == "0100010600FF" && obsiatt == "02")
            { data = "Maximum Demand - kW"; }
            if (obiscode == "0100010600FF" && obsiatt == "05")
            { data = "MD kW -Date & Time"; }
            if (obiscode == "0100010601FF" && obsiatt == "02")
            { data = "Maximum Demand - TZ1kW"; }
            if (obiscode == "0100010601FF" && obsiatt == "05")
            { data = "MD TZ1kW -Date & Time"; }
            if (obiscode == "0100010602FF" && obsiatt == "02")
            { data = "Maximum Demand - TZ2kW"; }
            if (obiscode == "0100010602FF" && obsiatt == "05")
            { data = "MD TZ2kW -Date & Time"; }
            if (obiscode == "0100010603FF" && obsiatt == "02")
            { data = "Maximum Demand - TZ3kW"; }
            if (obiscode == "0100010603FF" && obsiatt == "05")
            { data = "MD TZ3kW -Date & Time"; }
            if (obiscode == "0100010604FF" && obsiatt == "02")
            { data = "Maximum Demand - TZ4kW"; }
            if (obiscode == "0100010604FF" && obsiatt == "05")
            { data = "MD TZ4kW -Date & Time"; }
            if (obiscode == "0100010605FF" && obsiatt == "02")
            { data = "Maximum Demand - TZ5kW"; }
            if (obiscode == "0100010605FF" && obsiatt == "05")
            { data = "MD TZ5kW -Date & Time"; }
            if (obiscode == "0100010606FF" && obsiatt == "02")
            { data = "Maximum Demand - TZ6kW"; }
            if (obiscode == "0100010606FF" && obsiatt == "05")
            { data = "MD TZ6kW -Date & Time"; }
            if (obiscode == "0100010607FF" && obsiatt == "02")
            { data = "Maximum Demand - TZ7kW"; }
            if (obiscode == "0100010607FF" && obsiatt == "05")
            { data = "MD TZ7kW -Date & Time"; }
            if (obiscode == "0100010608FF" && obsiatt == "02")
            { data = "Maximum Demand - TZ8kW"; }
            if (obiscode == "0100010608FF" && obsiatt == "05")
            { data = "MD TZ8kW -Date & Time"; }
            if (obiscode == "0100090600FF")
            { data = "Maximum Demand -  kVA"; }
            /// Inst_1ph_sm///
            if (obiscode == "0000110000FF")
            { data = "Load Limit value, in kW"; }
            if (obiscode == "000060030AFF")
            { data = "Load limit function status"; }
            if (obiscode == "0100010800FF")
            { data = "Cumulative energy kWh-Import"; }
            if (obiscode == "0100090800FF")
            { data = "Cumulative energy kVAh-Import"; }
            ////////////
            /// ip_sm_blockload
            if (obiscode == "01000B1B00FF")
            { data = "Averagr Current"; }
            if (obiscode == "0100021D00FF")
            { data = "Block Energy kWh-export"; }
            if (obiscode == "01000A1D00FF")
            { data = "Block Energy kVAh-export"; }
            if (obiscode == "0100011D00FF")
            { data = "Block Energy kWh-Import"; }
            if (obiscode == "0100091D00FF")
            { data = "Block Energy kVAh-Import"; }
            ///////////
            /// 3ph_sm_inst
            if (obiscode == "0100050800FF")
            { data = "Cumulative Energy kvarh-Q1"; }
            if (obiscode == "0100060800FF")
            { data = "Cumulative Energy kvarh-Q2"; }
            if (obiscode == "0100070800FF")
            { data = "Cumulative Energy kvarh-Q3"; }
            if (obiscode == "0100080800FF")
            { data = "Cumulative Energy kvarh-Q4"; }
            if (obiscode == "01000A0800FF")
            { data = "Cumulative Energy kVAh-Export"; }
            if (obiscode == "0100020800FF")
            { data = "Cumulative Energy kWh-Export"; }
            /// ///////
            /// 3ph_sm_BlockLoad
            if (obiscode == "0100051D00FF")
            { data = "Block Energy, kvarh-Q1"; }
            if (obiscode == "0100061D00FF")
            { data = "Block Energy, kvarh-Q2"; }
            if (obiscode == "0100071D00FF")
            { data = "Block Energy, kvarh-Q3"; }
            if (obiscode == "0100081D00FF")
            { data = "Block Energy, kvarh-Q4"; }
            /////////
            if (obiscode == "0100090600FF")
            {
                if (obsiatt == "02")
                {
                    data = "Maximum Demand -  kVA";
                }
                else if (obsiatt == "05")
                {
                    data = "MD kVA  -Date & Time";
                }
            }
            if (obiscode == "0100090601FF" && obsiatt == "02")
            { data = "Maximum Demand -  TZ1kVA"; }
            if (obiscode == "0100090601FF" && obsiatt == "05")
            { data = "MD TZ1kVA  -Date & Time"; }
            if (obiscode == "0100090602FF" && obsiatt == "02")
            { data = "Maximum Demand -  TZ2kVA"; }
            if (obiscode == "0100090602FF" && obsiatt == "05")
            { data = "MD TZ2kVA  -Date & Time"; }
            if (obiscode == "0100090603FF" && obsiatt == "02")
            { data = "Maximum Demand -  TZ3kVA"; }
            if (obiscode == "0100090603FF" && obsiatt == "05")
            { data = "MD TZ3kVA  -Date & Time"; }
            if (obiscode == "0100090604FF" && obsiatt == "02")
            { data = "Maximum Demand -  TZ4kVA"; }
            if (obiscode == "0100090604FF" && obsiatt == "05")
            { data = "MD TZ4kVA  -Date & Time"; }
            if (obiscode == "0100090605FF" && obsiatt == "02")
            { data = "Maximum Demand -  TZ5kVA"; }
            if (obiscode == "0100090605FF" && obsiatt == "05")
            { data = "MD TZ5kVA  -Date & Time"; }
            if (obiscode == "0100090606FF" && obsiatt == "02")
            { data = "Maximum Demand -  TZ6kVA"; }
            if (obiscode == "0100090606FF" && obsiatt == "05")
            { data = "MD TZ6kVA  -Date & Time"; }
            if (obiscode == "0100090607FF" && obsiatt == "02")
            { data = "Maximum Demand -  TZ7kVA"; }
            if (obiscode == "0100090607FF" && obsiatt == "05")
            { data = "MD TZ7kVA  -Date & Time"; }
            if (obiscode == "0100090608FF" && obsiatt == "02")
            { data = "Maximum Demand -  TZ8kVA"; }
            if (obiscode == "0100090608FF" && obsiatt == "05")
            { data = "MD TZ8kVA  -Date & Time"; }

            if (obiscode == "00005E5B0EFF")
            { data = "POH"; }
            if (obiscode == "00005E5B00FF")
            { data = "Tamper Count"; }
            if (obiscode == "00005E5BFBFF")
            { data = "Monthly Tamper Count"; }
            if (obiscode == "0000000100FF")
            { data = "Billing Count"; }
            if (obiscode == "0000600200FF")
            { data = "Programing Count"; }
            if (obiscode == "0100011D00FF")
            { data = "Block Kwh"; }
            if (obiscode == "0100091D00FF")
            { data = "Block Kvah"; }
            if (obiscode == "01000D0000FF")
            { data = "BP Average power factor"; }
            if (obiscode == "01005E5B0EFF")
            { data = "Active ccurrent"; }
            if (obiscode == "00005E5B0DFF")
            { data = "Total power on time"; }
            if (obiscode == "00000F0000FF")
            { data = "Billday"; }
            if (obiscode == "00005E5BFCFF")
            { data = "POH(RPh)"; }
            if (obiscode == "00005E5BFDFF")
            { data = "POH(YPh)"; }
            if (obiscode == "00005E5BFEFF")
            { data = "POH(BPh)"; }
            if (obiscode == "01000CFE00FF")
            { data = "MinVolatge"; }
        }
        private void Report_Page_Load(object sender, EventArgs e)
        {
            comboBox1.Items.Clear();
            DataSet ds = new DataSet();
          //  int Index = 10;
          //  con = new OleDbConnection(ConnectionString);
          //  string DataFieldName= "TOD2 time";
          // string src1 = "T8";
          ////  string sql = "Select  TODzones SET [" + DataFieldName + "] =('" + src1 + "') WHERE [Index]=(" + Index + ")";
          // string sql = "Select * from TODzones WHERE [Index]=(" + Index + ")";
          //  OleDbDataAdapter daa = new OleDbDataAdapter(sql, con);
          //  daa.Fill(ds, "Tarrif_Tod");
          //  for (int count = 0;count< ds.Tables["Tarrif_Tod"].Columns.Count; count++)
          //  {
          //      if (ds.Tables["Tarrif_Tod"].Rows[0][count].ToString() == src1)
          //      {

          //      }
          //  }

            //string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
            //OleDbConnection con = new OleDbConnection(ConnectionString);
           // con1.Close();
            string screenWidth = Screen.PrimaryScreen.Bounds.Width.ToString();
            string screenHeight = Screen.PrimaryScreen.Bounds.Height.ToString();
        
            DateTime date3 = new DateTime(2017, 1, 1, 0, 30, 45, 125);
   
            comboBox1.Items.Clear();
            con = new OleDbConnection(ConnectionString);
            con.Open();
            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            listBox1.Items.Clear();
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                mtrrtc = dt.Rows[i][0].ToString();
                mtrrtc1 = dt.Rows[i][1].ToString();
                if (mtrrtc != "" && mtrrtc1 != "")
                {
                    cmmtr = mtrrtc + " " + mtrrtc1;
                    //  cmmtr = mtrrtc + "  " + mtrrtc1;
                    listBox1.Items.Add(cmmtr);
                }
                //  listBox3.Items.Add(dt.Rows[i][0]);
              //  if (listBox1.Items.Count > 0)
                //    listBox1.SelectedIndex = 0;
            }
        }
        string mtrtype;
        string date;
        OleDbDataReader dr1;
        private void button1_Click(object sender, EventArgs e)
         {
              //string ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
             //OleDbConnection con = new OleDbConnection(ConnectionString);
            // con1.Open();
            con.Close();
            listView1.Visible = false;
            string login = "";
            string mtr = "";
            string gg = "";
            string passWd = "";
            if(listBox1.SelectedIndex!=-1)
            {
                if (comboBox1.Text == "Name Plate Details")
               // if (comboBox1.SelectedItem.ToString() == "Name Plate Details" || comboBox1.Text == "Name Plate Details")
            {
                DataSet ds = new DataSet();
                string g = listBox1.SelectedItem.ToString();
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
                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
            }
                //else if (g.Length == 26)
                //{
                  
                //    mtr = g.Substring(0, 6);
                 
                //    gg = g.Substring(7, 19);


                //}
                //else if (g.Length == 24)
                //{
                   
                //    mtr = g.Substring(0, 7);
                   
                //    gg = g.Substring(8, 16);
                //}
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1"; Logical Device name
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
             //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase"; 
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    NamePlatedetails objRpt = new NamePlatedetails();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    int wt = crystalReportViewer1.ToolPanelWidth;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
         //  else if (comboBox1.SelectedIndex == 1)
                else if (comboBox1.Text == "Instantaneous Profile")
            {
                DataSet ds = new DataSet();
                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }


                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                string earth = ds.Tables["Billing1"].Rows[0][68].ToString();
                string Reverse = ds.Tables["Billing1"].Rows[0][69].ToString();
                string Neutral_Loss = ds.Tables["Billing1"].Rows[0][70].ToString();
                string kwhexport = ds.Tables["Billing1"].Rows[0][61].ToString();
                string kvahexport = ds.Tables["Billing1"].Rows[0][62].ToString();
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {
                        phaseINST objRpt = new phaseINST();
                        //PhaseInstant objRpt = new PhaseInstant();

                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                       // crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (earth != "" && Reverse != "" && Neutral_Loss != "")
                    {
                        INST_Uttranchal_ objRpt = new INST_Uttranchal_();

                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (kwhexport == "" && kvahexport == "")
                    {
                        INST objRpt = new INST();

                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (kwhexport != "" && kvahexport != "")
                    {
                        INST_SM objRpt = new INST_SM();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
           }
               else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "Daily Load Profile" || comboBox1.Text == "Daily Load Profile(Consumption)")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                //string earth = "11";
                //string Reverse ="14";
                //string Neutral_Loss = "22";

                    ///////
                sql11 = "SELECT * FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + "   order by LS_Index asc";
                da = new OleDbDataAdapter(sql11, con);
                da.Fill(ds, "dyl_rtc");
                decimal[] arr_kwh = new decimal[0];
                decimal[] arr_kvah = new decimal[0];

                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                string earth = ds.Tables["Billing1"].Rows[0][68].ToString();
                string Reverse = ds.Tables["Billing1"].Rows[0][69].ToString();
                string Neutral_Loss = ds.Tables["Billing1"].Rows[0][70].ToString();
                if (earth != "" && Reverse != "" && Neutral_Loss != "" && comboBox1.SelectedItem == "Daily Load Profile(Consumption)")
                {
                    string kwhh = "";
                    string kvahh = "";
                    string day = "";
                    string month = "";
                    string year = "";
                    for (int i = 0; i < ds.Tables["dyl_rtc"].Rows.Count; i++)
                    {
                        date = "";
                        kwhh = "";
                        kvahh = "";
                        day = "";
                        month = "";
                        year = "";
                        
                        date = ds.Tables["dyl_rtc"].Rows[i][3].ToString();

                        date = date.Substring(0, 10);
                        day = (Convert.ToInt32(date.Substring(0, 2))-1).ToString();
                        month = Convert.ToInt32(date.Substring(3, 2)).ToString();
                        year = Convert.ToInt32(date.Substring(6, 4)).ToString();
                        if(day.Length!=2)
                        {
                            day="0"+day;
                        }
                        if (month.Length != 2)
                        {
                            month = "0" + month;
                        }
                        if (day == "00")
                        {
                         if (month == "03" && day =="00")
                         {
                             string yr = ((Convert.ToInt16(year)%4)).ToString();
                            if (yr == "0" || yr == "00")
                            {
                                day = "29";
                                month = ((Convert.ToInt16(month)) - 1).ToString();
                            }
                            else
                            {
                                day = "28";
                                month = ((Convert.ToInt16(month)) - 1).ToString();
                            }
                         }
                         else if (month != "03" && day == "00")
                         {
                             //month = ((Convert.ToInt16(month)) - 1).ToString();
                             if (month == "05" || month == "07"  || month == "10" || month == "12")
                             {
                                 day = "30";
                                 month = ((Convert.ToInt16(month)) - 1).ToString();
                                
                             }
                             else if (month == "08" || month == "02" || month == "04" || month == "06" || month == "09" || month == "11")
                             {
                                 day = "31";
                                 month = ((Convert.ToInt16(month)) - 1).ToString();
                                
                             }
                             else if (month == "01")
                             {
                                 day = "31";
                                 month = ((Convert.ToInt16("12"))).ToString();
                                 year = ((Convert.ToInt16(year)) - 1).ToString();
                             }
                         }
                        }
                        if (month.Length != 2)
                        {
                            month = "0" + month;
                        }
                        date = day + "/" + month + "/" + year;
                        if (i == 0)
                        {
                            kwhh = (decimal.Parse(ds.Tables["dyl_rtc"].Rows[i][0].ToString())).ToString();
                            kvahh = (decimal.Parse(ds.Tables["dyl_rtc"].Rows[i][1].ToString())).ToString();
                        }
                    
                        if (i > 0 && i < ds.Tables["dyl_rtc"].Rows.Count)
                        {
                            kwhh = (decimal.Parse(ds.Tables["dyl_rtc"].Rows[i][0].ToString()) - decimal.Parse(ds.Tables["dyl_rtc"].Rows[i-1][0].ToString())).ToString();
                            kvahh = (decimal.Parse(ds.Tables["dyl_rtc"].Rows[i][1].ToString()) - decimal.Parse(ds.Tables["dyl_rtc"].Rows[i-1][1].ToString())).ToString();
                        }
                        
                        string sql111 = "Select [Block Kwh] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [DATEONLY]=('" + date + "')";
                        OleDbDataAdapter da2 = new OleDbDataAdapter(sql111, con);
                        da2.Fill(ds, "ldsytbl_kwh");

                        for (int iv = 0; iv < ds.Tables["ldsytbl_kwh"].Rows.Count; iv++)
                        {
                            Array.Resize(ref arr_kwh, arr_kwh.Length + 1);
                            arr_kwh[arr_kwh.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kwh"].Rows[iv][0].ToString());
                        }
                        Array.Sort(arr_kwh);
                        ds.Tables["ldsytbl_kwh"].Clear();
                        string maxkwh = (arr_kwh[arr_kwh.Length - 1]).ToString();

                        string sql12 = "Select [Block Kvah] FROM LoadSuervay WHERE [Index] = (" + checkindbill1 + ") AND [DATEONLY]=('" + date + "')";
                        OleDbDataAdapter da12 = new OleDbDataAdapter(sql12, con);
                        da12.Fill(ds, "ldsytbl_kvah");
                        for (int ii = 0; ii < ds.Tables["ldsytbl_kvah"].Rows.Count; ii++)
                        {
                            Array.Resize(ref arr_kvah, arr_kvah.Length + 1);
                            arr_kvah[arr_kvah.Length - 1] = decimal.Parse(ds.Tables["ldsytbl_kvah"].Rows[ii][0].ToString());
                        }
                        Array.Sort(arr_kvah);
                        string maxkvah = (arr_kvah[arr_kvah.Length - 1]).ToString();
                        ds.Tables["ldsytbl_kvah"].Clear();
                        string IndexValue11 = "Select [Profile Period] from GeneralTbl WHERE [Index]=(" + checkindbill1 + ")";
                        OleDbCommand cd1 = new OleDbCommand(IndexValue11, con);
                        string min = (cd1.ExecuteScalar().ToString());
                        if (min != "")
                        {
                            if (min == "15")
                            {
                                maxkwh = (decimal.Parse(maxkwh) * 4).ToString();
                                maxkvah = (decimal.Parse(maxkvah) * 4).ToString();
                            }
                            else if (min == "30")
                            {
                                maxkwh = (decimal.Parse(maxkwh) * 2).ToString();
                                maxkvah = (decimal.Parse(maxkvah) * 2).ToString();
                            }
                            else if (min == "60")
                            {
                                maxkwh = (decimal.Parse(maxkwh) * 1).ToString();
                                maxkvah = (decimal.Parse(maxkvah) * 1).ToString();
                            }
                        }
                        //date = date + " 00:00:00";
                        if (maxkwh == "0" || maxkwh == "0.00")
                        {
                            maxkwh = "-.--";
                        }
                        if (maxkvah == "0" || maxkvah == "0.00")
                        {
                            maxkvah = "-.--";
                        }
                        if (day == "28" || day == "29" || day == "30" || day == "31")
                        {
                            if (day == "28" && month == "02" && Convert.ToInt16(year) % 4 == 0)
                            {
                                day = "29";
                                month = "02";
                            }
                            else if (day == "28" && month == "02" && Convert.ToInt16(year) % 4 != 0 ||day == "29" && month == "02")
                            {
                                day = "01";
                                month = "03";
                            }

                            else if (day == "30" && month == "04" || month == "06" || month == "09" || month == "11")
                            {
                                day = "01";
                                month = (int.Parse(month) + 1).ToString();
                            }
                            else if (day == "31" && month == "01" || month == "03" || month == "05" || month == "07" || month == "08" || month == "10")
                            {
                                day = "01";
                                month = (int.Parse(month) + 1).ToString();
                            }
                            else if (day == "31" && month == "12")
                            {
                                day = "01";
                                month = (int.Parse("1")).ToString();
                                year = (int.Parse(year) + 1).ToString();
                            }

                        }
                        else
                        {
                            day = (Convert.ToInt32(day) + 1).ToString();
                        }
                        if (day.Length != 2)
                        {
                            day= "0" + day;
                        }
                        if (month.Length != 2)
                        {
                            month = "0" + month;
                        }
                       // date = day1 + "/" + date.Substring(3, 2) + "/" + date.Substring(6, 4);
                        date = day + "/" + month + "/" + year;
                        date = date + " 00:00:00";
                        sql = "UPDATE Day_Load_Profile SET [Maxkwh] =('" + maxkwh + "'), [Maxkvah] =('" + maxkvah + "'), [Consumption_kWh] =('" + kwhh + "'), [Consumption_kVAh] =('" + kvahh + "') WHERE [Index]=(" + checkindbill1 + ") AND [Real Time Clock (Date and Time)]=('" + date + "')";
                        OleDbCommand cmmd = new OleDbCommand(sql, con);
                        cmmd.ExecuteScalar();
                        maxkwh = "";
                        maxkvah = "";
                        arr_kwh = new decimal[0];
                        arr_kvah = new decimal[0];
                    }
                }
                    ////////
              string sqll1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";

                da = new OleDbDataAdapter(sqll1, con);
                da.Fill(ds, "Billingda");
                if (ds.Tables["Billingda"].Rows.Count >= 1)
                {
                    if (earth != "" && Reverse != "" && Neutral_Loss != "" && comboBox1.Text == "Daily Load Profile(Consumption)")
                    {
                       Dayload_Ukpcl objRpt = new Dayload_Ukpcl();
                      //   Dayload objRpt = new Dayload();
                         objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }

                    else if(comboBox1.Text == "Daily Load Profile")
                    {
                         Dayload objRpt = new Dayload();
                       // newDayload objRpt = new newDayload();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }



                else if (comboBox1.Text == "Other Tamper Profile")  
                {
                    DataSet ds = new DataSet();

                    string g = listBox1.SelectedItem.ToString();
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

                        if (hh[2] == "")
                        {
                            gg = hh[1] + "  " + hh[3];
                        }
                        else
                        {
                            gg = hh[1] + " " + hh[2];
                        }
                    }




                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    con.Open();
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                    //  string checkindbill1 = "1";
                    string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                    //   con.Open();
                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                    if (chechmtrtype.Contains("3P-4W"))
                    {
                        mtrtype = "3phase";
                    }
                    else
                    {
                        mtrtype = "1phase";
                    }
                    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                    da.Fill(ds, "GeneralTbl");
                    //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing1");
                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                    da1.Fill(ds, "GeneralTbl1");
                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                    {
                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        // c.Open();
                        cmd1 = new OleDbCommand(Test, con);
                        dr1 = cmd1.ExecuteReader();
                    }
                    //string sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing1");
                    string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {
                        // 3phaseTamper
                        if (mtrtype == "3phase")
                        {
                            //  phaseTamper objRpt = new phaseTamper();
                            // Tamper objRpt = new Tamper();
                            Phase_Tamp objRpt = new Phase_Tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            // crystalReportViewer1.Zoom(75);
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else
                        {
                            string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            da = new OleDbDataAdapter(sql15, con);
                            da.Fill(ds, "Billing15");
                            // Tamper objRpt = new Tamper();
                            Tamp objRpt = new Tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            //crystalReportViewer1.Zoom(75);
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                    }
                    else
                    {
                        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        con.Close();
                    }
                }




               
                else if (comboBox1.Text == "Voltage Tamper Profile")
                {
                    DataSet ds = new DataSet();

                    //string g = treeView1.SelectedNode.Text.ToString();
                    string g = listBox1.SelectedItem.ToString();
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

                        if (hh[2] == "")
                        {
                            gg = hh[1] + "  " + hh[3];
                        }
                        else
                        {
                            gg = hh[1] + " " + hh[2];
                        }
                    }

                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    con.Open();
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                    //  string checkindbill1 = "1";
                    string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                    //   con.Open();
                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                    if (chechmtrtype.Contains("3P-4W"))
                    {
                        mtrtype = "3phase";
                    }
                    else
                    {
                        mtrtype = "1phase";
                    }
                    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                    da.Fill(ds, "GeneralTbl");
                    //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing1");
                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                    da1.Fill(ds, "GeneralTbl1");
                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                    {
                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        // c.Open();
                        cmd1 = new OleDbCommand(Test, con);
                        dr1 = cmd1.ExecuteReader();
                    }
                    //string sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing1");
                    string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {
                        // 3phaseTamper
                        if (mtrtype == "3phase")
                        {
                            //  phaseTamper objRpt = new phaseTamper();
                            // Tamper objRpt = new Tamper();
                            Voltage_Phase_Tamp objRpt = new Voltage_Phase_Tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            // crystalReportViewer1.Zoom(75);
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else
                        {
                            //string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            //da = new OleDbDataAdapter(sql15, con);
                            //da.Fill(ds, "Billing15");
                            // Tamper objRpt = new Tamper();
                          //  Tamp objRpt = new Tamp();
                            Single_Voltage_Phase_Tamp objRpt = new Single_Voltage_Phase_Tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            //crystalReportViewer1.Zoom(75);
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                    }
                    else
                    {
                        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        con.Close();
                    }
                }
                else if (comboBox1.Text == "Current Tamper Profile")
                {
                    DataSet ds = new DataSet();

                  //  string g = treeView1.SelectedNode.Text.ToString();
                    string g = listBox1.SelectedItem.ToString();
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

                        if (hh[2] == "")
                        {
                            gg = hh[1] + "  " + hh[3];
                        }
                        else
                        {
                            gg = hh[1] + " " + hh[2];
                        }
                    }

                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    con.Open();
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                    //  string checkindbill1 = "1";
                    string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                    //   con.Open();
                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                    if (chechmtrtype.Contains("3P-4W"))
                    {
                        mtrtype = "3phase";
                    }
                    else
                    {
                        mtrtype = "1phase";
                    }
                    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                    da.Fill(ds, "GeneralTbl");
                    //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing1");
                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                    da1.Fill(ds, "GeneralTbl1");
                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                    {
                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        // c.Open();
                        cmd1 = new OleDbCommand(Test, con);
                        dr1 = cmd1.ExecuteReader();
                    }
                    //string sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing1");
                    string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {
                        // 3phaseTamper
                        if (mtrtype == "3phase")
                        {
                            //  phaseTamper objRpt = new phaseTamper();
                            // Tamper objRpt = new Tamper();
                            Current_Phase_Tamp objRpt = new Current_Phase_Tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            // crystalReportViewer1.Zoom(75);
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else
                        {
                            //string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            //da = new OleDbDataAdapter(sql15, con);
                            //da.Fill(ds, "Billing15");
                            // Tamper objRpt = new Tamper();
                            singlephaseCurrent_Phase_Tamp objRpt = new singlephaseCurrent_Phase_Tamp();
                            //Tamp objRpt = new Tamp();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            //crystalReportViewer1.Zoom(75);
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                    }
                    else
                    {
                        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        con.Close();
                    }
                }



                else if (comboBox1.Text == "NONROLLOVER TAMPER Profile")
                {
                    DataSet ds = new DataSet();

                    string g = listBox1.SelectedItem.ToString();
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

                        if (hh[2] == "")
                        {
                            gg = hh[1] + "  " + hh[3];
                        }
                        else
                        {
                            gg = hh[1] + " " + hh[2];
                        }
                    }




                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    con.Open();
                    OleDbCommand cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                    //  string checkindbill1 = "1";
                    string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                    //   con.Open();
                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                    if (chechmtrtype.Contains("3P-4W"))
                    {
                        mtrtype = "3phase";
                    }
                    else
                    {
                        mtrtype = "1phase";
                    }
                    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                    da.Fill(ds, "GeneralTbl");
                    //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing1");
                    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                    da1.Fill(ds, "GeneralTbl1");
                    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                    {
                        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                        // c.Open();
                        cmd1 = new OleDbCommand(Test, con);
                        dr1 = cmd1.ExecuteReader();
                    }
                    //string sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    //da = new OleDbDataAdapter(sql1, con);
                    //da.Fill(ds, "Billing1");
                    string sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                    if (ds.Tables["Billing1"].Rows.Count >= 1)
                    {
                        // 3phaseTamper
                        if (mtrtype == "3phase")
                        {
                            //  phaseTamper objRpt = new phaseTamper();
                            // Tamper objRpt = new Tamper();
                            NONROLLOVER_TAMPER_Profile objRpt = new NONROLLOVER_TAMPER_Profile();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            // crystalReportViewer1.Zoom(75);
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                        else
                        {
                            //string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                            //da = new OleDbDataAdapter(sql15, con);
                            //da.Fill(ds, "Billing15");
                            Single_Phase_NONROLLOVER_TAMPER_Profile objRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                          //  NONROLLOVER_TAMPER_Profile objRpt = new NONROLLOVER_TAMPER_Profile();
                            objRpt.SetDataSource(ds);
                            objRpt.SetDatabaseLogon(login, passWd);
                            crystalReportViewer1.ReportSource = objRpt;
                            // crystalReportViewer1.Zoom(75);
                            crystalReportViewer1.Refresh();
                            con.Close();
                        }
                    }
                    else
                    {
                        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                        con.Close();
                    }
                }





                else if (comboBox1.Text == "Block Load Profile")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                //da = new OleDbDataAdapter(sql1, con);
                //da.Fill(ds, "Billing1");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {
                        phaseLoadSurvey objRpt = new phaseLoadSurvey();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                       // crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        //LoadSurvey objRpt = new LoadSurvey();
                        //objRpt.SetDataSource(ds);
                        //objRpt.SetDatabaseLogon(login, passWd);
                        //crystalReportViewer1.ReportSource = objRpt;
                        ////crystalReportViewer1.Zoom(75);
                        //crystalReportViewer1.Refresh();
                        //con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "Power Failure")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }
               
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                //da = new OleDbDataAdapter(sql1, con);
                //da.Fill(ds, "Billing1");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Up_Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    //   LoadSurvey objRpt = new LoadSurvey();
                  //  Power_off objRpt = new Power_off();
                    Power_Fail objRpt = new Power_Fail();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    //crystalReportViewer1.Zoom(75);
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            //    else if (comboBox1.Text == "Tamper Profile")
            //{
            //    DataSet ds = new DataSet();

            //    string g = listBox1.SelectedItem.ToString();
            //    if (g.Length < 7)
            //    {


            //        mtr = g.Substring(0, 6);
            //        gg = g.Substring(7, 14);

            //    }
            //    else
            //    {
            //        string[] hh = new string[0];
            //        string[] ar = new string[1] { " " };

            //        hh = g.Split(' ', '\r');

            //        mtr = hh[0];

            //        if (hh[2] == "")
            //        {
            //            gg = hh[1] + "  " + hh[3];
            //        }
            //        else
            //        {
            //            gg = hh[1] + " " + hh[2];
            //        }
            //    }
               


               
            //    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
            //    con.Open();
            //    OleDbCommand cmd = new OleDbCommand(query, con);
            //    string checkindbill1 = (cmd.ExecuteScalar().ToString());
            //    //  string checkindbill1 = "1";
            //    string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
            //    //   con.Open();
            //    OleDbCommand cmd1 = new OleDbCommand(query1, con);
            //    string chechmtrtype = (cmd1.ExecuteScalar().ToString());
            //    if (chechmtrtype.Contains("3P-4W"))
            //    {
            //        mtrtype = "3phase";
            //    }
            //    else
            //    {
            //        mtrtype = "1phase";
            //    }
            //    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
            //    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
            //    da.Fill(ds, "GeneralTbl");
            //    //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
            //    //da = new OleDbDataAdapter(sql1, con);
            //    //da.Fill(ds, "Billing1");
            //    string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
            //    OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
            //    da1.Fill(ds, "GeneralTbl1");
            //    if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
            //    {
            //        string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
            //        // c.Open();
            //        cmd1 = new OleDbCommand(Test, con);
            //        dr1 = cmd1.ExecuteReader();
            //    }
            //    //string sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
            //    //da = new OleDbDataAdapter(sql1, con);
            //    //da.Fill(ds, "Billing1");
            //    string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
            //    da = new OleDbDataAdapter(sql1, con);
            //    da.Fill(ds, "Billing1");
            //    if (ds.Tables["Billing1"].Rows.Count >= 1)
            //    {
            //      // 3phaseTamper
            //        if (mtrtype == "3phase")
            //        {
            //          //  phaseTamper objRpt = new phaseTamper();
            //            // Tamper objRpt = new Tamper();
            //            Phase_Tamp objRpt = new Phase_Tamp();
            //            objRpt.SetDataSource(ds);
            //            objRpt.SetDatabaseLogon(login, passWd);
            //            crystalReportViewer1.ReportSource = objRpt;
            //           // crystalReportViewer1.Zoom(75);
            //            crystalReportViewer1.Refresh();
            //            con.Close();
            //        }
            //        else
            //        {
            //            string sql15 = "SELECT [Duration] FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
            //            da = new OleDbDataAdapter(sql15, con);
            //            da.Fill(ds, "Billing15");
            //          // Tamper objRpt = new Tamper();
            //           Tamp objRpt = new Tamp();
            //            objRpt.SetDataSource(ds);
            //            objRpt.SetDatabaseLogon(login, passWd);
            //            crystalReportViewer1.ReportSource = objRpt;
            //            //crystalReportViewer1.Zoom(75);
            //            crystalReportViewer1.Refresh();
            //            con.Close();
            //        }
            //    }
            //    else
            //    {
            //        MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
            //        con.Close();
            //    }
            //}  ///"POH Profile"
                else if (comboBox1.Text == "POH Profile")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                cmd1 = new OleDbCommand(query1, con);
                string metr = (cmd1.ExecuteScalar().ToString());
                query1 = "Select [MeterDetail] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                cmd1 = new OleDbCommand(query1, con);
                string makemetr = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                //da = new OleDbDataAdapter(sql1, con);
                //da.Fill(ds, "Billing1");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                   // Allied
                    if (mtrtype == "3phase" && makemetr.Contains("Allied"))
                    {
                       Transaction1 objRpt = new Transaction1();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "3phase" && makemetr.Contains("GENUS"))
                    {
                        GenusTransaction1 objRpt = new GenusTransaction1();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "3phase" && makemetr.Contains("HPL"))
                    {
                        HPLTransaction1 objRpt = new HPLTransaction1();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "3phase" && makemetr.Contains("LARSEN AND TOUBRO LIMITED"))
                    {
                        LNTTransaction1 objRpt = new LNTTransaction1();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "3phase" && makemetr.Contains("AVON"))
                    {
                        AvonTransaction1 objRpt = new AvonTransaction1();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        // LoadSurvey objRpt = new LoadSurvey();
                        otherTransaction1 objRpt = new otherTransaction1();
                        //Billing objRpt = new Billing();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                       // crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "Billing Profile")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                //da = new OleDbDataAdapter(sql1, con);
                //da.Fill(ds, "Billing1");
                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO consumer_report " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }

                string sql1 = "SELECT * FROM Billing_Profile_up WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                    //
                //string sql12 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by  [BILLING PERIOD] DESC";
                //da = new OleDbDataAdapter(sql12, con);
                //da.Fill(ds, "Billing12");
                //int Rnum;
                //int Cnum;
                //for (Rnum = 0; Rnum <= ds.Tables["Billing12"].Rows.Count; Rnum++)
                //{
                //   // DataRow dr = dt.NewRow();
                //    for (Cnum = 1; Cnum <= ds.Tables["Billing12"].Rows.Count; Cnum++)
                //    {

                        

                //    }

                   
                //}
                //string sql3 = "INSERT INTO Billing_Profile_up SELECT * FROM Billing_Profile";
                //cmd1 = new OleDbCommand(sql3, con);
                //cmd1.ExecuteNonQuery();
                string mtamper = ds.Tables["Billing1"].Rows[0][65].ToString();
               string kwhexport = "";
                string kvahexport = "";
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    if (mtrtype == "3phase")
                    {
                        crystalReportViewer1.Refresh();
                        phaseBilling objRpt = new phaseBilling();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        //crystalReportViewer1.Zoom(75);
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    if (mtrtype == "1phase" && mtamper == ""&&kwhexport==""&&kvahexport=="")
                    {
                        //   LoadSurvey objRpt = new LoadSurvey();
                        Billing objRpt = new Billing();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "1phase" && mtamper == "" && kwhexport != "" && kvahexport != "")
                    {
                        //   LoadSurvey objRpt = new LoadSurvey();
                        Billing_SM objRpt = new Billing_SM();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "1phase" && mtamper != "" && kwhexport != "" && kvahexport != "")
                    {
                        /////
                        Billingwithtampercnt objRpt = new Billingwithtampercnt();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (mtrtype == "1phase" && mtamper != "" && kwhexport == "" && kvahexport == "")
                    {
                        Billingwithtampercnt objRpt = new Billingwithtampercnt();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "TOD")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                //da = new OleDbDataAdapter(sql1, con);
                //da.Fill(ds, "Billing1");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
               // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
              da.Fill(ds, "Billing");
              
                string t1kwmd = ds.Tables["Billing"].Rows[0][31].ToString();
                string t1kvamd= ds.Tables["Billing"].Rows[0][49].ToString();
                string t1kvah = ds.Tables["Billing"].Rows[0][19].ToString();

                sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
                // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                string noofzone = ds.Tables["Billing1"].Rows[0][0].ToString();
                Int32 nz = Int32.Parse(noofzone);
                if (nz > 8)
                {
                    noofzone = "8";
                }
                //string[] timingarray = new string[0];
                //    for(int ii=1;ii<9;ii++)
                //    {
                //        if(ds.Tables["Billing1"].Rows[0][ii].ToString()!="")
                //        {
                //Array.Resize(ref timingarray, timingarray.Length + 1);
                //timingarray[timingarray.Length - 1] = ds.Tables["Billing1"].Rows[0][ii].ToString();
                //    }
                //        noofzone = timingarray.Length.ToString();
                //    }
                if (ds.Tables["Billing"].Rows.Count >= 1&&(noofzone=="8"||noofzone=="7"))
                {
                    //   LoadSurvey objRpt = new LoadSurvey();
                    if (t1kvamd != "" && t1kwmd != ""&&t1kvah!="")
                    {
                        TOD11 objRpt = new TOD11();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if(t1kvamd == "" && t1kwmd == "")
                    {
                        TOD8zonewithoutMD objRpt = new TOD8zonewithoutMD();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();

                    }
                    else if (t1kvamd == "" && t1kvah == "")
                    {
                        TOD8zonewithoutkvah objRpt = new TOD8zonewithoutkvah();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }

               else if (ds.Tables["Billing"].Rows.Count >= 1&&(noofzone=="2"||noofzone=="1"))
                {
                    if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                    {
                        TOD2zone objRpt = new TOD2zone();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }

                    else if (t1kvamd == "" && t1kwmd == "")
                    {
                        TOD2zonewithoutMD objRpt = new TOD2zonewithoutMD();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (t1kvamd == "" && t1kvah == "")
                    {
                        TOD2zonewithoutkvah objRpt = new TOD2zonewithoutkvah();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                
               else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "4"||noofzone=="3"))
                {
                    if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                    {
                        TOD4zone objRpt = new TOD4zone();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (t1kvamd == "" && t1kwmd == "")
                    {
                        TOD4zonewithoutMD objRpt = new TOD4zonewithoutMD();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (t1kvamd == "" && t1kvah == "")
                    {
                        TOD4zonewithoutkvah objRpt = new TOD4zonewithoutkvah();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }

                else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "6"||noofzone=="5"))
                {
                    if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                    {
                        TOD6zone objRpt = new TOD6zone();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (t1kvamd == "" && t1kwmd == "")
                    {
                        TOD6zonewithoutMD objRpt = new TOD6zonewithoutMD();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else if (t1kvamd == "" && t1kvah == "")
                    {
                        TOD6zonewithoutkvah objRpt = new TOD6zonewithoutkvah();
                        // todd objRpt = new todd();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }


                }

                //else if (ds.Tables["Billing"].Rows.Count >= 1 && noofzone == "8")
                //{
                //    TOD8zone objRpt = new TOD8zone();
                //    // todd objRpt = new todd();
                //    objRpt.SetDataSource(ds);
                //    objRpt.SetDatabaseLogon(login, passWd);
                //    crystalReportViewer1.ReportSource = objRpt;
                //    crystalReportViewer1.Refresh();
                //    con.Close();
                //}
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
                
                   
            }
                else if (comboBox1.Text == "Programmable Parameter")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }




                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                //da = new OleDbDataAdapter(sql1, con);
                //da.Fill(ds, "Billing1");
                string sql11 = "SELECT * FROM consumer_report WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                query1 = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";
                //   con.Open();
               cmd1 = new OleDbCommand(query1, con);
                string pseq = (cmd1.ExecuteScalar().ToString());
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    //   LoadSurvey objRpt = new LoadSurvey();
                    if ( mtrtype == "3phase"&&pseq!="")
                    {
                        Programable_Parameter objRpt = new Programable_Parameter();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                    else
                    {
                        Programable_Parameter_withoutPSeq objRpt = new Programable_Parameter_withoutPSeq();
                        objRpt.SetDataSource(ds);
                        objRpt.SetDatabaseLogon(login, passWd);
                        crystalReportViewer1.ReportSource = objRpt;
                        crystalReportViewer1.Refresh();
                        con.Close();
                    }
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "Self Diagnostic")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }
               
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    // LoadSurvey objRpt = new LoadSurvey();
                    Status1 objRpt = new Status1();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "Transaction Event")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    //   LoadSurvey objRpt = new LoadSurvey();
                //   transcationtamp objRpt = new transcationtamp();
                  //  Tranction_tamp objRpt = new Tranction_tamp();
                    transaction_event objRpt = new transaction_event();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            else if (comboBox1.Text == "Active TOD Zone")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
               // string sql1 = "SELECT * FROM Active_TODzones WHERE [Index] = " + checkindbill1 + "";
                string sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    //   LoadSurvey objRpt = new LoadSurvey();
                  //  Active_TOD objRpt = new Active_TOD();
                    TOD_timming objRpt = new TOD_timming();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "Passive TOD Zone")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM passive_TODzones_Up WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    //   LoadSurvey objRpt = new LoadSurvey();
                   // Passive_TOD objRpt = new Passive_TOD();
                    Passive_TOD_timming objRpt = new Passive_TOD_timming();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "Active Season")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM Active_Season WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    //   LoadSurvey objRpt = new LoadSurvey();
                    Activeseaon objRpt = new Activeseaon();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
                else if (comboBox1.Text == "Passive Season")
            {
                DataSet ds = new DataSet();

                string g = listBox1.SelectedItem.ToString();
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

                    if (hh[2] == "")
                    {
                        gg = hh[1] + "  " + hh[3];
                    }
                    else
                    {
                        gg = hh[1] + " " + hh[2];
                    }
                }

                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                con.Open();
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill1 = (cmd.ExecuteScalar().ToString());
                //  string checkindbill1 = "1";
                string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                //   con.Open();
                OleDbCommand cmd1 = new OleDbCommand(query1, con);
                string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                if (chechmtrtype.Contains("3P-4W"))
                {
                    mtrtype = "3phase";
                }
                else
                {
                    mtrtype = "1phase";
                }
                string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                da.Fill(ds, "GeneralTbl");
                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                da1.Fill(ds, "GeneralTbl1");
                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                {
                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                    // c.Open();
                    cmd1 = new OleDbCommand(Test, con);
                    dr1 = cmd1.ExecuteReader();
                }
                string sql1 = "SELECT * FROM passive_Season WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                if (ds.Tables["Billing1"].Rows.Count >= 1)
                {
                    //   LoadSurvey objRpt = new LoadSurvey();
                    passiveseaon objRpt = new passiveseaon();
                    objRpt.SetDataSource(ds);
                    objRpt.SetDatabaseLogon(login, passWd);
                    crystalReportViewer1.ReportSource = objRpt;
                    crystalReportViewer1.Refresh();
                    con.Close();
                }
                else
                {
                    MessageBox.Show(" DATA NOT AVAILABLE IN REPORT");
                    con.Close();
                }
            }
            con.Close();
        }
            con.Close();
        }
        string TempFolder = "";
        string path = "";
        Int32 srindex;
        Int32 ph = 1;
        OleDbDataReader dr;
        OleDbDataAdapter da;
        string gg = "";
        private void button2_Click(object sender, EventArgs e)
        {
            con.Close();
            string login = "";
            string passWd = "aewsiddhant";
            try
            {
                progressBar1.Value = 0;
                string connectionString = null;
                string sql = null;
                con = new OleDbConnection(ConnectionString);
                con.Close();
                con.Open();

                if (listBox1.SelectedIndex >= 0)
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };
                    string mtr = "";
                    string g = listBox1.SelectedItem.ToString();
                    hh = g.Split(' ', '\r');
                   
                    mtr = hh[0];

                    gg = hh[1] + " " + hh[2];

                    string gg1 = hh[1] + hh[2];
                    string DATE = hh[1].Replace("/", "");
                    string TIME = hh[2].Replace(":", "");
                   gg1= gg1.Replace("/", "");
                   gg1 = gg1.Replace(":", "");
                    string meterserialno = listBox1.SelectedItem.ToString();
                    string Index = listBox1.SelectedIndex.ToString();
                    srindex = (Convert.ToInt32(Index) + 1);
                    sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + srindex + "";
                    OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                    DataSet ds1 = new DataSet();
                    dscmd.Fill(ds1, "GeneralTbl");
                  
                    //  con.Close();
                    string select_table11 = "SELECT History FROM TOD2 where Index LIKE'" + ph + "'";
                    cmd = new OleDbCommand(select_table11, con);
                    string ConsumerLocation1 = (String)cmd.ExecuteScalar();

                    SaveFileDialog _SD = new SaveFileDialog();

                    
                    ////if (ConsumerLocation1 == null)
                    ////{
                    ////    _SD.InitialDirectory = @"C:\";
                    ////    _SD.FileName = @"C:\";
                    ////}
                    ////else
                    ////{
                    ////    _SD.InitialDirectory = ConsumerLocation1;
                    ////    _SD.FileName = ConsumerLocation1;
                    ////}
                    ////if (_SD.ShowDialog() == DialogResult.OK)
                    ////{
                    ////    path = _SD.FileName;
                    ////}
                    string foldername1 = "DLSMRP";
                    string allpath = mtr + "_" + DATE+"_"+TIME;
                 //   string allpath = mtr +"_"+ gg1;
                    if (!Directory.Exists(@"C:\AEWBCS\Ordain_V1.1.10\" + foldername1))
                    {
                        Directory.CreateDirectory(@"C:\AEWBCS\Ordain_V1.1.10\" + foldername1);
                    }
                    string abz = (@"C:\AEWBCS\\Ordain_V1.1.10\\DLSMRP\\" + allpath);
                    if (Directory.Exists(@"C:\AEWBCS\Ordain_V1.1.10\DLSMRP\"))
                        {

                            Directory.CreateDirectory(@"C:\AEWBCS\Ordain_V1.1.10\DLSMRP\" + allpath);

                            path = @"C:\AEWBCS\Ordain_V1.1.10\DLSMRP\" + allpath;
                           
                        }
                  //  }
                    TempFolder = path;
                    //String del = "Delete from TOD2";
                
                    //cmd = new OleDbCommand(del, con);
                    //dr = cmd.ExecuteReader();
                    //dr.Close();

                    //sql = "Insert into TOD2([Index]) values (" + ph + ")";
                    //cmd = new OleDbCommand(sql, con);
                    //cmd.ExecuteScalar();
                    //sql = "UPDATE TOD2 SET [History] =('" + TempFolder + "')  WHERE [Index]=(" + ph + ")";
                    //cmd = new OleDbCommand(sql, con);
                    //cmd.ExecuteScalar();
                    //if (Directory.Exists(TempFolder))
                    //{
                    //    string[] FileList = Directory.GetFiles(TempFolder);
                    //    foreach (string fnam in FileList)
                    //        File.Delete(fnam);
                    //    Directory.Delete(TempFolder);
                    //}
                    //Directory.CreateDirectory(TempFolder);

                    if (progressBar1.Value >= 90)
                        progressBar1.Value = 10;
                    progressBar1.Value = progressBar1.Value + 10;
                    string query11 = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                 //   con.Open();
                   cmd = new OleDbCommand(query11, con);
                    string checkindbill11 = (cmd.ExecuteScalar().ToString());
                    //  string checkindbill1 = "1"; Logical Device name
                    string query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill11 + "";
                    //   con.Open();
                    OleDbCommand cmd1 = new OleDbCommand(query1, con);
                    string chechmtrtype = (cmd1.ExecuteScalar().ToString());
                    string query111 = "Select [MeterDetail] from GeneralTbl where [Index] = " + checkindbill11 + "";
                    //   con.Open();
                    OleDbCommand cmd11 = new OleDbCommand(query111, con);
                    string mtrde = (cmd11.ExecuteScalar().ToString());
                    if (chechmtrtype.Contains("3P-4W"))
                    {
                        mtrtype = "3phase";
                    }
                    else
                    {
                        mtrtype = "1phase";
                    }
                    ExportOptions CrExportOptions;
                    DiskFileDestinationOptions CrDiskFileDestinationOptions = new DiskFileDestinationOptions();
                    PdfRtfWordFormatOptions CrFormatTypeOptions = new PdfRtfWordFormatOptions();
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                    ///  con.Open();
                    cmd = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                    for (int i = 0; i <comboBox1.Items.Count; i++)
                    {
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;
                        if (comboBox1.Items[i] == "Name Plate Details")
                        {
                            try
                            {
                                DataSet ds = new DataSet();

                                //            string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                ////  con.Open();
                                //  cmd = new OleDbCommand(query, con);
                                //  string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][0].ToString() != "")
                                {
                                    NamePlatedetails cryRpt = new NamePlatedetails();

                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Name Plate Details.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                            catch
                            {
                            }

                        }

                        else if (comboBox1.Items[i] == "Instantaneous Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                // string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                //// con.Open();
                                //cmd = new OleDbCommand(query, con);
                                // string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                string earth = ds.Tables["Billing1"].Rows[0][68].ToString();
                                string Reverse = ds.Tables["Billing1"].Rows[0][69].ToString();
                                string Neutral_Loss = ds.Tables["Billing1"].Rows[0][70].ToString();
                                string kwhexport = ds.Tables["Billing1"].Rows[0][61].ToString();
                                string kvahexport = ds.Tables["Billing1"].Rows[0][62].ToString();
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[1].Rows[0][1].ToString() != "")
                                {
                                    if (mtrtype == "1phase")
                                    {
                                        if (kwhexport == "" && kvahexport == "" && earth == "" && Reverse == "" && Neutral_Loss == "")
                                        {

                                            INST cryRpt = new INST();

                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();


                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Instantaneous Profile.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                        }
                                        else if (kwhexport == "" && kvahexport == "" && earth != "" && Reverse != "" && Neutral_Loss != "")
                                        {
                                            INST_Uttranchal_ cryRpt = new INST_Uttranchal_();

                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();


                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Instantaneous Profile.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                        }
                                    }
                                    else
                                    {
                                        phaseINST cryRpt = new phaseINST();

                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();


                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Instantaneous Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "Daily Load Profile" || comboBox1.Items[i] == "Daily Load Profile(Consumption)")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //  string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                /////  con.Open();
                                // cmd = new OleDbCommand(query, con);
                                //  string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                //da = new OleDbDataAdapter(sql1, con);
                                //da.Fill(ds, "Billing1");
                                string sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");

                                string sssql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sssql1, con);
                                da.Fill(ds, "inst_pro");
                                string earth = ds.Tables["inst_pro"].Rows[0][68].ToString();
                                string Reverse = ds.Tables["inst_pro"].Rows[0][69].ToString();
                                string Neutral_Loss = ds.Tables["inst_pro"].Rows[0][70].ToString();
                                if (ds.Tables["inst_pro"].Rows.Count >= 1 && earth != "" && Reverse != "" && Neutral_Loss != "")
                                {
                                    Dayload_Ukpcl cryRpt = new Dayload_Ukpcl();


                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();

                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Profile(Consumption).pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }



                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                                {

                                    Dayload cryRpt = new Dayload();
                                    // DyLoad cryRpt = new DyLoad();


                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();

                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Daily Load Profile.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "Block Load Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //     string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                ////     con.Open();
                                //    cmd = new OleDbCommand(query, con);
                                //     string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                //da = new OleDbDataAdapter(sql1, con);
                                //da.Fill(ds, "Billing1");
                                string sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                                {
                                    if (mtrtype == "1phase")
                                    {
                                        LoadSurvey cryRpt = new LoadSurvey();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    // }
                                    else
                                    {
                                        phaseLoadSurvey cryRpt = new phaseLoadSurvey();

                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Block Load Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "Active TOD Zone")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");

                                string sql1 = "SELECT * FROM TODzones_Up WHERE [Index] = " + checkindbill1 + "";

                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && mtrtype == "1phase") //&& ds.Tables[0].Rows[0][3].ToString() != "")
                                {
                                    TOD_timming cryRpt = new TOD_timming();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Active_TOD_Zone.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();




                                }
                                else if (ds.Tables["Billing1"].Rows.Count >= 1 && mtrtype == "3phase") //&& ds.Tables[0].Rows[0][3].ToString() != "")
                                {

                                    TOD_timming_3p cryRpt = new TOD_timming_3p();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Active_TOD_Zone.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "Power Failure")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //   string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                /////   con.Open();
                                //  cmd = new OleDbCommand(query, con);
                                //   string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                //da = new OleDbDataAdapter(sql1, con);
                                //da.Fill(ds, "Billing1");
                                string sql1 = "SELECT * FROM Up_Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                                {
                                    //   LoadSurvey objRpt = new LoadSurvey();
                                    Power_Fail cryRpt = new Power_Fail();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Power_Failure.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "Other Tamper Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                /////    con.Open();
                                //  cmd = new OleDbCommand(query, con);
                                //    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                //da = new OleDbDataAdapter(sql1, con);
                                //da.Fill(ds, "Billing1");
                                string sql1 = "SELECT * FROM Voltage_tamp WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                //   LoadSurvey objRpt = new LoadSurvey();
                                if (ds.Tables["Billing1"].Rows.Count >= 1)
                                {
                                    if (mtrtype == "1phase")
                                    {
                                        Tamp cryRpt = new Tamp();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Tamper Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else
                                    {
                                        Phase_Tamp cryRpt = new Phase_Tamp();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Tamper Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                }
                            }
                            catch
                            {
                            }

                        }
                        else if (comboBox1.Items[i] == "Billing Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                /////    con.Open();
                                //   cmd = new OleDbCommand(query, con);
                                //    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                //da = new OleDbDataAdapter(sql1, con);
                                //da.Fill(ds, "Billing1");
                                string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1)
                                {
                                    if (mtrtype == "1phase")
                                    {
                                        string sql2 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                                        da = new OleDbDataAdapter(sql1, con);
                                        da.Fill(ds, "Billing1");
                                        string mnthlytamper = ds.Tables["Billing1"].Rows[0][65].ToString();
                                        if (mnthlytamper == "" && ds.Tables[0].Rows[0][2].ToString() != "")
                                        {
                                            //   LoadSurvey objRpt = new LoadSurvey();
                                            Billing cryRpt = new Billing();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();
                                        }
                                        else
                                        {
                                            Billingwithtampercnt cryRpt = new Billingwithtampercnt();
                                            cryRpt.SetDataSource(ds);
                                            cryRpt.SetDatabaseLogon(login, passWd);
                                            crystalReportViewer1.ReportSource = cryRpt;
                                            crystalReportViewer1.Refresh();
                                            CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile.pdf";
                                            CrExportOptions = cryRpt.ExportOptions;
                                            {
                                                CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                                CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                                CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                                CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                            }
                                            cryRpt.Export();

                                        }
                                    }
                                    else
                                    {
                                        phaseBilling cryRpt = new phaseBilling();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Billing Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "TOD")
                        {
                            try
                            {
                            DataSet ds = new DataSet();
                            //string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                            ////    con.Open();
                            //cmd = new OleDbCommand(query, con);
                            //string checkindbill1 = (cmd.ExecuteScalar().ToString());
                            //  string checkindbill1 = "1";
                            sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                            OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                            da.Fill(ds, "GeneralTbl");
                            //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                            //da = new OleDbDataAdapter(sql1, con);
                            //da.Fill(ds, "Billing1");
                            string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing");
                            sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
                            // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            //   LoadSurvey objRpt = new LoadSurvey();
                            sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                            // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing");

                            string t1kwmd = ds.Tables["Billing"].Rows[0][31].ToString();
                            string t1kvamd = ds.Tables["Billing"].Rows[0][49].ToString();
                            string t1kvah = ds.Tables["Billing"].Rows[0][19].ToString();

                            sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
                            // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(sql1, con);
                            da.Fill(ds, "Billing1");
                            string noofzone = ds.Tables["Billing1"].Rows[0][0].ToString();
                            //if (ds.Tables["Billing1"].Rows.Count >= 1)
                            //{

                            if (ds.Tables["Billing1"].Rows.Count >= 1 && (noofzone == "8" || noofzone == "7") && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                                {
                                    TOD11 cryRpt = new TOD11();
                                    // todd objRpt = new todd();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (t1kvamd == "" && t1kwmd == "")
                                {
                                    TOD8zonewithoutMD cryRpt = new TOD8zonewithoutMD();
                                    // todd objRpt = new todd();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                                else if (t1kvamd == "" && t1kvah == "")
                                {
                                    TOD8zonewithoutkvah cryRpt = new TOD8zonewithoutkvah();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                            }


                            else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "2" || noofzone == "1") && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                                {
                                    TOD2zone cryRpt = new TOD2zone();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                                else if (t1kvamd == "" && t1kwmd == "")
                                {
                                    TOD2zonewithoutMD cryRpt = new TOD2zonewithoutMD();
                                    // todd objRpt = new todd();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                                else if (t1kvamd == "" && t1kvah == "")
                                {
                                    TOD2zonewithoutkvah cryRpt = new TOD2zonewithoutkvah();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                            }
                            else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "4" || noofzone == "3") && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                                {
                                    TOD4zone cryRpt = new TOD4zone();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();

                                }
                                else if (t1kvamd == "" && t1kwmd == "")
                                {
                                    TOD4zonewithoutMD cryRpt = new TOD4zonewithoutMD();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (t1kvamd == "" && t1kvah == "")
                                {
                                    TOD4zonewithoutkvah cryRpt = new TOD4zonewithoutkvah();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();


                                }
                            }
                            else if (ds.Tables["Billing"].Rows.Count >= 1 && (noofzone == "6" || noofzone == "5") && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                if (t1kvamd != "" && t1kwmd != "" && t1kvah != "")
                                {
                                    TOD6zone cryRpt = new TOD6zone();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (t1kvamd == "" && t1kwmd == "")
                                {
                                    TOD6zonewithoutMD cryRpt = new TOD6zonewithoutMD();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                                else if (t1kvamd == "" && t1kvah == "")
                                {
                                    TOD6zonewithoutkvah cryRpt = new TOD6zonewithoutkvah();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\TOD.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                              
                            }
                            catch
                            {
                            }

                        }
                        else if (comboBox1.Items[i] == "Programmable Parameter")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //  string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                ////  con.Open();
                                //   cmd = new OleDbCommand(query, con);
                                //  string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                //string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                                //da = new OleDbDataAdapter(sql1, con);
                                //da.Fill(ds, "Billing1");
                                string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                query1 = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";
                                //   con.Open();
                                cmd1 = new OleDbCommand(query1, con);
                                string pseq = (cmd1.ExecuteScalar().ToString());
                                //   LoadSurvey objRpt = new LoadSurvey();
                                if (ds.Tables["Billing1"].Rows.Count >= 1)
                                {
                                    if (pseq != "")
                                    {
                                        Programable_Parameter cryRpt = new Programable_Parameter();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Programable_Parameter.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else
                                    {
                                        Programable_Parameter_withoutPSeq cryRpt = new Programable_Parameter_withoutPSeq();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Programable_Parameter.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "Self Diagnostic")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                ////    con.Open();
                                //     cmd = new OleDbCommand(query, con);
                                //    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");

                                string sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                //   LoadSurvey objRpt = new LoadSurvey();
                                if (ds.Tables["Billing1"].Rows.Count >= 1)
                                {
                                    Status1 cryRpt = new Status1();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\selfDiagnostic.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "Voltage Tamper Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                g = listBox1.SelectedItem.ToString();

                                query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                con.Open();
                                cmd = new OleDbCommand(query, con);
                                checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                                //   con.Open();
                                cmd1 = new OleDbCommand(query1, con);
                                chechmtrtype = (cmd1.ExecuteScalar().ToString());
                                if (chechmtrtype.Contains("3P-4W"))
                                {
                                    mtrtype = "3phase";
                                }
                                else
                                {
                                    mtrtype = "1phase";
                                }
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                da1.Fill(ds, "GeneralTbl1");
                                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                {
                                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                    cmd1 = new OleDbCommand(Test, con);
                                    dr1 = cmd1.ExecuteReader();
                                }
                                string sql1 = "SELECT * FROM Up_Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1)
                                {
                                    if (mtrtype == "3phase")
                                    {
                                        Voltage_Phase_Tamp cryRpt = new Voltage_Phase_Tamp();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage_Tamper.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else
                                    {
                                        Single_Voltage_Phase_Tamp cryRpt = new Single_Voltage_Phase_Tamp();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Voltage_Tamper.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }

                                }
                            }
                            catch
                            {
                            }
                         }
                        else if (comboBox1.Items[i] == "Current Tamper Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();

                                query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                       
                                cmd = new OleDbCommand(query, con);
                                checkindbill1 = (cmd.ExecuteScalar().ToString());
                                query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                                cmd1 = new OleDbCommand(query1, con);
                                chechmtrtype = (cmd1.ExecuteScalar().ToString());
                                if (chechmtrtype.Contains("3P-4W"))
                                {
                                    mtrtype = "3phase";
                                }
                                else
                                {
                                    mtrtype = "1phase";
                                }
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                da1.Fill(ds, "GeneralTbl1");
                                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                {
                                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                    // c.Open();
                                    cmd1 = new OleDbCommand(Test, con);
                                    dr1 = cmd1.ExecuteReader();
                                }
                                string sql1 = "SELECT * FROM Up_Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1)
                                {
                                    if (mtrtype == "3phase")
                                    {
                                        Current_Phase_Tamp cryRpt = new Current_Phase_Tamp();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current_Tamper.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else
                                    {

                                        singlephaseCurrent_Phase_Tamp cryRpt = new singlephaseCurrent_Phase_Tamp();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Current_Tamper.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                }
                            }
                            catch
                            {
                            }
                        }

                        else if (comboBox1.Items[i] == "NONROLLOVER TAMPER Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();

                                g = listBox1.SelectedItem.ToString();

                                query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                               
                                cmd = new OleDbCommand(query, con);
                                checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                query1 = "Select [METER TYPE] from GeneralTbl where [Index] = " + checkindbill1 + "";
                                //   con.Open();
                                cmd1 = new OleDbCommand(query1, con);
                                chechmtrtype = (cmd1.ExecuteScalar().ToString());
                                if (chechmtrtype.Contains("3P-4W"))
                                {
                                    mtrtype = "3phase";
                                }
                                else
                                {
                                    mtrtype = "1phase";
                                }
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");
                                string sql11 = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + mtr + "'";
                                OleDbDataAdapter da1 = new OleDbDataAdapter(sql11, con);
                                da1.Fill(ds, "GeneralTbl1");
                                if (ds.Tables["GeneralTbl1"].Rows.Count == 0)
                                {
                                    string Test = "INSERT INTO UploadTxtfile " + "([ConsumerName],[ConsumerID],[Location],[MeterserialNo]) VALUES('" + "N/A" + "','" + "N/A" + "','" + "N/A" + "','" + mtr + "')";
                                    cmd1 = new OleDbCommand(Test, con);
                                    dr1 = cmd1.ExecuteReader();
                                }
                                string sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + " order by [Temper_index]";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                if (ds.Tables["Billing1"].Rows.Count >= 1)
                                {
                                    if (mtrtype == "3phase")
                                    {
                                        //  phaseTamper objRpt = new phaseTamper();
                                        // Tamper objRpt = new Tamper();
                                        NONROLLOVER_TAMPER_Profile cryRpt = new NONROLLOVER_TAMPER_Profile();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\NONROLLOVER_TAMPER.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else
                                    {
                                        Single_Phase_NONROLLOVER_TAMPER_Profile cryRpt = new Single_Phase_NONROLLOVER_TAMPER_Profile();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\NONROLLOVER_TAMPER_Event.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "Transaction Event")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                ////    con.Open();
                                //   cmd = new OleDbCommand(query, con);
                                //    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");

                                string sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                //   LoadSurvey objRpt = new LoadSurvey();
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                                {
                                    transaction_event cryRpt = new transaction_event();
                                    cryRpt.SetDataSource(ds);
                                    cryRpt.SetDatabaseLogon(login, passWd);
                                    crystalReportViewer1.ReportSource = cryRpt;
                                    crystalReportViewer1.Refresh();
                                    CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\Transcation_Event.pdf";
                                    CrExportOptions = cryRpt.ExportOptions;
                                    {
                                        CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                        CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                        CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                        CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                    }
                                    cryRpt.Export();
                                }
                            }
                            catch
                            {
                            }
                        }
                        else if (comboBox1.Items[i] == "POH Profile")
                        {
                            try
                            {
                                DataSet ds = new DataSet();
                                //    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
                                ////    con.Open();
                                //   cmd = new OleDbCommand(query, con);
                                //    string checkindbill1 = (cmd.ExecuteScalar().ToString());
                                //  string checkindbill1 = "1";
                                sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                                OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                                da.Fill(ds, "GeneralTbl");

                                string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                                da = new OleDbDataAdapter(sql1, con);
                                da.Fill(ds, "Billing1");
                                //   LoadSurvey objRpt = new LoadSurvey();
                                if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables["Billing1"].Rows[0][66].ToString() != "" && ds.Tables["Billing1"].Rows[0][67].ToString() != "" && ds.Tables["Billing1"].Rows[0][68].ToString() != "")
                                {
                                    if (mtrtype == "3phase" && mtrde.Contains("Allied"))
                                    {
                                        Transaction1 cryRpt = new Transaction1();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else if (mtrtype == "3phase" && mtrde.Contains("GENUS"))
                                    {
                                        GenusTransaction1 cryRpt = new GenusTransaction1();

                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else if (mtrtype == "3phase" && mtrde.Contains("HPL"))
                                    {
                                        HPLTransaction1 cryRpt = new HPLTransaction1();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else if (mtrtype == "3phase" && mtrde.Contains("LARSEN AND TOUBRO LIMITED"))
                                    {
                                        LNTTransaction1 cryRpt = new LNTTransaction1();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else if (mtrtype == "3phase" && mtrde.Contains("AVON"))
                                    {
                                        AvonTransaction1 cryRpt = new AvonTransaction1();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                    else
                                    {
                                        otherTransaction1 cryRpt = new otherTransaction1();
                                        cryRpt.SetDataSource(ds);
                                        cryRpt.SetDatabaseLogon(login, passWd);
                                        crystalReportViewer1.ReportSource = cryRpt;
                                        crystalReportViewer1.Refresh();
                                        CrDiskFileDestinationOptions.DiskFileName = TempFolder + @"\POH_Profile.pdf";
                                        CrExportOptions = cryRpt.ExportOptions;
                                        {
                                            CrExportOptions.ExportDestinationType = ExportDestinationType.DiskFile;
                                            CrExportOptions.ExportFormatType = ExportFormatType.PortableDocFormat;
                                            CrExportOptions.DestinationOptions = CrDiskFileDestinationOptions;
                                            CrExportOptions.FormatOptions = CrFormatTypeOptions;
                                        }
                                        cryRpt.Export();
                                    }
                                }
                            }
                            catch
                            {
                            }
                        }
                      
                        if (progressBar1.Value >= 90)
                            progressBar1.Value = 10;
                        progressBar1.Value = progressBar1.Value + 10;

                    }
                    if (progressBar1.Value <= 90)
                        progressBar1.Value = 100;
                    //  progressBar2.Value = progressBar2.Value + 10;
                    MessageBox.Show("PDF generated and saved successfully.\r\n\r\nFile Location:\r\n" + path, "PDF Generation Successful", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    //  GeneratePdfWorker.RunWorkerAsync();
                    con.Close();
                }
                else
                    {
                    MessageBox.Show("First select the Meter from MeterList.");
                    }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.ToString());
            }
            con.Close();
        }
        string startdt, finaldt;
        string[] mtraray = new string[0];
        ColumnHeader header = new ColumnHeader();
        private void button3_Click(object sender, EventArgs e)
        {
            if (comboBox2.SelectedItem.ToString() == "MeterSrNo")
            {


                listBox1.Items.Clear();
                listView1.Items.Clear();
                label3.Visible = true;
                textBox1.Visible = true;
                label3.Text = "Enter Meter SR No";
                dateTimePicker1.Visible = false;
                button3.Visible = true;

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sr = textBox1.Text; ;
                string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + sr + "'";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);
             //string gg="SELECT * FROM base.columns WHERE TABLE_NAME=GeneralTbl AND TABLE_SCHEMA=PUBLIC";
             //OleDbDataAdapter dscmd1 = new OleDbDataAdapter(gg, con);
             //DataTable ds1 = new DataTable();
             //dscmd1.Fill(ds1);
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][1].ToString();
                    if (mr != "" && r != "")
                    {
                        string mrr = mr + " " + r;
                        Array.Resize(ref mtraray, mtraray.Length + 1);

                        mtraray[mtraray.Length - 1] = mrr;
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    listBox1.Items.Add(mtraray[i]);
                    //      listView1.Items.Add(mtraray[i]);
                }
                textBox1.Clear();
                textBox1.Clear();
                textBox1.Visible = true;
                comboBox2.Text = "";
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    listBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                            listBox1.Items.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (listBox1.Items.Count > 0)
                            listBox1.SelectedIndex = 0;

                    }
                    textBox1.Clear();
                    textBox1.Visible = false;
                    label3.Visible = false;
                }
                con.Close();
            }
            else if (comboBox2.SelectedItem.ToString() == "MeterRTC")
            {
               

                listBox1.Items.Clear();
                //   listView1.Items.Clear();
                listBox1.Items.Clear();
                label3.Visible = true;
                label3.Text = "Select RTC";
                textBox1.Visible = false;
                dateTimePicker1.Visible = true;
                button3.Visible = true;
                // groupBox6.Visible = false; 
                //  groupBox2.Visible = false; 
                con = new OleDbConnection(ConnectionString);
                con.Open();
                //  string sr = textBox1.Text;
                string time = dateTimePicker1.Value.ToString();
                time = time.Replace("-", "/");
                string[] hh = new string[0];
                string[] ar = new string[1] { " " };

                hh = time.Split(' ', '\r');
                string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where Date = '" + hh[0] + "'";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);
                // con.Close();
                //string[] editedarray2 = new string[ds.Rows.Count];
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][1].ToString();
                    if (mr != "" && r != "")
                    {
                        string mrr = mr + " " + r;
                        Array.Resize(ref mtraray, mtraray.Length + 1);
                        //   mtraray[mtraray.Length - 1] = r;
                        mtraray[mtraray.Length - 1] = mrr;
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    listBox1.Items.Add(mtraray[i]);
                    //  listView1.Items.Add(mtraray[i]);
                }
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    listBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                            listBox1.Items.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (listBox1.Items.Count > 0)
                            listBox1.SelectedIndex = 0;

                    }
                }
                label3.Visible = true;
                dateTimePicker1.Visible = true;
                con.Close();
            }
            if (comboBox2.SelectedItem.ToString() == "CMRI_ID")
            {
                dateTimePicker1.Visible = false;
                textBox1.Visible = false;
                label3.Visible = false;
                listView1.Visible = true;

                if (listView1.Columns.Count != 1)
                {
                    header.Text = "CMRI_ID_SERIAL Number";


                    listView1.Columns.Add("CMRI_ID_SERIAL Number", 300);
                }

                listBox1.Items.Clear();
                listView1.Items.Clear();
               
                dateTimePicker1.Visible = false;
                button3.Visible = true;

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "SELECT distinct Cmriid  FROM CMRIID ";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);
               

                for (int i = 0; i < ds.Rows.Count; i++)
                {
                   // string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][0].ToString();
                  //  string mrr = mr + " " + r;
                    Array.Resize(ref mtraray, mtraray.Length + 1);
                    mtraray[mtraray.Length - 1] = r;

                    // mtraray[mtraray.Length - 1] = mrr;
                }
                Array.Sort(mtraray);
                listView1.BackColor = Color.Gray;
                for (int i = 0; i < mtraray.Length; i++)
                {
                    //  listBox1.Items.Add(mtraray[i]);
                    listView1.Items.Add(mtraray[i]);
                }
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                   //listView1.

                }
                con.Close();
            }
          else  if (comboBox2.SelectedItem.ToString() == "ConsumerID")
            {

                listBox1.Items.Clear();
                listView1.Items.Clear();
                label3.Visible = true;
                textBox1.Visible = true;
                label3.Text = "Enter ConsumerID";
                dateTimePicker1.Visible = false;
                button3.Visible = true;

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "Select [MeterserialNo] from UploadTxtfile where [ConsumerID] = '" + textBox1.Text + "'";
                cmd = new OleDbCommand(sql, con);
               string sr = Convert.ToString(cmd.ExecuteScalar());
                //string sr = textBox1.Text; ;
                sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + sr + "'";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);

                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][1].ToString();
                    if (mr != "" && r != "")
                    {
                        string mrr = mr + " " + r;
                        Array.Resize(ref mtraray, mtraray.Length + 1);

                        mtraray[mtraray.Length - 1] = mrr;
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    listBox1.Items.Add(mtraray[i]);
                    //      listView1.Items.Add(mtraray[i]);
                }
                textBox1.Clear();
                textBox1.Visible = true;
                comboBox2.Text = "";
                label3.Visible = true;
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    listBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                            listBox1.Items.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (listBox1.Items.Count > 0)
                            listBox1.SelectedIndex = 0;

                    }
                    textBox1.Clear();
                    textBox1.Visible = false;
                    label3.Visible = false;
                }
                con.Close(); ;
            }
            else if (comboBox2.SelectedItem.ToString() == "Location")
            {

                listBox1.Items.Clear();
                listView1.Items.Clear();
                label3.Visible = true;
                textBox1.Visible = true;
                label3.Text = "Enter Location";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                DataTable ds = new DataTable();
                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "Select [MeterserialNo] from UploadTxtfile where [Location] = '" + textBox1.Text + "'";
                //cmd = new OleDbCommand(sql, con);
                //string sr = Convert.ToString(cmd.ExecuteScalar());
                OleDbDataAdapter dscmd1 = new OleDbDataAdapter(sql, con);
                DataTable ds1 = new DataTable();
                dscmd1.Fill(ds1);
                for (int i1 = 0; i1 < ds1.Rows.Count; i1++)
                {

                    sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterSerialNo = '" + ds1.Rows[i1][0].ToString() + "'";
                    //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                    OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                    ds = new DataTable();
                    dscmd.Fill(ds);

                    for (int i = 0; i < ds.Rows.Count; i++)
                    {
                        string mr = ds.Rows[i][0].ToString();
                        string r = ds.Rows[i][1].ToString();
                        if (mr != "" && r != "")
                        {
                            string mrr = mr + " " + r;
                            Array.Resize(ref mtraray, mtraray.Length + 1);

                            mtraray[mtraray.Length - 1] = mrr;
                        }
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    listBox1.Items.Add(mtraray[i]);
                    //      listView1.Items.Add(mtraray[i]);
                }
                textBox1.Clear();
               // textBox1.Visible = false;
                comboBox2.Text = "";
              //  label3.Visible = false;
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    listBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                            listBox1.Items.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (listBox1.Items.Count > 0)
                            listBox1.SelectedIndex = 0;

                    }
                    textBox1.Clear();
                    textBox1.Visible = false;
                    label3.Visible = false;
                }
                con.Close(); ;
            }
            if (comboBox2.SelectedItem.ToString() == "Make")
            {
              

                listBox1.Items.Clear();
                //listView1.Items.Clear();
                //label3.Visible = true;
                //textBox1.Visible = true;
                //label3.Text = "Enter Meter SR No";
                //dateTimePicker1.Visible = false;
                button3.Visible = true;

                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sr = textBox1.Text; ;
                string sql = "SELECT [MeterSerialNo],[Real Time Clock (Date and Time)] FROM GeneralTbl where MeterDetail = '" + comboBox3.SelectedItem.ToString() + "'";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);
                //string gg="SELECT * FROM base.columns WHERE TABLE_NAME=GeneralTbl AND TABLE_SCHEMA=PUBLIC";
                //OleDbDataAdapter dscmd1 = new OleDbDataAdapter(gg, con);
                //DataTable ds1 = new DataTable();
                //dscmd1.Fill(ds1);
                mtraray = new string[0];
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][1].ToString();
                    if (mr != "" && r != "")
                    {
                        string mrr = mr + " " + r;
                        Array.Resize(ref mtraray, mtraray.Length + 1);

                        mtraray[mtraray.Length - 1] = mrr;
                    }
                }
                Array.Sort(mtraray);
                for (int i = 0; i < mtraray.Length; i++)
                {
                    listBox1.Items.Add(mtraray[i]);
                    //      listView1.Items.Add(mtraray[i]);
                }
                textBox1.Clear();
                textBox1.Clear();
            //    textBox1.Visible = true;
                comboBox2.Text = "";
                comboBox3.Text = "";
                comboBox3.Visible = false;
                label3.Visible = false;
                mtraray = new string[0];
                if (ds.Rows.Count == 0)
                {
                    MessageBox.Show("No Records to Display");
                    string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                    DataTable dt = new DataTable();
                    OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                    da.Fill(dt);
                    listBox1.Items.Clear();
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        mtrrtc = dt.Rows[i][0].ToString();
                        mtrrtc1 = dt.Rows[i][1].ToString();
                        if (mtrrtc != "" && mtrrtc1 != "")
                        {
                            cmmtr = mtrrtc + " " + mtrrtc1;
                            //  cmmtr = mtrrtc + "  " + mtrrtc1;
                            listBox1.Items.Add(cmmtr);
                            listView1.BackColor = Color.Gray;
                        }
                        //  listView1.Items.Add(cmmtr);
                        //  listBox3.Items.Add(dt.Rows[i][0]);
                        if (listBox1.Items.Count > 0)
                            listBox1.SelectedIndex = 0;

                    }
                   
                }
                textBox1.Clear();
                textBox1.Visible = false;
                label3.Visible = false;
                comboBox3.Visible = false;
                label3.Visible = false;
                comboBox3.Items.Clear();
                con.Close();
            }
            con.Close();
        }

        private void comboBox2_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboBox2.SelectedItem.ToString() == "MeterSrNo")
            {
                label3.Visible = true;
           
                textBox1.Visible = true;
                label3.Text = "Enter Meter SR No";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                button4.Visible = true;
                comboBox3.Visible = false;
            }
            else if (comboBox2.SelectedItem.ToString() == "MeterRTC")


            {
                label3.Visible = true;
                label3.Text = "Select RTC";
                textBox1.Visible = false;
                dateTimePicker1.Visible = true;
                button3.Visible = true;
                button4.Visible = true;
                comboBox3.Visible = false;
            }
            else if (comboBox2.SelectedItem.ToString() == "CMRI_ID")
            {
                label3.Visible = false;
                label3.Visible = false;
                textBox1.Visible = false;
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                button4.Visible = true;
                comboBox3.Visible = false;
            }
            else if (comboBox2.SelectedItem.ToString() == "ConsumerID")
            {
                label3.Visible = true;
                textBox1.Visible = true;
                label3.Text = "ConsumerID";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                button4.Visible = true;
                comboBox3.Visible = false;
            }
            else if (comboBox2.SelectedItem.ToString() == "Location")
            {
                label3.Visible = true;
                textBox1.Visible = true;
                label3.Text = "Location";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                button4.Visible = true;
                comboBox3.Visible = false;
            }
            else if (comboBox2.SelectedItem.ToString() == "Make")
            {
                label3.Visible = true;
                textBox1.Visible = false;
                label3.Text = "Make";
                dateTimePicker1.Visible = false;
                button3.Visible = true;
                button4.Visible = true;
                comboBox3.Visible = true;
                con = new OleDbConnection(ConnectionString);
                con.Open();
                string sql = "SELECT distinct MeterDetail  FROM GeneralTbl ";
                //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
                DataTable ds = new DataTable();
                dscmd.Fill(ds);

                mtraray = new string[0];
                for (int i = 0; i < ds.Rows.Count; i++)
                {
                    // string mr = ds.Rows[i][0].ToString();
                    string r = ds.Rows[i][0].ToString();
                    //  string mrr = mr + " " + r;
                    if (r != "")
                    {
                        Array.Resize(ref mtraray, mtraray.Length + 1);
                        mtraray[mtraray.Length - 1] = r;
                    }

                    // mtraray[mtraray.Length - 1] = mrr;
                }
                Array.Sort(mtraray);
             //   listView1.BackColor = Color.Gray;
                for (int i = 0; i < mtraray.Length; i++)
                {
                    //  listBox1.Items.Add(mtraray[i]);
                    comboBox3.Items.Add(mtraray[i]);
                }
            }
            button4.Visible = true;
        }

        private void listBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
            //string ConnectionString1 = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\\AEWBCS\\base.mdb;Jet OLEDB:Database Password=dcdtripurary";
            //OleDbConnection con = new OleDbConnection(ConnectionString1);
            try
            {
                con.Close();
                string login = "";
                string mtr = "";
                string gg = "";
                string passWd = "";
                DataSet ds = new DataSet();
                comboBox1.Items.Clear();
                if (listBox1.SelectedIndex != -1)
                {
                    string g = listBox1.SelectedItem.ToString();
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
                    string select_table = "SELECT Location FROM consumer_report where [MeterserialNo] ='" + mtr + "'";
                    //  string select_table = "SELECT Location FROM consumer_report where MeterserialNo LIKE'" + serialno + "'";
                    cmd = new OleDbCommand(select_table, con);
                    string ConsumerLocation = (String)cmd.ExecuteScalar();
                    string repeat = (String)cmd.ExecuteScalar();
                    if (ConsumerLocation == null)
                        //  ConsumerLocation = " BHOPAL";
                        ConsumerLocation = "NA";
                    string select_table1 = "SELECT ConsumerID FROM consumer_report where [MeterserialNo] = '" + mtr + "'";
                    // string select_table1 = "SELECT ConsumerID FROM consumer_report where MeterserialNo LIKE'" + serialno + "'";
                    cmd = new OleDbCommand(select_table1, con);
                    string ConsumerId = (String)cmd.ExecuteScalar();
                    if (ConsumerId == null)
                        // ConsumerId = "BHOPAL";
                        ConsumerId = "NA";
                    select_table1 = "SELECT ConsumerName FROM consumer_report where [MeterserialNo]='" + mtr + "'";
                    // string select_table1 = "SELECT ConsumerID FROM consumer_report where MeterserialNo LIKE'" + serialno + "'";
                    cmd = new OleDbCommand(select_table1, con);
                    string Consumername = (String)cmd.ExecuteScalar();
                    if (Consumername == null)
                        // ConsumerId = "BHOPAL";
                        Consumername = "NA";
                    if (repeat == null)
                    {
                        //string IValue1 = "INSERT INTO consumer_report  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
                        //cmd = new OleDbCommand(IValue1, con);
                        //cmd.ExecuteReader();
                        string select_table11 = "SELECT Location FROM UploadTxtfile where [MeterserialNo] ='" + mtr + "'";
                        cmd = new OleDbCommand(select_table11, con);
                        string ConsumerLocation1 = (String)cmd.ExecuteScalar();
                        string repeat1 = (String)cmd.ExecuteScalar();
                        if (repeat1 == null || repeat1 == "NA")
                        {
                            string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + mtr + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
                            cmd = new OleDbCommand(IValue, con);
                            cmd.ExecuteReader();
                            IValue = "INSERT INTO consumer_report  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + mtr + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
                            cmd = new OleDbCommand(IValue, con);
                            cmd.ExecuteReader();
                        }
                        else
                        {
                            string IValue = "UPDATE UploadTxtfile SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "') ,[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo]='" + mtr + "'";
                            // string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
                            cmd = new OleDbCommand(IValue, con);
                            cmd.ExecuteReader();
                            IValue = "UPDATE consumer_report SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "') ,[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo] ='" + mtr + "'";
                            // string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "')";
                            cmd = new OleDbCommand(IValue, con);
                            cmd.ExecuteReader();
                        }
                        //string vl = "INSERT INTO UploadTxtfile ([MeterserialNo]) VALUES('" + serialno + "')";
                        //cmd = new OleDbCommand(vl, con);
                        //cmd.ExecuteReader();
                    }
                    else
                    {

                        //string IValue12 = "delete * from UploadTxtfile    WHERE MeterserialNo LIKE'" + serialno + "'";     
                        //cmd = new OleDbCommand(IValue12, con);
                        //cmd.ExecuteReader();
                        //IValue12 = "delete * from consumer_report    WHERE MeterserialNo LIKE'" + serialno + "'";          
                        //cmd = new OleDbCommand(IValue12, con);
                        //cmd.ExecuteReader();
                        //string select_table11 = "SELECT Location FROM UploadTxtfile where MeterserialNo LIKE'" + serialno + "'";
                        //cmd = new OleDbCommand(select_table11, con);
                        //string ConsumerLocation1 = (String)cmd.ExecuteScalar();
                        //string repeat1 = (String)cmd.ExecuteScalar();
                        //if (repeat1 == null || repeat1 == "NA")
                        //{
                        //    string IValue = "INSERT INTO UploadTxtfile  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
                        //    cmd = new OleDbCommand(IValue, con);
                        //    cmd.ExecuteReader();
                        //   IValue = "INSERT INTO consumer_report  ([MeterserialNo], [ConsumerID],  [Location],[ConsumerName]) VALUES('" + serialno + "', '" + ConsumerId + "', '" + ConsumerLocation + "', '" + Consumername + "')";
                        //    cmd = new OleDbCommand(IValue, con);
                        //    cmd.ExecuteReader();
                        //}
                        //else
                        //{
                        string IValue = "UPDATE UploadTxtfile SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "'),[ConsumerName] =('" + Consumername + "')   WHERE [MeterserialNo] ='" + mtr + "'";

                        cmd = new OleDbCommand(IValue, con);
                        cmd.ExecuteReader();
                        IValue = "UPDATE consumer_report SET [MeterserialNo] =('" + mtr + "'), [ConsumerID] =('" + ConsumerId + "'),[Location] =('" + ConsumerLocation + "'),[ConsumerName] =('" + Consumername + "')  WHERE [MeterserialNo] ='" + mtr + "'";

                        cmd = new OleDbCommand(IValue, con);
                        cmd.ExecuteReader();
                        //   }

                    }
                    bool programch = false;
                    string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";

                    OleDbCommand cmd1 = new OleDbCommand(query, con);
                    string checkindbill1 = (cmd1.ExecuteScalar().ToString());


                    string sql = "SELECT * FROM GeneralTbl WHERE [Index] = " + checkindbill1 + "";
                    OleDbDataAdapter da = new OleDbDataAdapter(sql, con);
                    da.Fill(ds, "GeneralTbl");
                    string sql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");
                    if (ds.Tables["GeneralTbl"].Rows.Count >= 1 && ds.Tables[0].Rows[0][0].ToString() != "")
                    {
                        comboBox1.Items.Add("Name Plate Details");
                    }
                    string minvolt;
                    sql1 = "SELECT MinVolatge FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing1");




                    if (ds.Tables["Billing1"].Rows.Count >= 1 && ds.Tables[1].Rows[0][1].ToString() != "")
                    {
                        // comboBox1.Items.Add("Name Plate Details");
                        comboBox1.Items.Add("Instantaneous Profile");
                        // comboBox1.Items.Add("Programable_Parameter");
                        if (ds.Tables["GeneralTbl"].Rows[0][7].ToString() == "3P-4W")
                        {
                            button5.Visible = true;

                        }

                    }
                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Day_Load_Profile  WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing2");
                        if (ds.Tables["Billing2"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                        {
                            string qry = "Select Min(LS_Index) FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + "";
                            OleDbCommand c1 = new OleDbCommand(qry, con);
                            Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
                            int Rnumd;
                            int Cnumd;
                            string Q1 = "DELETE * FROM Day_Load_Profile_up";
                            cmd = new OleDbCommand(Q1, con);
                            cmd.ExecuteNonQuery();
                            //for (Rnumd = 0; Rnumd < ds.Tables["Billing2"].Rows.Count; Rnumd++)
                            //{
                            //    string IndexValue = "INSERT INTO Day_Load_Profile_up ([LS_Index],[Index]) VALUES(" + billday1 + "," + ds.Tables["Billing2"].Rows[Rnumd][4].ToString() + ")";
                            //    cmd = new OleDbCommand(IndexValue, con);
                            //    cmd.ExecuteScalar();

                            //    for (Cnumd = 0; Cnumd < ds.Tables["Billing2"].Columns.Count; Cnumd++)
                            //    {
                            //        string name = ds.Tables["Billing2"].Columns[Cnumd].ColumnName.ToString();
                            //        if (name == "Real Time Clock (Date and Time)")
                            //        {

                            //            string yy = ds.Tables["Billing2"].Rows[Rnumd][Cnumd].ToString();
                            //            DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                            //            string ggy = "01/01/2000 00:00:00";
                            //            DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                            //            var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;
                            //            IndexValue = "UPDATE  Day_Load_Profile_up SET [Timesec]=('" + diffInSeconds + "') WHERE [Index]=(" + ds.Tables["Billing2"].Rows[Rnumd][4].ToString() + ") and [LS_Index] = (" + billday1 + ")";
                            //            cmd = new OleDbCommand(IndexValue, con);
                            //            cmd.ExecuteScalar();
                            //        }
                            //        string dd = ds.Tables["Billing2"].Rows[Rnumd][Cnumd].ToString();
                            //        if (dd == "")
                            //        {
                            //            dd = "0";
                            //        }
                            //        if (name != "LS_Index" && name != "Index")
                            //        {
                            //            IndexValue = "UPDATE  Day_Load_Profile_up SET [" + name + "]=('" + dd + "') WHERE [Index]=(" + ds.Tables["Billing2"].Rows[Rnumd][4].ToString() + ") and [LS_Index] = (" + billday1 + ")";
                            //            cmd = new OleDbCommand(IndexValue, con);
                            //            cmd.ExecuteScalar();
                            //        }
                            //        // }
                            //    }

                            //    billday1++;
                            //}
                            //for (Rnumd = 0; Rnumd < ds.Tables["Billing2"].Rows.Count; Rnumd++)
                            //{

                            //    string yy = ds.Tables["Billing2"].Rows[Rnumd][3].ToString();
                            //    DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                            //    string ggy = "01/01/2000 00:00:00";
                            //    DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                            //    var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


                            //    string IndexValue = "INSERT INTO Day_Load_Profile_up ([Cumulative Energy kWh],[Cumulative Energy kVAh],[Real Time Clock (Date and Time)],[Timesec],[Index],[LS_Index]) VALUES(" + ds.Tables["Billing2"].Rows[Rnumd][0].ToString() + ",'" + ds.Tables["Billing2"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing2"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing2"].Rows[Rnumd][8].ToString() + "'," + billday1 + ")";
                            //    cmd = new OleDbCommand(IndexValue, con);
                            //    cmd.ExecuteScalar();

                            //    billday1++;
                            //}
                            //string sq12 = "SELECT * FROM Day_Load_Profile_up WHERE [Index] = " + checkindbill1 + "    order by  Timesec DESC";
                            //da = new OleDbDataAdapter(sq12, con);
                            //da.Fill(ds, "Billing121");
                            //string sql11 = "SELECT * FROM Day_Load_Profile_up WHERE [Index] = " + checkindbill1 + "   order by Timesec asc";
                            //da = new OleDbDataAdapter(sql11, con);
                            //DataTable dty = new DataTable();
                            //da.Fill(dty);
                            //string Q11 = "DELETE * FROM Day_Load_Profile_up";
                            //cmd = new OleDbCommand(Q11, con);
                            //cmd.ExecuteNonQuery();
                            //string qry1 = "Select Min(LS_Index) FROM Day_Load_Profile WHERE [Index] = " + checkindbill1 + "";
                            //OleDbCommand c11 = new OleDbCommand(qry1, con);
                            //Int32 billday11 = Int32.Parse((c11.ExecuteScalar().ToString()));
                            //for (Rnumd = 0; Rnumd < ds.Tables["Billing121"].Rows.Count; Rnumd++)
                            //{
                            //    string IndexValue = "INSERT INTO Day_Load_Profile_up ([LS_Index],[Index]) VALUES(" + billday11 + "," + ds.Tables["Billing121"].Rows[Rnumd][5].ToString() + ")";
                            //    cmd = new OleDbCommand(IndexValue, con);
                            //    cmd.ExecuteScalar();

                            //    for (Cnumd = 0; Cnumd < ds.Tables["Billing121"].Columns.Count; Cnumd++)
                            //    {
                            //        string name = ds.Tables["Billing121"].Columns[Cnumd].ColumnName.ToString();
                            //        if (name != "Timesec" && name != "Index" && name != "LS_Index")
                            //        {
                            //            IndexValue = "UPDATE  Day_Load_Profile_up SET [" + name + "]=('" + ds.Tables["Billing121"].Rows[Rnumd][Cnumd].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing121"].Rows[Rnumd][5].ToString() + ") and [LS_Index] = (" + billday11 + ")";
                            //            cmd = new OleDbCommand(IndexValue, con);
                            //            cmd.ExecuteScalar();
                            //        }
                            //    }

                            //    billday11++;
                            //}


                            // comboBox1.Items.Add("Name Plate Details");
                            comboBox1.Items.Add("Daily Load Profile");
                            string ssql1 = "SELECT * FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                            da = new OleDbDataAdapter(ssql1, con);
                            da.Fill(ds, "instpro");
                            string earth = ds.Tables["instpro"].Rows[0][68].ToString();
                            string Reverse = ds.Tables["instpro"].Rows[0][69].ToString();
                            string Neutral_Loss = ds.Tables["instpro"].Rows[0][70].ToString();
                            if (earth != "" && Reverse != "" && Neutral_Loss != "")
                            {
                                comboBox1.Items.Add("Daily Load Profile(Consumption)");
                            }
                        }
                    }
                    catch (Exception o)
                    {

                    }


                    try
                    {
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");

                    if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                    {
                        string qry = "Select Min(Temper_index) FROM Voltage_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                        OleDbCommand c1 = new OleDbCommand(qry, con);
                        Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
                        int Rnumd;
                        int Cnumd;
                        string Q1 = "DELETE * FROM Voltage_Temper_statusSort_Timespan";
                        cmd = new OleDbCommand(Q1, con);
                        cmd.ExecuteNonQuery();
                        for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
                        {

                            string yy = ds.Tables["Billing5"].Rows[Rnumd][3].ToString();
                            DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                            string ggy = "01/01/2000 00:00:00";
                            DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                            var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


                            string IndexValue = "INSERT INTO Voltage_Temper_statusSort_Timespan ([Event Type],[Event_Status],[Event_Code],[Real Time Clock (Date and Time)],[Timesec],[Voltage],[Active ccurrent],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[Neutral Current],[Phase Current],[Cumulative Energy kVAh],[Cumulative Energy kWh],[Power Factor],[TRANSACTION TAMP EVENT],[OTHER TAMPER EVENT],[Temper_index],[Index]) VALUES('" + ds.Tables["Billing5"].Rows[Rnumd][0].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing5"].Rows[Rnumd][4].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][5].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][6].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][10].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][11].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][12].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][13].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][14].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][15].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][16].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][17].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][18].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][19].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][20].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][21].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][22].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][23].ToString() + "')";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();

                            billday1++;
                        }
                    }
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Voltage_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");

                    if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
                    {
                        string dbQuery = "DELETE * FROM Up_Voltage_Temper_statusSort";
                        cmd = new OleDbCommand(dbQuery, con);
                        cmd.ExecuteNonQuery();
                        DataSet ds1 = new DataSet();
                        DataTable dtt1 = new DataTable();

                        string[] y = new string[22] { "Earth", "Phase-R CT reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT open", "Phase-Y CT open", "Phase-B CT open", "Current Unbalance", "CT byPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
                        int yy = 0;
                        int sr = 1;
                        while (yy < 22)
                        {
                            dtt1 = new DataTable();
                            string IndexValue = "Select Max(Temper_index) from Up_Voltage_Temper_statusSort";
                            //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }
                            string sql11 = "SELECT * FROM Voltage_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                            //   string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by RTC asc";

                            da = new OleDbDataAdapter(sql11, con);
                            da.Fill(dtt1);
                            string occrtc = "";
                            string resrtc = "";
                            string du = "";
                            string day = "";
                            string hourr = "";
                            string minytt = "";
                            string secc = "";
                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                            {
                                IndexValue = "INSERT INTO Up_Voltage_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][24].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                if (dtt1.Rows[ii][1].ToString() == "Occurrence")
                                {
                                    occrtc = dtt1.Rows[ii][3].ToString();
                                    if (resrtc != "")
                                    {
                                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                        string fy1 = occrtc.Substring(6, 4);
                                        string fy2 = resrtc.Substring(6, 4);
                                        Int32 y1 = Convert.ToInt32(fy1);
                                        Int32 y2 = Convert.ToInt32(fy2);
                                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                        TimeSpan myDateResult;

                                        myDateResult = myDate2 - myDate1;
                                        day = myDateResult.Days.ToString();
                                        hourr = myDateResult.Hours.ToString();
                                        minytt = myDateResult.Minutes.ToString();
                                        secc = myDateResult.Seconds.ToString();
                                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                        day = "";
                                        hourr = "";
                                        minytt = "";
                                        secc = "";
                                        occrtc = "";
                                        resrtc = "";

                                    }
                                    //  IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //  //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //  cmd = new OleDbCommand(IndexValue, con);
                                    // cmd.ExecuteScalar();
                                    IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    du = "";
                                    sr++;

                                }
                                else if (dtt1.Rows[ii][1].ToString() == "Restoration")
                                {
                                    resrtc = dtt1.Rows[ii][3].ToString();
                                    if (occrtc != "")
                                    {
                                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                        string fy1 = occrtc.Substring(6, 4);
                                        string fy2 = resrtc.Substring(6, 4);
                                        Int32 y1 = Convert.ToInt32(fy1);
                                        Int32 y2 = Convert.ToInt32(fy2);
                                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                        TimeSpan myDateResult;

                                        myDateResult = myDate2 - myDate1;
                                        day = myDateResult.Days.ToString();
                                        hourr = myDateResult.Hours.ToString();
                                        minytt = myDateResult.Minutes.ToString();
                                        secc = myDateResult.Seconds.ToString();
                                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                        day = "";
                                        hourr = "";
                                        minytt = "";
                                        secc = "";
                                        occrtc = "";
                                        resrtc = "";
                                    }
                                    IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    //IndexValue = "UPDATE  Up_Voltage_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //cmd = new OleDbCommand(IndexValue, con);
                                    //cmd.ExecuteScalar();
                                    du = "";
                                    //  sr++;
                                }
                                //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                //cmd = new OleDbCommand(IndexValue, con);
                                //cmd.ExecuteScalar();
                                BillIndex++;
                            }
                            yy++;
                        }

                       // tNode = treeView2.Nodes[0].Nodes.Add("Voltage Tamper Profile");
                        comboBox1.Items.Add("Voltage Tamper Profile");
                    }
                }
                catch
                {
                }



                    try
                    {
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");

                    if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                    {
                        string qry = "Select Min(Temper_index) FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                        OleDbCommand c1 = new OleDbCommand(qry, con);
                        Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
                        int Rnumd;
                        int Cnumd;
                        string Q1 = "DELETE * FROM Current_Temper_statusSort_Timespan";
                        cmd = new OleDbCommand(Q1, con);
                        cmd.ExecuteNonQuery();
                        for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
                        {

                            string yy = ds.Tables["Billing5"].Rows[Rnumd][3].ToString();
                            DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                            string ggy = "01/01/2000 00:00:00";
                            DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                            var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


                            string IndexValue = "INSERT INTO Current_Temper_statusSort_Timespan ([Event Type],[Event_Status],[Event_Code],[Real Time Clock (Date and Time)],[Timesec],[Voltage],[Active ccurrent],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[Neutral Current],[Phase Current],[Cumulative Energy kVAh],[Cumulative Energy kWh],[Power Factor],[TRANSACTION TAMP EVENT],[OTHER TAMPER EVENT],[Temper_index],[Index]) VALUES('" + ds.Tables["Billing5"].Rows[Rnumd][0].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing5"].Rows[Rnumd][4].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][5].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][6].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][10].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][11].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][12].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][13].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][14].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][15].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][16].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][17].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][18].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][19].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][20].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][21].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][22].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][23].ToString() + "')";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();

                            billday1++;
                        }
                    }
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Current_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");
                    if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
                    {
                        string dbQuery = "DELETE * FROM Up_Current_Temper_statusSort";
                        cmd = new OleDbCommand(dbQuery, con);
                        cmd.ExecuteNonQuery();
                        DataSet ds1 = new DataSet();
                        DataTable dtt1 = new DataTable();
                        ///

                        //
                        string[] y = new string[22] { "Earth", "Phase-R CT reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT open", "Phase-Y CT open", "Phase-B CT open", "Current Unbalance", "CT byPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
                        int yy = 0;
                        int sr = 1;
                        while (yy < 22)
                        {
                            dtt1 = new DataTable();
                            string IndexValue = "Select Max(Temper_index) from Up_Current_Temper_statusSort";
                            //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }
                            //  string sql11 = "SELECT * FROM Current_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " order by [Real Time Clock (Date and Time)]";
                            string sql11 = "SELECT * FROM Current_Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                            //   string sql11 = "SELECT * FROM Current_Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Real Time Clock (Date and Time)]";  
                            da = new OleDbDataAdapter(sql11, con);
                            da.Fill(dtt1);
                            string occrtc = "";
                            string resrtc = "";
                            string du = "";
                            string day = "";
                            string hourr = "";
                            string minytt = "";
                            string secc = "";
                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                            {
                                IndexValue = "INSERT INTO Up_Current_Temper_statusSort ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][24].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                if (dtt1.Rows[ii][1].ToString() == "Occurrence")
                                {
                                    occrtc = dtt1.Rows[ii][3].ToString();
                                    if (resrtc != "")
                                    {
                                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                        string fy1 = occrtc.Substring(6, 4);
                                        string fy2 = resrtc.Substring(6, 4);
                                        Int32 y1 = Convert.ToInt32(fy1);
                                        Int32 y2 = Convert.ToInt32(fy2);
                                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                        TimeSpan myDateResult;

                                        myDateResult = myDate2 - myDate1;
                                        day = myDateResult.Days.ToString();
                                        hourr = myDateResult.Hours.ToString();
                                        minytt = myDateResult.Minutes.ToString();
                                        secc = myDateResult.Seconds.ToString();
                                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                        day = "";
                                        hourr = "";
                                        minytt = "";
                                        secc = "";
                                        occrtc = "";
                                        resrtc = "";

                                    }

                                    //  IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //  //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //  cmd = new OleDbCommand(IndexValue, con);
                                    // cmd.ExecuteScalar();
                                    IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    du = "";
                                    sr++;
                                }
                                else if (dtt1.Rows[ii][1].ToString() == "Restoration")
                                {
                                    resrtc = dtt1.Rows[ii][3].ToString();
                                    if (occrtc != "")
                                    {
                                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                        string fy1 = occrtc.Substring(6, 4);
                                        string fy2 = resrtc.Substring(6, 4);
                                        Int32 y1 = Convert.ToInt32(fy1);
                                        Int32 y2 = Convert.ToInt32(fy2);
                                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                        TimeSpan myDateResult;

                                        myDateResult = myDate2 - myDate1;
                                        day = myDateResult.Days.ToString();
                                        hourr = myDateResult.Hours.ToString();
                                        minytt = myDateResult.Minutes.ToString();
                                        secc = myDateResult.Seconds.ToString();
                                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                        day = "";
                                        hourr = "";
                                        minytt = "";
                                        secc = "";
                                        occrtc = "";
                                        resrtc = "";
                                    }

                                    IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    //IndexValue = "UPDATE  Up_Current_Temper_statusSort SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //cmd = new OleDbCommand(IndexValue, con);
                                    //cmd.ExecuteScalar();
                                    du = "";
                                    // sr++;
                                }
                                //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                //cmd = new OleDbCommand(IndexValue, con);
                                //cmd.ExecuteScalar();
                                BillIndex++;
                            }
                            yy++;
                        }

                      //  tNode = treeView2.Nodes[0].Nodes.Add("Current Tamper Profile");
                        comboBox1.Items.Add("Current Tamper Profile");

                    }
                }
                catch
            {
                }


                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM NonRollOver_tamp WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing5");
                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables["Billing5"].Rows[0][4].ToString() != "")
                        {
                         // tNode = treeView2.Nodes[0].Nodes.Add("NONROLLOVER TAMPER Profile");
                            comboBox1.Items.Add("NONROLLOVER TAMPER Profile");
                        }
                    }
                    catch
                    {
                    }


                    try
                    {
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");

                    if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                    {
                        string qry = "Select Min(Temper_index) FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                        OleDbCommand c1 = new OleDbCommand(qry, con);
                        Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
                        int Rnumd;
                        int Cnumd;
                        string Q1 = "DELETE * FROM Temper_statusSort_Timespan";
                        cmd = new OleDbCommand(Q1, con);
                        cmd.ExecuteNonQuery();
                        for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
                        {

                            string yy = ds.Tables["Billing5"].Rows[Rnumd][3].ToString();
                            DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                            string ggy = "01/01/2000 00:00:00";
                            DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                            var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


                            string IndexValue = "INSERT INTO Temper_statusSort_Timespan ([Event Type],[Event_Status],[Event_Code],[Real Time Clock (Date and Time)],[Timesec],[Voltage],[Active ccurrent],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[Neutral Current],[Phase Current],[Cumulative Energy kVAh],[Cumulative Energy kWh],[Power Factor],[TRANSACTION TAMP EVENT],[OTHER TAMPER EVENT],[Temper_index],[Index]) VALUES('" + ds.Tables["Billing5"].Rows[Rnumd][0].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing5"].Rows[Rnumd][4].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][5].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][6].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][10].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][11].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][12].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][13].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][14].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][15].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][16].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][17].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][18].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][19].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][20].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][21].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][22].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][23].ToString() + "')";
                            cmd = new OleDbCommand(IndexValue, con);
                            cmd.ExecuteScalar();

                            billday1++;
                        }
                    }
                    ds = new DataSet();
                    sql1 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + "";
                    da = new OleDbDataAdapter(sql1, con);
                    da.Fill(ds, "Billing5");

                    if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
                    {
                        string dbQuery = "DELETE * FROM Voltage_tamp";
                        cmd = new OleDbCommand(dbQuery, con);
                        cmd.ExecuteNonQuery();
                        DataSet ds1 = new DataSet();
                        DataTable dtt1 = new DataTable();

                        string[] y = new string[22] { "Earth", "Phase-R CT reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT open", "Phase-Y CT open", "Phase-B CT open", "Current Unbalance", "CT byPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
                        int yy = 0;
                        int sr = 1;
                        while (yy < 22)
                        {
                            dtt1 = new DataTable();
                            string IndexValue = "Select Max(Temper_index) from Voltage_tamp";
                            //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }
                            //  string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Real Time Clock (Date and Time)]";
                            string sql11 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                            // string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " order by [Real Time Clock (Date and Time)]";
                            da = new OleDbDataAdapter(sql11, con);
                            da.Fill(dtt1);
                            string occrtc = "";
                            string resrtc = "";
                            string du = "";
                            string day = "";
                            string hourr = "";
                            string minytt = "";
                            string secc = "";
                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                            {
                                IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][24].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                if (dtt1.Rows[ii][1].ToString() == "Occurrence")
                                {
                                    occrtc = dtt1.Rows[ii][3].ToString();
                                    if (resrtc != "")
                                    {
                                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                        string fy1 = occrtc.Substring(6, 4);
                                        string fy2 = resrtc.Substring(6, 4);
                                        Int32 y1 = Convert.ToInt32(fy1);
                                        Int32 y2 = Convert.ToInt32(fy2);
                                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                        TimeSpan myDateResult;

                                        myDateResult = myDate2 - myDate1;
                                        day = myDateResult.Days.ToString();
                                        hourr = myDateResult.Hours.ToString();
                                        minytt = myDateResult.Minutes.ToString();
                                        secc = myDateResult.Seconds.ToString();
                                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                        day = "";
                                        hourr = "";
                                        minytt = "";
                                        secc = "";
                                        occrtc = "";
                                        resrtc = "";

                                    }

                                    // IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    // //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //  cmd = new OleDbCommand(IndexValue, con);
                                    //  cmd.ExecuteScalar();
                                    IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "'),[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    du = "";
                                    sr++;
                                }
                                else if (dtt1.Rows[ii][1].ToString() == "Restoration")
                                {
                                    resrtc = dtt1.Rows[ii][3].ToString();
                                    if (occrtc != "")
                                    {
                                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                        string fy1 = occrtc.Substring(6, 4);
                                        string fy2 = resrtc.Substring(6, 4);
                                        Int32 y1 = Convert.ToInt32(fy1);
                                        Int32 y2 = Convert.ToInt32(fy2);
                                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                        TimeSpan myDateResult;

                                        myDateResult = myDate2 - myDate1;
                                        day = myDateResult.Days.ToString();
                                        hourr = myDateResult.Hours.ToString();
                                        minytt = myDateResult.Minutes.ToString();
                                        secc = myDateResult.Seconds.ToString();
                                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                        day = "";
                                        hourr = "";
                                        minytt = "";
                                        secc = "";
                                        occrtc = "";
                                        resrtc = "";
                                    }
                                    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();
                                    //IndexValue = "UPDATE  Voltage_tamp SET [Sr]=('" + sr + "')[Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    ////    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                    //cmd = new OleDbCommand(IndexValue, con);
                                    //cmd.ExecuteScalar();
                                    du = "";
                                    //    sr++;
                                }
                                //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                //cmd = new OleDbCommand(IndexValue, con);
                                //cmd.ExecuteScalar();
                                BillIndex++;
                            }
                            yy++;
                        }

                       // tNode = treeView2.Nodes[0].Nodes.Add("Other Tamper Profile");
                        comboBox1.Items.Add("Other Tamper Profile");
                    }
                }
                    catch
                    {
                    }







                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM LoadSuervay WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing3");
                        if (ds.Tables["Billing3"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                        {
                            comboBox1.Items.Add("Block Load Profile");
                        }
                    }
                    catch (Exception o)
                    {
                    }
                    ///
                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing5");
                        ////
                        if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                        {
                            string qry = "Select Min(Temp_Index) FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                            OleDbCommand c1 = new OleDbCommand(qry, con);
                            Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
                            int Rnumd;
                            int Cnumd;
                            string Q1 = "DELETE * FROM Power_Tmp_Log_Timespan";
                            cmd = new OleDbCommand(Q1, con);
                            cmd.ExecuteNonQuery();
                            //for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
                            //{
                            //    string IndexValue = "INSERT INTO Power_Tmp_Log_Timespan ([Temp_Index],[Index]) VALUES(" + billday1 + "," + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ")";
                            //    cmd = new OleDbCommand(IndexValue, con);
                            //    cmd.ExecuteScalar();
                            //    // DataRow dr = dt.NewRow();
                            //    for (Cnumd = 0; Cnumd < ds.Tables["Billing5"].Columns.Count; Cnumd++)
                            //    {
                            //        string name = ds.Tables["Billing5"].Columns[Cnumd].ColumnName.ToString();
                            //        if (name == "Real Time Clock (Date and Time)")
                            //        {

                            //            string yy = ds.Tables["Billing5"].Rows[Rnumd][Cnumd].ToString();
                            //            DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                            //            string ggy = "01/01/2000 00:00:00";
                            //            DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                            //            var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;
                            //            IndexValue = "UPDATE  Power_Tmp_Log_Timespan SET [Timesec]=('" + diffInSeconds + "') WHERE [Index]=(" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ") and [Temp_Index] = (" + billday1 + ")";
                            //            cmd = new OleDbCommand(IndexValue, con);
                            //            cmd.ExecuteScalar();
                            //        }
                            //        string dd = ds.Tables["Billing5"].Rows[Rnumd][Cnumd].ToString();
                            //        if (dd == "")
                            //        {
                            //            dd = "0";
                            //        }
                            //        if (name != "LS_Index" && name != "Index")
                            //        {
                            //            IndexValue = "UPDATE  Power_Tmp_Log_Timespan SET [" + name + "]=('" + dd + "') WHERE [Index]=(" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ") and [Temp_Index] = (" + billday1 + ")";
                            //            cmd = new OleDbCommand(IndexValue, con);
                            //            cmd.ExecuteScalar();
                            //        }
                            //        // }
                            //    }

                            //    billday1++;
                            //}
                            for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
                            {

                                string yy = ds.Tables["Billing5"].Rows[Rnumd][2].ToString();
                                DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                                string ggy = "01/01/2000 00:00:00";
                                DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                                var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


                                string IndexValue = "INSERT INTO Power_Tmp_Log_Timespan ([Temp_Index],[Index],[Real Time Clock (Date and Time)],[Event Type],[Event_Status],[Event_Code],[Timesec]) VALUES(" + billday1 + "," + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + ",'" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + diffInSeconds + "')";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();

                                billday1++;
                            }


                        }
                        ///
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Power_Tmp_Log_Timespan WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing4");
                        if (ds.Tables["Billing4"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                        {
                            //   LoadSurvey objRpt = new LoadSurvey();
                            string dbQuery = "DELETE * FROM Up_Power_Tmp_Log";
                            cmd = new OleDbCommand(dbQuery, con);
                            cmd.ExecuteNonQuery();
                            DataSet ds1 = new DataSet();
                            DataTable dtt1 = new DataTable();
                            //  while (yy < 22)
                            //  {
                            dtt1 = new DataTable();
                            string IndexValue = "Select Max(Temp_index) from Up_Power_Tmp_Log";
                            //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                            DataTable tempdtt1 = new DataTable();
                            tempdaa1.Fill(tempdtt1);
                            int BillIndex;
                            if (tempdtt1.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                                BillIndex = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex = 1;
                            }
                            // string sql11 = "SELECT * FROM Power_Tmp_Log WHERE [Index] = " + checkindbill1 + "";
                            string sql11 = "SELECT * FROM Power_Tmp_Log_Timespan WHERE [Index] = " + checkindbill1 + "   order by Timesec asc";

                            da = new OleDbDataAdapter(sql11, con);
                            da.Fill(dtt1);
                            string occrtc = "";
                            string resrtc = "";
                            string du = "";
                            string day = "";
                            string hourr = "";
                            string minytt = "";
                            string secc = "";
                            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                            {
                                IndexValue = "INSERT INTO Up_Power_Tmp_Log ([Temp_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][1].ToString() + ")";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                if (dtt1.Rows[ii][8].ToString() == "Occurrence")
                                {
                                    occrtc = dtt1.Rows[ii][2].ToString();
                                    if (resrtc != "")
                                    {
                                        //occrtc = dtt1.Rows[ii][2].ToString();
                                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                        string fy1 = occrtc.Substring(6, 4);
                                        string fy2 = resrtc.Substring(6, 4);
                                        Int32 y1 = Convert.ToInt32(fy1);
                                        Int32 y2 = Convert.ToInt32(fy2);
                                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                        TimeSpan myDateResult;

                                        myDateResult = myDate2 - myDate1;
                                        day = myDateResult.Days.ToString();
                                        hourr = myDateResult.Hours.ToString();
                                        minytt = myDateResult.Minutes.ToString();
                                        secc = myDateResult.Seconds.ToString();
                                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                        IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]='" + du + "',[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                        day = "";
                                        hourr = "";
                                        minytt = "";
                                        secc = "";
                                        occrtc = "";
                                        resrtc = "";
                                    }
                                    else
                                    {
                                        IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]='" + du + "',[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();
                                    }
                                    //day = "";
                                    //hourr = "";
                                    //minytt = "";
                                    //secc = "";
                                    //occrtc = "";
                                    //resrtc = "";
                                    du = "";
                                }
                                else if (dtt1.Rows[ii][8].ToString() == "Restoration")
                                {
                                    if (ii == 0 && dtt1.Rows[0][8].ToString() == "Restoration")
                                    {
                                        du = "";
                                        IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();

                                        du = "";
                                    }
                                    else
                                    {
                                        resrtc = dtt1.Rows[ii][2].ToString();
                                        if (occrtc != "")
                                        {
                                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                                            string fy1 = occrtc.Substring(6, 4);
                                            string fy2 = resrtc.Substring(6, 4);
                                            Int32 y1 = Convert.ToInt32(fy1);
                                            Int32 y2 = Convert.ToInt32(fy2);
                                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                                            TimeSpan myDateResult;

                                            myDateResult = myDate2 - myDate1;
                                            day = myDateResult.Days.ToString();
                                            hourr = myDateResult.Hours.ToString();
                                            minytt = myDateResult.Minutes.ToString();
                                            secc = myDateResult.Seconds.ToString();
                                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                                            IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                            day = "";
                                            hourr = "";
                                            minytt = "";
                                            secc = "";
                                            occrtc = "";
                                            resrtc = "";
                                        }
                                        else
                                        {
                                            IndexValue = "UPDATE  Up_Power_Tmp_Log SET [Event Type]=('" + dtt1.Rows[ii][7].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][8].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][2].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][1].ToString() + ") and [Temp_index] = (" + BillIndex + ")";
                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                    }
                                    //day = "";
                                    //hourr = "";
                                    //minytt = "";
                                    //secc = "";
                                    //occrtc = "";
                                    //resrtc = "";
                                    du = "";
                                }
                                //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                                //cmd = new OleDbCommand(IndexValue, con);
                                //cmd.ExecuteScalar();
                                BillIndex++;
                            }
                            // yy++;
                            //  }
                            comboBox1.Items.Add("Power Failure");

                        }
                    }
                    catch (Exception o)
                    {
                    }
                    //try
                    //{
                    //    ds = new DataSet();
                    //    sql1 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    //    da = new OleDbDataAdapter(sql1, con);
                    //    da.Fill(ds, "Billing5");
                    //    ////
                    //    if (ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                    //    {
                    //        string qry = "Select Min(Temper_index) FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + "";
                    //        OleDbCommand c1 = new OleDbCommand(qry, con);
                    //        Int32 billday1 = Int32.Parse((c1.ExecuteScalar().ToString()));
                    //        int Rnumd;
                    //        int Cnumd;
                    //        string Q1 = "DELETE * FROM Temper_statusSort_Timespan";
                    //        cmd = new OleDbCommand(Q1, con);
                    //        cmd.ExecuteNonQuery();
                    //        for (Rnumd = 0; Rnumd < ds.Tables["Billing5"].Rows.Count; Rnumd++)
                    //        {

                    //            string yy = ds.Tables["Billing5"].Rows[Rnumd][3].ToString();
                    //            DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                    //            string ggy = "01/01/2000 00:00:00";
                    //            DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                    //            var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;


                    //            string IndexValue = "INSERT INTO Temper_statusSort_Timespan ([Event Type],[Event_Status],[Event_Code],[Real Time Clock (Date and Time)],[Timesec],[Voltage],[Active ccurrent],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[Neutral Current],[Phase Current],[Cumulative Energy kVAh],[Cumulative Energy kWh],[Power Factor],[TRANSACTION TAMP EVENT],[OTHER TAMPER EVENT],[Temper_index],[Index]) VALUES('" + ds.Tables["Billing5"].Rows[Rnumd][0].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][1].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][2].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][3].ToString() + "','" + diffInSeconds + "','" + ds.Tables["Billing5"].Rows[Rnumd][4].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][5].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][6].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][7].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][8].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][9].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][10].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][11].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][12].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][13].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][14].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][15].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][16].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][17].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][18].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][19].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][20].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][21].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][22].ToString() + "','" + ds.Tables["Billing5"].Rows[Rnumd][23].ToString() + "')";
                    //            cmd = new OleDbCommand(IndexValue, con);
                    //            cmd.ExecuteScalar();

                    //            billday1++;
                    //        }
                    //    }
                    //    ds = new DataSet();
                    //    sql1 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + "";
                    //    da = new OleDbDataAdapter(sql1, con);
                    //    da.Fill(ds, "Billing5");
                    //    ////
                    //    if ((ds.Tables["Billing5"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != ""))
                    //    {
                    //        string dbQuery = "DELETE * FROM Voltage_tamp";
                    //        cmd = new OleDbCommand(dbQuery, con);
                    //        cmd.ExecuteNonQuery();
                    //        DataSet ds1 = new DataSet();
                    //        DataTable dtt1 = new DataTable();
                    //        ///

                    //        //
                    //        string[] y = new string[22] { "Earth", "Phase-R CT reverse", "Phase-Y CT reverse", "Phase-B CT reverse", "Phase-R CT open", "Phase-Y CT open", "Phase-B CT open", "Current Unbalance", "CT byPass", "Over Current", "R-Phase-VT Link missing", "Y-Phase-VT Link missing", "B-Phase-VT Link missing", "Over Voltage", "Low Voltage", "Voltage unbalance", "Neutral disturbance", "Neutral missing", "Magnet", "Very Low PF", "Load disconnected", "Meter Cover Open" };
                    //        int yy = 0;
                    //        while (yy < 22)
                    //        {
                    //            dtt1 = new DataTable();
                    //            string IndexValue = "Select Max(Temper_index) from Voltage_tamp";
                    //            //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                    //            OleDbDataAdapter tempdaa1 = new OleDbDataAdapter(IndexValue, con);
                    //            DataTable tempdtt1 = new DataTable();
                    //            tempdaa1.Fill(tempdtt1);
                    //            int BillIndex;
                    //            if (tempdtt1.Rows[0][0].ToString() != "")
                    //            {
                    //                int[] localIndexArray = new int[tempdtt1.Rows.Count];
                    //                for (int b = 0; b < tempdtt1.Rows.Count; b++)
                    //                    localIndexArray[b] = Convert.ToInt32(tempdtt1.Rows[b][0]);

                    //                BillIndex = 1;
                    //                if (localIndexArray.Length > 0)
                    //                {
                    //                    Array.Sort(localIndexArray);
                    //                    BillIndex = localIndexArray[localIndexArray.Length - 1] + 1;
                    //                }
                    //            }
                    //            else
                    //            {
                    //                BillIndex = 1;
                    //            }
                    //            string sql11 = "SELECT * FROM Temper_statusSort_Timespan WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by [Timesec] asc";
                    //            //   string sql11 = "SELECT * FROM Temper_statusSort WHERE [Index] = " + checkindbill1 + " AND [Event Type] ='" + y[yy] + "'  order by RTC asc";

                    //            da = new OleDbDataAdapter(sql11, con);
                    //            da.Fill(dtt1);
                    //            string occrtc = "";
                    //            string resrtc = "";
                    //            string du = "";
                    //            string day = "";
                    //            string hourr = "";
                    //            string minytt = "";
                    //            string secc = "";
                    //            for (int ii = 0; ii < dtt1.Rows.Count; ii++)
                    //            {
                    //                IndexValue = "INSERT INTO Voltage_tamp ([Temper_index],[Index]) VALUES(" + BillIndex + "," + dtt1.Rows[ii][24].ToString() + ")";
                    //                cmd = new OleDbCommand(IndexValue, con);
                    //                cmd.ExecuteScalar();
                    //                if (dtt1.Rows[ii][1].ToString() == "Occurrence")
                    //                {
                    //                    occrtc = dtt1.Rows[ii][3].ToString();
                    //                    if (resrtc != "")
                    //                    {
                    //                        Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                    //                        Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                    //                        Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                    //                        Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                    //                        Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                    //                        Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                    //                        Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                    //                        Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                    //                        Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                    //                        Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                    //                        string fy1 = occrtc.Substring(6, 4);
                    //                        string fy2 = resrtc.Substring(6, 4);
                    //                        Int32 y1 = Convert.ToInt32(fy1);
                    //                        Int32 y2 = Convert.ToInt32(fy2);
                    //                        DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                    //                        DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                    //                        TimeSpan myDateResult;

                    //                        myDateResult = myDate2 - myDate1;
                    //                        day = myDateResult.Days.ToString();
                    //                        hourr = myDateResult.Hours.ToString();
                    //                        minytt = myDateResult.Minutes.ToString();
                    //                        secc = myDateResult.Seconds.ToString();
                    //                        du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                    //                        day = "";
                    //                        hourr = "";
                    //                        minytt = "";
                    //                        secc = "";
                    //                        occrtc = "";
                    //                        resrtc = "";

                    //                    }
                    //                    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                    //                    //    IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                    //                    cmd = new OleDbCommand(IndexValue, con);
                    //                    cmd.ExecuteScalar();
                    //                    du = "";
                    //                }
                    //                else if (dtt1.Rows[ii][1].ToString() == "Restoration")
                    //                {
                    //                    if (ii == 0 && dtt1.Rows[0][1].ToString() == "Restoration")
                    //                    {
                    //                        du = "";
                    //                        IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                    //                        cmd = new OleDbCommand(IndexValue, con);
                    //                        cmd.ExecuteScalar();

                    //                        du = "";
                    //                    }
                    //                    else
                    //                    {
                    //                        resrtc = dtt1.Rows[ii][3].ToString();
                    //                        if (occrtc != "")
                    //                        {
                    //                            Int32 d1 = Convert.ToInt32(occrtc.Substring(0, 2));
                    //                            Int32 d2 = Convert.ToInt32(resrtc.Substring(0, 2));
                    //                            Int32 m1 = Convert.ToInt32(occrtc.Substring(3, 2));
                    //                            Int32 m2 = Convert.ToInt32(resrtc.Substring(3, 2));
                    //                            Int32 h1 = Convert.ToInt32(occrtc.Substring(11, 2));
                    //                            Int32 h2 = Convert.ToInt32(resrtc.Substring(11, 2));
                    //                            Int32 mm1 = Convert.ToInt32(occrtc.Substring(14, 2));
                    //                            Int32 mm2 = Convert.ToInt32(resrtc.Substring(14, 2));
                    //                            Int32 ss1 = Convert.ToInt32(occrtc.Substring(17, 2));
                    //                            Int32 ss2 = Convert.ToInt32(resrtc.Substring(17, 2));

                    //                            string fy1 = occrtc.Substring(6, 4);
                    //                            string fy2 = resrtc.Substring(6, 4);
                    //                            Int32 y1 = Convert.ToInt32(fy1);
                    //                            Int32 y2 = Convert.ToInt32(fy2);
                    //                            DateTime myDate1 = new DateTime(y1, m1, d1, h1, mm1, ss1);
                    //                            DateTime myDate2 = new DateTime(y2, m2, d2, h2, mm2, ss2);

                    //                            TimeSpan myDateResult;

                    //                            myDateResult = myDate2 - myDate1;
                    //                            day = myDateResult.Days.ToString();
                    //                            hourr = myDateResult.Hours.ToString();
                    //                            minytt = myDateResult.Minutes.ToString();
                    //                            secc = myDateResult.Seconds.ToString();
                    //                            du = day + "d" + " " + hourr.ToString() + "h" + " " + minytt.ToString() + "m" + " " + secc.ToString() + "s";
                    //                            day = "";
                    //                            hourr = "";
                    //                            minytt = "";
                    //                            secc = "";
                    //                            occrtc = "";
                    //                            resrtc = "";
                    //                        }
                    //                        IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Duration]=('" + du + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][5].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][11].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][14].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][15].ToString() + "'),[Cumulative Energy kWh]=('" + dtt1.Rows[ii][19].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][20].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][24].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                    //                        cmd = new OleDbCommand(IndexValue, con);
                    //                        cmd.ExecuteScalar();

                    //                        du = "";
                    //                    }
                    //                }
                    //                //IndexValue = "UPDATE  Voltage_tamp SET [Event Type]=('" + dtt1.Rows[ii][0].ToString() + "'),[Event_Status]=('" + dtt1.Rows[ii][1].ToString() + "'),[Real Time Clock (Date and Time)]=('" + dtt1.Rows[ii][3].ToString() + "'),[Voltage]=('" + dtt1.Rows[ii][4].ToString() + "'),[Active ccurrent]=('" + dtt1.Rows[ii][5].ToString() + "'),[SIGNED PF(R-PHASE)]=('" + dtt1.Rows[ii][6].ToString() + "'),[SIGNED PF(Y-PHASE)]=('" + dtt1.Rows[ii][7].ToString() + "'),[SIGNED PF(B-PHASE)]=('" + dtt1.Rows[ii][8].ToString() + "'),[CURRENT(Ir)]=('" + dtt1.Rows[ii][9].ToString() + "'),[CURRENT(Iy)]=('" + dtt1.Rows[ii][10].ToString() + "'),[CURRENT(Ib)]=('" + dtt1.Rows[ii][11].ToString() + "'),[VOLTAGE(Vr)]=('" + dtt1.Rows[ii][12].ToString() + "'),[VOLTAGE(Vy)]=('" + dtt1.Rows[ii][13].ToString() + "'),[VOLTAGE(Vb)]=('" + dtt1.Rows[ii][14].ToString() + "'),[Kwh]=('" + dtt1.Rows[ii][18].ToString() + "'),[Power Factor]=('" + dtt1.Rows[ii][19].ToString() + "') WHERE [Index]=(" + dtt1.Rows[ii][23].ToString() + ") and [Temper_index] = (" + BillIndex + ")";
                    //                //cmd = new OleDbCommand(IndexValue, con);
                    //                //cmd.ExecuteScalar();
                    //                BillIndex++;
                    //            }
                    //            yy++;
                    //        }
                    //        comboBox1.Items.Add("Tamper Profile");
                    //    }
                    //}
                    //catch (Exception o)
                    //{
                    //}
                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing6");
                        if (ds.Tables["Billing6"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                        {
                            string[] arry = new string[13] { "Present", "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "H10", "H11", "H12" };
                            string h = "Select Min(Temp_Index) FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                            OleDbCommand cmd11 = new OleDbCommand(h, con);
                            Int32 bill1 = Int32.Parse((cmd11.ExecuteScalar().ToString()));
                            int Rnum1;
                            int Cnum1;
                            string Query1 = "DELETE * FROM Billing_Profile_sec";
                            cmd = new OleDbCommand(Query1, con);
                            cmd.ExecuteNonQuery();
                            for (Rnum1 = 0; Rnum1 < ds.Tables["Billing6"].Rows.Count; Rnum1++)
                            {
                                string IndexValue = "INSERT INTO Billing_Profile_sec ([Temp_Index],[Index],[History]) VALUES(" + bill1 + "," + ds.Tables["Billing6"].Rows[Rnum1][1].ToString() + ",'" + arry[Rnum1].ToString() + "')";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                // DataRow dr = dt.NewRow();
                                for (Cnum1 = 2; Cnum1 < ds.Tables["Billing6"].Columns.Count; Cnum1++)
                                {
                                    string name = ds.Tables["Billing6"].Columns[Cnum1].ColumnName.ToString();
                                    if (name == "BILLING Date")
                                    {

                                        string yy = ds.Tables["Billing6"].Rows[Rnum1][Cnum1].ToString();
                                        if (yy != "")
                                        {
                                            if (yy == "00/00/00 00:00:00" || yy == "00/00/0000 00:00:00")
                                            {
                                                yy = "01/01/2000 00:00:00";
                                            }
                                            DateTime dateValue3 = DateTime.ParseExact(yy, "dd/MM/yyyy HH:mm:ss", null);
                                            string ggy = "01/01/2000 00:00:00";
                                            DateTime dateValue4 = DateTime.ParseExact(ggy, "dd/MM/yyyy HH:mm:ss", null);
                                            var diffInSeconds = (dateValue3 - dateValue4).TotalSeconds;
                                            IndexValue = "UPDATE  Billing_Profile_sec SET [Timesec]=('" + diffInSeconds + "') WHERE [Index]=(" + ds.Tables["Billing6"].Rows[Rnum1][1].ToString() + ") and [Temp_Index] = (" + bill1 + ")";
                                            cmd = new OleDbCommand(IndexValue, con);
                                            cmd.ExecuteScalar();
                                        }
                                    }
                                    IndexValue = "UPDATE  Billing_Profile_sec SET [" + name + "]=('" + ds.Tables["Billing6"].Rows[Rnum1][Cnum1].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing6"].Rows[Rnum1][1].ToString() + ") and [Temp_Index] = (" + bill1 + ")";
                                    cmd = new OleDbCommand(IndexValue, con);
                                    cmd.ExecuteScalar();

                                    // }
                                }

                                bill1++;
                            }


                            string sql12 = "SELECT * FROM Billing_Profile_sec WHERE [Index] = " + checkindbill1 + " order by  [Timesec] DESC";
                            da = new OleDbDataAdapter(sql12, con);
                            da.Fill(ds, "Billing12");
                            string hf = "Select Min(Temp_Index) FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                            OleDbCommand cmd113 = new OleDbCommand(hf, con);
                            Int32 bill12 = Int32.Parse((cmd113.ExecuteScalar().ToString()));
                            int Rnum;
                            int Cnum;
                            string dbQuery1 = "DELETE * FROM Billing_Profile_up";
                            cmd = new OleDbCommand(dbQuery1, con);
                            cmd.ExecuteNonQuery();
                            string IndexValue1 = "Select Max(Temp_Index) from Billing_Profile_up";
                            //   string IndexValue = "Select [Temp_Index] from Billing_Profile";
                            OleDbDataAdapter tempdaa11 = new OleDbDataAdapter(IndexValue1, con);
                            DataTable tempdtt11 = new DataTable();
                            tempdaa11.Fill(tempdtt11);
                            int BillIndex1;
                            if (tempdtt11.Rows[0][0].ToString() != "")
                            {
                                int[] localIndexArray = new int[tempdtt11.Rows.Count];
                                for (int b = 0; b < tempdtt11.Rows.Count; b++)
                                    localIndexArray[b] = Convert.ToInt32(tempdtt11.Rows[b][0]);

                                BillIndex1 = 1;
                                if (localIndexArray.Length > 0)
                                {
                                    Array.Sort(localIndexArray);
                                    BillIndex1 = localIndexArray[localIndexArray.Length - 1] + 1;
                                }
                            }
                            else
                            {
                                BillIndex1 = 1;
                            }
                            string[] arry1 = new string[4] { "18/07/2017 14:00:00", "18/07/2017 17:00:00", "19/08/2017 00:00:00", "28/05/2018 12:09:00" };
                            Array.Sort(arry1);

                            for (Rnum = 0; Rnum < ds.Tables["Billing12"].Rows.Count; Rnum++)
                            {
                                string IndexValue = "INSERT INTO Billing_Profile_up ([Temp_Index],[Index],[History]) VALUES(" + bill12 + "," + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ",'" + arry[Rnum].ToString() + "')";
                                cmd = new OleDbCommand(IndexValue, con);
                                cmd.ExecuteScalar();
                                // DataRow dr = dt.NewRow();
                                for (Cnum = 2; Cnum < ds.Tables["Billing12"].Columns.Count; Cnum++)
                                {
                                    string name = ds.Tables["Billing12"].Columns[Cnum].ColumnName.ToString();
                                    if (name != "History" && name != "Timesec")
                                    {
                                        IndexValue = "UPDATE  Billing_Profile_up SET [" + name + "]=('" + ds.Tables["Billing12"].Rows[Rnum][Cnum].ToString() + "') WHERE [Index]=(" + ds.Tables["Billing12"].Rows[Rnum][1].ToString() + ") and [Temp_Index] = (" + bill12 + ")";
                                        cmd = new OleDbCommand(IndexValue, con);
                                        cmd.ExecuteScalar();

                                    }
                                }

                                bill12++;
                            }
                            if (ds.Tables["Billing6"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "" && ds.Tables["Billing6"].Rows[0][66].ToString() != "" && ds.Tables["Billing6"].Rows[0][67].ToString() != "" && ds.Tables["Billing6"].Rows[0][68].ToString() != "")
                            {
                                //   LoadSurvey objRpt = new LoadSurvey();
                                comboBox1.Items.Add("POH Profile");
                                comboBox1.Items.Add("Billing Profile");
                                //  programch = true;
                            }
                            else if (ds.Tables["Billing6"].Rows.Count >= 1 && ds.Tables[0].Rows[0][2].ToString() != "")
                            {
                                comboBox1.Items.Add("Billing Profile");
                            }
                        }
                    }
                    catch (Exception o)
                    {
                    }
                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + " order by [Temp_Index]";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing61");
                        sql1 = "SELECT * FROM TODzones WHERE [Index] = " + checkindbill1 + "";
                        // string sql1 = "SELECT * FROM Billing_Profile WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing7");
                        if (ds.Tables["Billing7"].Rows.Count >= 1 && ds.Tables["Billing61"].Rows.Count >= 1 && ds.Tables["Billing61"].Rows[0][2].ToString() != "")
                        {
                            comboBox1.Items.Add("TOD");
                            // programch = true;
                        }
                    }
                    catch (Exception o)
                    {
                    }
                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing8");
                        //  if (ds.Tables["Billing8"].Rows.Count >= 1 && programch==true)
                        if (ds.Tables["Billing8"].Rows.Count >= 1)
                        {
                            //   LoadSurvey objRpt = new LoadSurvey();
                            comboBox1.Items.Add("Programmable Parameter");
                        }
                    }
                    catch (Exception o)
                    {
                    }
                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Programable_parameter WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing9");
                        if (ds.Tables["Billing9"].Rows.Count >= 1)
                        {
                            //   LoadSurvey objRpt = new LoadSurvey();
                            comboBox1.Items.Add("Self Diagnostic");
                        }
                        ds = new DataSet();
                        sql1 = "SELECT * FROM transction_tamper WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing10");
                        if (ds.Tables["Billing10"].Rows.Count >= 1 && ds.Tables[0].Rows[0][3].ToString() != "")
                        {
                            comboBox1.Items.Add("Transaction Event");
                        }
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Active_TODzones WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing11");
                        if (ds.Tables["Billing11"].Rows.Count >= 1)
                        {
                            comboBox1.Items.Add("Active TOD Zone");
                        }
                    }
                    catch (Exception o)
                    {
                    }

                    try
                    {

                        ds = new DataSet();
                        sql1 = "SELECT * FROM passive_TODzones WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing12");
                        if (ds.Tables["Billing12"].Rows.Count >= 1)
                        {
                            comboBox1.Items.Add("Passive TOD Zone");
                        }
                    }
                    catch (Exception o)
                    {
                    }
                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM Active_Season WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing13");
                        if (ds.Tables["Billing13"].Rows.Count >= 1)
                        {
                            //   LoadSurvey objRpt = new LoadSurvey();
                            comboBox1.Items.Add("Active Season");
                        }
                    }
                    catch (Exception o)
                    {
                    }
                    try
                    {
                        ds = new DataSet();
                        sql1 = "SELECT * FROM passive_Season WHERE [Index] = " + checkindbill1 + "";
                        da = new OleDbDataAdapter(sql1, con);
                        da.Fill(ds, "Billing14");
                        if (ds.Tables["Billing14"].Rows.Count >= 1)
                        {
                            comboBox1.Items.Add("Passive Season");
                        }
                    }
                    catch (Exception o)
                    {
                    }
                    con.Close();
                }
                con.Close();
            }
            catch (Exception o)
            {

            }

        }


        private void button4_Click(object sender, EventArgs e)
        {
            con = new OleDbConnection(ConnectionString);
            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            listBox1.Items.Clear();
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                mtrrtc = dt.Rows[i][0].ToString();
                mtrrtc1 = dt.Rows[i][1].ToString();
                if (mtrrtc != "" && mtrrtc1 != "")
                {
                    cmmtr = mtrrtc + " " + mtrrtc1;
                    //  cmmtr = mtrrtc + "  " + mtrrtc1;
                    listBox1.Items.Add(cmmtr);
                }
                listView1.BackColor = Color.Gray;
                //  listView1.Items.Add(cmmtr);
                //  listBox3.Items.Add(dt.Rows[i][0]);
                if (listBox1.Items.Count > 0)
                    listBox1.SelectedIndex = 0;

            }
        }

        private void listView1_SelectedIndexChanged(object sender, EventArgs e)
        {
            listBox1.Items.Clear();
            string cmriid = listView1.FocusedItem.Text.ToString();
            string sql = "SELECT * FROM CMRIID where Cmriid = '" + cmriid + "'";
            //  string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
            OleDbDataAdapter dscmd = new OleDbDataAdapter(sql, con);
            DataTable ds = new DataTable();
            dscmd.Fill(ds);
            for (int i = 0; i < ds.Rows.Count; i++)
            {
                string mr = ds.Rows[i][4].ToString();
                string query = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl where [Index] = " + mr + "";
                dscmd = new OleDbDataAdapter(query, con);
                DataTable ds1 = new DataTable();
                dscmd.Fill(ds1);
               
                for (int i1 = 0; i1 < ds1.Rows.Count; i1++)
                {
                    mtrrtc = ds1.Rows[i1][0].ToString();
                    mtrrtc1 = ds1.Rows[i1][1].ToString();
                    if (mtrrtc != "" && mtrrtc1 != "")
                    {
                        cmmtr = mtrrtc + " " + mtrrtc1;
                        //  cmmtr = mtrrtc + "  " + mtrrtc1;
                        listBox1.Items.Add(cmmtr);
                    }
                    //  listView1.Items.Add(cmmtr);
                    //  listBox3.Items.Add(dt.Rows[i][0]);
                    if (listBox1.Items.Count > 0)
                        listBox1.SelectedIndex = 0;

                }
            }
        }
     
        private void button5_Click(object sender, EventArgs e)
        {
            string mtr = "";
            string gg = "";
            DataSet ds = new DataSet();
            string g = listBox1.SelectedItem.ToString();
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
                if (hh[2] == "")
                {
                    gg = hh[1] + "  " + hh[3];
                }
                else
                {
                    gg = hh[1] + " " + hh[2];
                }
            }
            string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + gg + "'";
            con.Open();
            OleDbCommand cmd = new OleDbCommand(query, con);
            string checkindbill1 = (cmd.ExecuteScalar().ToString());
            query = "Select [Reversephase] from TransStatus where [Index] = " + checkindbill1 + "";
           // con.Open();
            OleDbCommand cmd1 = new OleDbCommand(query, con);
            string reversephase = (cmd1.ExecuteScalar().ToString());
           // query = "Select [Voltage]from Instantaneousproile where [Index] = '" + checkindbill1 + "'";
           //// con.Open();
           // OleDbCommand cmd2 = new OleDbCommand(query, con);
           // string value = (cmd.ExecuteScalar().ToString());
           // if (value == "")
           // {
           //     string type = "3P";
            string sql1 = "SELECT [VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)] FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
                da = new OleDbDataAdapter(sql1, con);
                da.Fill(ds, "Billing1");
                Phaser cP = new Phaser(reversephase, mtr, gg, ds.Tables["Billing1"].Rows[0][0].ToString(), ds.Tables["Billing1"].Rows[0][1].ToString(), ds.Tables["Billing1"].Rows[0][2].ToString(), ds.Tables["Billing1"].Rows[0][3].ToString(), ds.Tables["Billing1"].Rows[0][4].ToString(), ds.Tables["Billing1"].Rows[0][5].ToString(), ds.Tables["Billing1"].Rows[0][6].ToString(), ds.Tables["Billing1"].Rows[0][7].ToString(), ds.Tables["Billing1"].Rows[0][8].ToString());
                cP.Show();
                con.Close();
            
            //else
            //{
            //    string type = "1P";
            //    string sql1 = "SELECT [VOLTAGE(Vr)],[VOLTAGE(Vy)],[VOLTAGE(Vb)],[CURRENT(Ir)],[CURRENT(Iy)],[CURRENT(Ib)],[SIGNED PF(R-PHASE)],[SIGNED PF(Y-PHASE)],[SIGNED PF(B-PHASE)] FROM Instantaneousprofile WHERE [Index] = " + checkindbill1 + "";
            //    da = new OleDbDataAdapter(sql1, con);
            //    da.Fill(ds, "Billing1");
            //    Phaser cP = new Phaser(type, reversephase, mtr, gg, ds.Tables["Billing1"].Rows[0][0].ToString(), ds.Tables["Billing1"].Rows[0][1].ToString(), ds.Tables["Billing1"].Rows[0][2].ToString(), ds.Tables["Billing1"].Rows[0][3].ToString(), ds.Tables["Billing1"].Rows[0][4].ToString(), ds.Tables["Billing1"].Rows[0][5].ToString(), ds.Tables["Billing1"].Rows[0][6].ToString(), ds.Tables["Billing1"].Rows[0][7].ToString(), ds.Tables["Billing1"].Rows[0][8].ToString());
            //    cP.Show();
            //}
               // con.Close();
            
           
          
        }

        private void listBox1_KeyDown(object sender, KeyEventArgs e)
        {

        }

        private void listBox1_DrawItem(object sender, DrawItemEventArgs e)
        {

        }

        private void button6_Click(object sender, EventArgs e)
        {
            con.Close();
            //Application.Exit();
            con = new OleDbConnection(ConnectionString);
            //  c = new OleDbConnection();
            //  c.ConnectionString = BCSConnectionString;
            con.Open();
            DialogResult dialogresult = MessageBox.Show("Do you want to continue to Erase All Data", "Attention !!!", MessageBoxButtons.YesNo, MessageBoxIcon.Exclamation);
            if (dialogresult == DialogResult.Yes)
            {
                // c = new OleDbConnection();

                string dbQuery = "DELETE * FROM NamePlate_Details";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_TODzones_Up";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM NonRollOver_tamp";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Current_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Current_Temper_statusSort_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Up_Voltage_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM Up_Current_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();

                dbQuery = "DELETE * FROM TODzones_Up";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM CMRIID";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Instantaneousprofile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM LoadSuervay";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM TransStatus";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM GeneralTbl";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Power_Tmp_Log";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Billing_Profile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Day_Load_Profile";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM TODzones";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Active_calender";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_calender";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Active_Season";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_Season";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Active_Week";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_Week";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Active_TODzones";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM passive_TODzones";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Programable_parameter";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM CMRIID";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM transction_tamper";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM consumer_report";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Power_Tmp_Log";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Power_Tmp_Log_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Up_Power_Tmp_Log";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Temper_statusSort_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Voltage_tamp";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Voltage_Temper_statusSort";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                dbQuery = "DELETE * FROM Voltage_Temper_statusSort_Timespan";
                cmd = new OleDbCommand(dbQuery, con);
                cmd.ExecuteNonQuery();
                //cmd = new OleDbCommand(dbQuery, c);
                //cmd.ExecuteNonQuery();
                MessageBox.Show("Erasing Data Successfull...");
                cmd = new OleDbCommand(dbQuery, con);
                con.Close();
            }
            con = new OleDbConnection(ConnectionString);
            string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
            DataTable dt = new DataTable();
            OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
            da.Fill(dt);
            listBox1.Items.Clear();
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                mtrrtc = dt.Rows[i][0].ToString();
                mtrrtc1 = dt.Rows[i][1].ToString();
                if (mtrrtc != "" && mtrrtc1 != "")
                {
                    cmmtr = mtrrtc + " " + mtrrtc1;
                    //  cmmtr = mtrrtc + "  " + mtrrtc1;
                    listBox1.Items.Add(cmmtr);
                }
                //  listBox3.Items.Add(dt.Rows[i][0]);
                if (listBox1.Items.Count > 0)
                    listBox1.SelectedIndex = 0;
            }
            con.Close();
        }

        private void button7_Click(object sender, EventArgs e)
        {
            con.Close();
            if (listBox1.SelectedIndex != -1)
            {
                string[] listall = new string[0];
            //   string nm = listBox1
                foreach(object obj in listBox1.SelectedItems)
                {
                    Array.Resize(ref listall, listall.Length + 1);
                    listall[listall.Length - 1] = obj.ToString();
                }
                for(int t=0;t<listall.Length;t++)
                {
                string delete = listall[t].ToString();
              //  string delete = listBox1.SelectedItem.ToString();
                string mtr = "";
                string rtc = "";
                if (delete.Length < 7)
                {


                    mtr = delete.Substring(0, 6);
                    rtc = delete.Substring(7, 14);

                }
                else
                {
                    string[] hh = new string[0];
                    string[] ar = new string[1] { " " };

                    hh = delete.Split(' ', '\r');

                    mtr = hh[0];
                    if (hh.Length > 2)
                    {
                        if (hh[2] == "")
                        {
                            rtc = hh[1] + "  " + hh[3];
                        }
                        else
                        {
                            rtc = hh[1] + " " + hh[2];
                        }
                    }
                    else
                    {
                        if (hh[1] == "")
                        {
                            //con.Open();
                            //int inh = Convert.ToInt16(listBox1.SelectedIndex) + 1;
                            //string dbQuery = "DELETE * FROM NamePlate_Details WHERE [Index] = " + inh + "";
                            //OleDbCommand cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Billing_Profile WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM CMRIID WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Instantaneousprofile WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM LoadSuervay WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM TransStatus WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM GeneralTbl WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Power_Tmp_Log WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Temper_statusSort WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();

                            //dbQuery = "DELETE * FROM Day_Load_Profile WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM TODzones WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Active_calender WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM passive_calender WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Active_Season WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM passive_Season WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Active_Week WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM passive_Week WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Active_TODzones WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM passive_TODzones WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM Programable_parameter WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM CMRIID WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            //dbQuery = "DELETE * FROM transction_tamper WHERE [Index] = " + inh + "";
                            //cmd = new OleDbCommand(dbQuery, con);
                            //cmd.ExecuteNonQuery();
                            ////cmd = new OleDbCommand(dbQuery, c);
                            ////cmd.ExecuteNonQuery();
                            //MessageBox.Show("Erasing Data Successfull...");
                            //con.Close();
                        }
                    }
                }
            //    string mtr = delete.Substring(0, 6);
             //   string rtc = delete.Remove(0, 7);
                if (con.State == ConnectionState.Closed)
                    con.Open();
                string query = "Select [Index] from GeneralTbl where [Real Time Clock (Date and Time)] = '" + rtc + "'";
                OleDbCommand cmd = new OleDbCommand(query, con);
                string checkindbill11 = (cmd.ExecuteScalar().ToString());
                query = "Select [Real Time Clock (Date and Time)] from GeneralTbl where [Index] = " + checkindbill11 + "";
                OleDbCommand cmd1 = new OleDbCommand(query, con);
                string checkindbill1 = (cmd1.ExecuteScalar().ToString());
                //   string sql = "SELECT MeterSerialNo FROM GeneralTbl where MeterSerialNo BETWEEN '" + maskedTextBox3.Text + "' AND '" + maskedTextBox4.Text + "';";
                //string qry = "Select [Index] from GeneralTbl where [MeterSerialNo]='" + mtr + "'";

                //cmd = new OleDbCommand(qry, con);
                //int checkindbill = Convert.ToInt32(cmd.ExecuteScalar());
                DataTable dss = new DataTable();
                if (checkindbill1 == rtc)
                {
                    string[] tablesArray = new string[] { "CMRIID", "TransStatus", "Instantaneousprofile", "LoadSuervay", "Power_Tmp_Log", "GeneralTbl", "Temper_statusSort", "Billing_Profile", "Day_Load_Profile", "TODzones", "Active_calender", "passive_calender", "Active_Season", "passive_Season", "Active_Week", "passive_Week", "Active_TODzones", "passive_TODzones", "Programable_parameter", "CMRIID", "transction_tamper", "consumer_report" };
                    for (int i = 0; i < tablesArray.Length; i++)
                    {
                        if (tablesArray[i] == "consumer_report")
                        {
                             string sql = "SELECT * FROM GeneralTbl WHERE [MeterserialNo] = '" + mtr + "'";
                            //  sql = "SELECT * FROM consumer_report WHERE [Index] = " + (listBox3.SelectedIndex + 1).ToString() + "";
                            //    sql = "SELECT * FROM UploadTxtfile WHERE [MeterserialNo] = '" + (listBox3.SelectedItem).ToString() + "'";
                           OleDbDataAdapter da1 = new OleDbDataAdapter(sql, con);
                            da1.Fill(dss);
                            if (dss.Rows.Count == 0)
                            {
                                string qry = "Delete * from " + tablesArray[i] + " where [MeterserialNo] = '" + mtr + "'";
                                /// string query = "DROP table " + tablesArray[i];
                                cmd = new OleDbCommand(qry, con);
                                cmd.ExecuteScalar();
                            }
                        }
                        else
                        {
                            string qry = "Delete * from " + tablesArray[i] + " where [Index] = " + checkindbill11 + "";
                            /// string query = "DROP table " + tablesArray[i];
                            cmd = new OleDbCommand(qry, con);
                            cmd.ExecuteScalar();
                        }
                    }
                }
                con = new OleDbConnection(ConnectionString);
                string query1 = "Select [MeterSerialNo],[Real Time Clock (Date and Time)] from GeneralTbl order by [Index]";
                DataTable dt = new DataTable();
                OleDbDataAdapter da = new OleDbDataAdapter(query1, con);
                da.Fill(dt);
                listBox1.Items.Clear();
                for (int i = 0; i < dt.Rows.Count; i++)
                {
                    mtrrtc = dt.Rows[i][0].ToString();
                    mtrrtc1 = dt.Rows[i][1].ToString();
                    if (mtrrtc != "" && mtrrtc1 != "")
                    {
                        cmmtr = mtrrtc + " " + mtrrtc1;
                        //  cmmtr = mtrrtc + "  " + mtrrtc1;
                        listBox1.Items.Add(cmmtr);
                    }
                    //  listBox3.Items.Add(dt.Rows[i][0]);
                    if (listBox1.Items.Count > 0)
                        listBox1.SelectedIndex = 0;
                }
            }
            }
            con.Close();
        }

        private void comboBox1_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void dateTimePicker1_ValueChanged(object sender, EventArgs e)
        {

        }

        private void comboBox3_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

        private void crystalReportViewer1_Load(object sender, EventArgs e)
        {
           // int hh = crystalReportViewer1.

        }

        private void crystalReportViewer1_Load_1(object sender, EventArgs e)
        {

        }

    
    }
}

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Data.OleDb;
using System.Configuration;
using System.Data;

namespace dlsm
{
    //string AName = anAutomationElement.Current.Name;
    static class CreateTables
    {
        static string ConnectionString = ConfigurationManager.AppSettings["ConnectionString"];
        static OleDbConnection con = new OleDbConnection(ConnectionString);
        public static void CreateAllTables()
        {
            if (con.State == ConnectionState.Closed)
                con.Open();
            string query = "";
            OleDbCommand cmd;
            try
            {
                //if (!TableExist("Current_Temper_statusSort"))
                //{
                //    query = "Create table Current_Temper_statusSort( Event_Type varchar(255),Temper_index Integer IDENTITY PRIMARY KEY, Index Integer)";
                //   // query = "Create table Current_Temper_statusSort( Event_Type varchar(255), BillIndex Integer IDENTITY PRIMARY KEY, Indx Integer)";
                //    cmd = new OleDbCommand(query, con);
                //    cmd.ExecuteScalar();
                //}
                if (!TableExist("Current_Temper_statusSort"))
                {// SIGNED_PF(YPHASE) varchar(255), SIGNED_PF(BPHASE) varchar(255), CURRENT(Ir) varchar(255), CURRENT(Iy) varchar(255), CURRENT(Ib) varchar(255), VOLTAGE(Vr) varchar(255), VOLTAGE(Vy) varchar(255), VOLTAGE(Vb) varchar(255),Neutral_Current varchar(255),Phase_Current varchar(255),Cumulative_Energy_kVAh varchar(255),Cumulative_Energy_kWh varchar(255),Power_Factor varchar(255),TRANSACTION_TAMP_EVENT varchar(255),OTHER_TAMPER_EVENT varchar(255)
                    //query = "Create table Current_Temper_statusSort( Event_Type varchar(255), Event_Status varchar(255), Event_Code varchar(255), RTC varchar(255), Voltage varchar(255), Active_ccurrent varchar(255), SIGNED_PF(R-PHASE) varchar(255), SIGNED_PF(Y-PHASE) varchar(255), SIGNED_PF(B-PHASE) varchar(255), CURRENT(Ir) varchar(255), CURRENT(Iy) varchar(255), CURRENT(Ib) varchar(255), VOLTAGE(Vr) varchar(255), VOLTAGE(Vy) varchar(255), VOLTAGE(Vb) varchar(255),Neutral_Current varchar(255),Phase_Current varchar(255),Cumulative_Energy_kVAh varchar(255),Cumulative_Energy_kWh varchar(255),Power_Factor varchar(255),TRANSACTION_TAMP_EVENT varchar(255),OTHER_TAMPER_EVENT varchar(255),Temper_index Integer IDENTITY PRIMARY KEY,Index Integer)";
                    query = "Create table Current_Temper_statusSort( Event_Type varchar(255), Event_Status varchar(255), Event_Code varchar(255), RTC varchar(255), Voltage varchar(255), Active_ccurrent varchar(255), SIGNED_PF_RPHASE varchar(255),Temper_index Integer IDENTITY PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Voltage_Temper_statusSort"))
                {
                    query = "Create table Voltage_Temper_statusSort(Event Type varchar(255),  Event_Status varchar(255), Event_Code varchar(255), RTC varchar(255), Voltage varchar(255), Active ccurrent varchar(255), SIGNED PF(R-PHASE) varchar(255), SIGNED PF(Y-PHASE) varchar(255), SIGNED PF(B-PHASE) varchar(255), CURRENT(Ir) varchar(255), CURRENT(Iy) varchar(255), CURRENT(Ib) varchar(255), VOLTAGE(Vr) varchar(255), VOLTAGE(Vy) varchar(255), VOLTAGE(Vb) varchar(255), Neutral Current varchar(255), Phase Current varchar(255), Cumulative Energy kVAh varchar(255), Cumulative Energy kWh varchar(255), Power Factor varchar(255), TRANSACTION TAMP EVENT varchar(255), OTHER TAMPER EVENT varchar(255),Temper_index Integer IDENTITY PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Voltage_Temper_statusSort_Timespan"))
                {
                    query = "Create table Voltage_Temper_statusSort_Timespan(Event Type varchar(255),  Event_Status varchar(255), Event_Code varchar(255), RTC varchar(255), Timesec varchar(255), Voltage varchar(255), Active ccurrent varchar(255), SIGNED PF(R-PHASE) varchar(255), SIGNED PF(Y-PHASE) varchar(255), SIGNED PF(B-PHASE) varchar(255), CURRENT(Ir) varchar(255), CURRENT(Iy) varchar(255), CURRENT(Ib) varchar(255), VOLTAGE(Vr) varchar(255), VOLTAGE(Vy) varchar(255), VOLTAGE(Vb) varchar(255), Neutral Current varchar(255), Phase Current varchar(255), Cumulative Energy kVAh varchar(255), Cumulative Energy kWh varchar(255), Power Factor varchar(255), TRANSACTION TAMP EVENT varchar(255), OTHER TAMPER EVENT varchar(255),Temper_index Integer IDENTITY PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Current_Temper_statusSort_Timespan"))
                {
                    query = "Create table Current_Temper_statusSort_Timespan(Event Type varchar(255),  Event_Status varchar(255), Event_Code varchar(255), RTC varchar(255), Timesec varchar(255), Voltage varchar(255), Active ccurrent varchar(255), SIGNED PF(R-PHASE) varchar(255), SIGNED PF(Y-PHASE) varchar(255), SIGNED PF(B-PHASE) varchar(255), CURRENT(Ir) varchar(255), CURRENT(Iy) varchar(255), CURRENT(Ib) varchar(255), VOLTAGE(Vr) varchar(255), VOLTAGE(Vy) varchar(255), VOLTAGE(Vb) varchar(255),Neutral Current varchar(255),Phase Current varchar(255),Cumulative Energy kVAh varchar(255),Cumulative Energy kWh varchar(255),Power Factor varchar(255),TRANSACTION TAMP EVENT varchar(255),OTHER TAMPER EVENT varchar(255) ,Temper_index Integer IDENTITY PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                //InstTamper
                if (!TableExist("Up_Voltage_Temper_statusSort"))
                {
                    query = "Create table Up_Voltage_Temper_statusSort(Sr varchar(255),Event Type varchar(255),Event_Status varchar(255),Event_Code varchar(255),Duration varchar(255),RTC varchar(255),Voltage varchar(255),Active ccurrent varchar(255),SIGNED PF(R-PHASE) varchar(255),SIGNED PF(Y-PHASE) varchar(255),SIGNED PF(B-PHASE) varchar(255),CURRENT(Ir) varchar(255),  CURRENT(Iy) varchar(255), CURRENT(Ib) varchar(255), VOLTAGE(Vr) varchar(255), VOLTAGE(Vy) varchar(255), VOLTAGE(Vb) varchar(255), Neutral Current varchar(255), Phase Current varchar(255), Cumulative Energy kVAh varchar(255), Cumulative Energy kWh varchar(255), Power Factor varchar(255), TRANSACTION TAMP EVENT varchar(255),OTHER TAMPER EVENT varchar(255),Temper_index Integer IDENTITY PRIMARY KEY,Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Up_Current_Temper_statusSort"))
                {
                    query = "Create table Up_Current_Temper_statusSort(Sr varchar(255),Event Type varchar(255), Event_Status varchar(255),Event_Code varchar(255),Duration varchar(255),RTC varchar(255),Voltage varchar(255),Active ccurrent varchar(255),SIGNED PF(R-PHASE) varchar(255),SIGNED PF(Y-PHASE) varchar(255),SIGNED PF(B-PHASE) varchar(255),CURRENT(Ir) varchar(255),CURRENT(Iy) varchar(255),CURRENT(Ib) varchar(255),VOLTAGE(Vr) varchar(255),VOLTAGE(Vy) varchar(255),VOLTAGE(Vb) varchar(255),Neutral Current varchar(255),Phase Current varchar(255),Cumulative Energy kVAh varchar(255),Cumulative Energy kWh varchar(255),Power Factor varchar(255),TRANSACTION TAMP EVENT varchar(255),OTHER TAMPER EVENT varchar(255),Temper_index Integer IDENTITY PRIMARY KEY,Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("passive_TODzones_Up"))
                {
                    query = "Create table passive_TODzones_Up(Totalzones varchar(255),  Tarrif varchar(255), Timing varchar(255), TOD3 time varchar(255), TOD4 time varchar(255), TOD5 time varchar(255), TOD6 time varchar(255), TOD7 time varchar(255), TOD8 time varchar(255), TOD9 time varchar(255), TOD10 time varchar(255), Temp_Index Integer IDENTITY PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Temper_statusSort"))
                {
                    query = "Create table Temper_statusSort(Event Type varchar(255),  Event_Status varchar(255), Event_Code varchar(255), RTC varchar(255), Voltage varchar(255), Active ccurrent varchar(255), SIGNED PF(R-PHASE) varchar(255), SIGNED PF(Y-PHASE) varchar(255), SIGNED PF(B-PHASE) varchar(255), CURRENT(Ir) varchar(255), CURRENT(Iy) varchar(255), CURRENT(Ib) varchar(255), VOLTAGE(Vr) varchar(255), VOLTAGE(Vy) varchar(255),VOLTAGE(Vb) varchar(255), Neutral Current varchar(255), Phase Current varchar(255), Cumulative Energy kVAh varchar(255), Cumulative Energy kWh varchar(255),Power Factor varchar(255), TRANSACTION TAMP EVENT varchar(255), OTHER TAMPER EVENT varchar(255), Temper_index Integer PRIMARY KEY,Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("NamePlate_Details"))
                {
                    query = "Create table NamePlate_Details(Index Integer,  Data_Name varchar(255), METER Make varchar(255), FIRMWARE VERSION NO varchar(255), METER TYPE varchar(255), Category varchar(255), Meter Rating varchar(255), MANUFACTURE YEAR varchar(255), SERIAL NO varchar(255), DEMAND INT PERIOD varchar(255), PROFILE CAPTURE PERIOD varchar(255), Tamper Count varchar(255), Billing Count varchar(255), Programing Count varchar(255), POWER TAMPER EVENT varchar(255), TRANSACTION TAMP EVENT varchar(255), OTHER TAMPER EVENT varchar(255), NONROLLOVER TAMP EVENT varchar(255), AVAILABLE BILLINGPERIOD varchar(255),CURRENT TAMP EVENT varchar(255),MANUFACTURER NAME varchar(255),CT RATIO varchar(255),PT RATIO varchar(255),Data varchar(255))";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Power_Tmp_Log"))
                {
                    query = "Create table Power_Tmp_Log(Temp_Index Integer PRIMARY KEY,  Index Integer, RTC varchar(255), Voltage varchar(255), Active ccurrent varchar(255), Cumulative Energy kWh varchar(255), Power Factor varchar(255), Event Type varchar(255), Event_Status varchar(255), Event_Code varchar(255))";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("GeneralTbl"))
                {
                    query = "Create table GeneralTbl(MeterSerialNo varchar(255),  Date varchar(255), RTC varchar(255), Logical Device name varchar(255), Demand Period varchar(255), Profile Period varchar(255), MANUFACTURE YEAR varchar(255), METER TYPE varchar(255), Meter Rating varchar(255), Category varchar(255), PT Ratio varchar(255), RSDevice varchar(255), PcDwnldTime varchar(255), CMRI RTC varchar(255), CT Ratio varchar(255), CMRI ID varchar(255), MeterDetail varchar(255), MeterVersion varchar(255), PFR Integer, PFY varchar(255), EpromStatus Integer, RtcStatus Integer, BatteryStatus Integer, selfDiagnostic varchar(255), CMRIPCRTC varchar(255), loadday varchar(255), Tamper Count varchar(255), Programing Count varchar(255), Billing Count varchar(255), POWER TAMPER EVENT varchar(255), TRANSACTION TAMP EVENT varchar(255), OTHER TAMPER EVENT varchar(255), NONROLLOVER TAMP EVENT varchar(255), AVAILABLE BILLINGPERIOD varchar(255), CURRENT TAMP EVENT varchar(255), VOLTAGE TAMP PROFILE varchar(255), POWER FAILURES COUNT 3P varchar(255), Phase Sequence varchar(255), Voltage Sequence varchar(255), Index Integer PRIMARY KEY)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }

                if (!TableExist("TransStatus"))
                {
                    query = "Create table TransStatus(EpromStatus varchar(255),  RtcStatus varchar(255), BatteryStatus varchar(255), BILLDAY varchar(255), Reversephase varchar(255), Volatgephase varchar(255), Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }

                if (!TableExist("LoadSuervay"))
                {
                    query = "Create table LoadSuervay(Block Kwh varchar(255),  Block Kvah varchar(255), Average Voltage varchar(255), RTC varchar(255), kW varchar(255), Average CURRENT(Ir) varchar(255), AVERAGE CURRENT(Iy) varchar(255), Avg VOLTAGE(Vb) varchar(255), Avg CURRENT(Ib) varchar(255), Avg VOLTAGE(Vy) varchar(255), Avg CURRENT(Iy) varchar(255), Avg VOLTAGE(Vr) varchar(255), Avg CURRENT(Ir) varchar(255), Block energy Kvarh-lag varchar(255), Block energy Kvarh-lead varchar(255),Block_Kwh_Mul_IP varchar(255),Block_Kvah_mUL_ip varchar(255),LS_Index Integer IDENTITY PRIMARY KEY, Index Integer,DATEONLY varchar(255),Average PF varchar(255),Average Current varchar(255),Average Neutral Current varchar(255))";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Instantaneousprofile"))
                {
                    query = "Create table Instantaneousprofile(SERIAL NO varchar(255),RTC varchar(255), Voltage varchar(255), Phase Current varchar(255),  Neutral Current varchar(255), Power Factor varchar(255), Frequency varchar(255), Active power varchar(255), Apparent power varchar(255), Cumulative Energy kWh varchar(255), Cumulative Energy kVAh varchar(255), Maximum Demand - kW varchar(255), MD kW -Date & Time varchar(255), Maximum Demand -  kVA varchar(255), MD kVA  -Date & Time varchar(255), POH varchar(255), POWER FAILURES;IN 3P varchar(255), Average Voltage varchar(255), Block Kwh varchar(255), Block Kvah varchar(255), BILLING Date varchar(255), TZ1 kwh varchar(255), TZ2 kwh varchar(255), TZ3 kwh varchar(255), TZ4 kwh varchar(255), TZ5 kwh varchar(255), TZ6 kwh varchar(255), TZ7 kwh varchar(255), TZ8 kwh varchar(255), TZ1 kvah varchar(255), TZ2 kvah varchar(255), TZ3 kvah varchar(255),TZ4 kvah varchar(255),TZ5 kvah varchar(255),TZ6 kvah varchar(255),TZ7 kvah varchar(255),TZ8 kvah varchar(255),Active ccurrent varchar(255),Total power on time varchar(255),Tamper Count varchar(255),Billing Count varchar(255),Programing Count varchar(255),Location varchar(255),POWER FAILURE DURATION varchar(255),POWER FAILURES COUNT 3P varchar(255),SIGNED ACTIVE POWER varchar(255),SIGNED PF(B-PHASE) varchar(255),VOLTAGE(Vb) varchar(255),CURRENT(Ib) varchar(255),SIGNED PF(Y-PHASE) varchar(255),VOLTAGE(Vy) varchar(255),CURRENT(Iy) varchar(255),SIGNED PF(R-PHASE) varchar(255),VOLTAGE(Vr) varchar(255),CURRENT(Ir) varchar(255),INSTANT 3-PHASE PF varchar(255),CUMM ENERGY KVARH LAG varchar(255),APPARENT POWER(KVA) varchar(255),CUMM ENERGY KVARH LEAD varchar(255),REACTIVE POWER(Kvar) varchar(255),SelfDiagnostic varchar(255),Cumulative Earth kWh varchar(255),Cumulative Reverse kWh varchar(255),Cumulative Neutral Loss kWh varchar(255), Index Integer IDENTITY PRIMARY KEY)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Billing_Profile"))
                {
                    query = "Create table Billing_Profile(Temp_Index Integer IDENTITY PRIMARY KEY,  Index Integer, BILLING Date varchar(255), BP Average power factor varchar(255), Cumulative Energy kWh varchar(255), Cumulative Energy TZ1kWh varchar(255), Cumulative Energy TZ2kWh varchar(255), Cumulative Energy TZ3kWh varchar(255), Cumulative Energy TZ4kWh varchar(255), Cumulative Energy TZ5kWh varchar(255), Cumulative Energy TZ6kWh varchar(255), Cumulative Energy TZ7kWh varchar(255), Cumulative Energy TZ8kWh varchar(255), Cumulative Energy TZ9kWh varchar(255), CUMM ENERGY KVARH LAG varchar(255), CUMM ENERGY KVARH LEAD varchar(255), Cumulative Energy kVAh varchar(255), Cumulative Energy TZ1kVAh varchar(255), Cumulative Energy TZ2kVAh varchar(255), Cumulative Energy TZ3kVAh varchar(255), Cumulative Energy TZ4kVAh varchar(255), Cumulative Energy TZ5kVAh varchar(255), Cumulative Energy TZ6kVAh varchar(255), Cumulative Energy TZ7kVAh varchar(255), Cumulative Energy TZ8kVAh varchar(255), Maximum Demand - kW varchar(255), MD kW -Date & Time varchar(255), Maximum Demand - TZ1kW varchar(255), MD TZ1kW -Date & Time varchar(255), Maximum Demand - TZ2kW varchar(255), MD TZ2kW -Date & Time varchar(255), Maximum Demand - TZ3kW varchar(255), MD TZ3kW -Date & Time varchar(255), Maximum Demand - TZ4kW varchar(255), MD TZ4kW -Date & Time varchar(255), Maximum Demand - TZ5kW varchar(255), MD TZ5kW -Date & Time varchar(255), Maximum Demand - TZ6kW varchar(255), MD TZ6kW -Date & Time varchar(255), Maximum Demand - TZ7kW varchar(255), MD TZ7kW -Date & Time varchar(255), Maximum Demand - TZ8kW varchar(255), MD TZ8kW -Date & Time varchar(255), Maximum Demand -  kVA varchar(255), MD kVA  -Date & Time varchar(255), Maximum Demand -  TZ1kVA varchar(255), MD TZ1kVA  -Date & Time varchar(255), Maximum Demand -  TZ2kVA varchar(255), MD TZ2kVA  -Date & Time varchar(255), Maximum Demand -  TZ3kVA varchar(255), MD TZ3kVA  -Date & Time varchar(255), Maximum Demand -  TZ4kVA varchar(255), MD TZ4kVA  -Date & Time varchar(255), Maximum Demand -  TZ5kVA varchar(255), MD TZ5kVA  -Date & Time varchar(255), Maximum Demand -  TZ6kVA varchar(255), MD TZ6kVA  -Date & Time varchar(255), Maximum Demand -  TZ7kVA varchar(255), MD TZ7kVA  -Date & Time varchar(255),Maximum Demand -  TZ8kVA varchar(255),MD TZ8kVA  -Date & Time varchar(255),Monthly Tamper Count varchar(255),History varchar(255),Total power on time varchar(255),POH varchar(255),Tamper Count varchar(255),POH(RPh) varchar(255),POH(YPh) varchar(255),POH(BPh) varchar(255),MinVolatge varchar(255))";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("CMRIID"))
                {
                    query = "Create table CMRIID(Cmriid varchar(255),  CMRIRTC varchar(255), BCSTIME varchar(255), DUMPTIME varchar(255),Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("TODzones_Up"))
                {
                    query = "Create table TODzones_Up(Totalzones varchar(255),  Tarrif varchar(255), Timing varchar(255), TOD3 time varchar(255), TOD4 time varchar(255), TOD5 time varchar(255), TOD6 time varchar(255), TOD7 time varchar(255), TOD8 time varchar(255), TOD9 time varchar(255), TOD10 time varchar(255), Temp_Index Integer IDENTITY PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("NonRollOver_tamp"))
                {
                    query = "Create table NonRollOver_tamp(Event Type varchar(255),  Event_Status varchar(255), Event_Code varchar(255), Duration varchar(255), RTC varchar(255), Voltage varchar(255), Active ccurrent varchar(255), SIGNED PF(R-PHASE) varchar(255), SIGNED PF(Y-PHASE) varchar(255), SIGNED PF(B-PHASE) varchar(255), CURRENT(Ir) varchar(255), CURRENT(Iy) varchar(255), CURRENT(Ib) varchar(255), VOLTAGE(Vr) varchar(255),VOLTAGE(Vy) varchar(255),VOLTAGE(Vb) varchar(255),Neutral Current varchar(255),Phase Current varchar(255),kVAh varchar(255),Kwh varchar(255),Power Factor varchar(255),TRANSACTION TAMP EVENT varchar(255),OTHER TAMPER EVENT varchar(255),Temper_index Integer IDENTITY PRIMARY KEY, Index Integer PRIMARY KEY)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Day_Load_Profile"))
                {
                    query = "Create table Day_Load_Profile(Cumulative Energy kWh varchar(255),  Cumulative Energy kVAh varchar(255), LSPOH varchar(255), RTC varchar(255), Maxkwh varchar(255), Maxkvah varchar(255), Consumption_kWh varchar(255), Consumption_kVAh varchar(255), Index Integer, LS_Index Integer PRIMARY KEY)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("TODzones"))
                {
                    query = "Create table TODzones(Totalzones varchar(255),  TOD1 time varchar(255), TOD2 time varchar(255), TOD3 time varchar(255), TOD4 time varchar(255), TOD5 time varchar(255), TOD6 time varchar(255), TOD7 time varchar(255), TOD8 time varchar(255), TOD9 time varchar(255), TOD10 time varchar(255), Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Active_TODzones"))
                {
                    query = "Create table Active_TODzones(Totalzones varchar(255), Zone varchar(255), Timming varchar(255), TOD1 time varchar(255), TOD2 time varchar(255), TOD3 time varchar(255), TOD4 time varchar(255), TOD5 time varchar(255), TOD6 time varchar(255), TOD7 time varchar(255), TOD8 time varchar(255), TOD9 time varchar(255), TOD10 time varchar(255), Temp_Index Integer PRIMARY KEY,Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }

                if (!TableExist("passive_TODzones"))
                {
                    query = "Create table passive_TODzones(Totalzones varchar(255), Zone varchar(255), Timming varchar(255), TOD1 time varchar(255), TOD2 time varchar(255), TOD3 time varchar(255), TOD4 time varchar(255), TOD5 time varchar(255), TOD6 time varchar(255), TOD7 time varchar(255), TOD8 time varchar(255), TOD9 time varchar(255), TOD10 time varchar(255), Temp_Index Integer PRIMARY KEY,Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Active_calender"))
                {
                    query = "Create table Active_calender(ID Integer, Calender varchar(255),Temp_Index Integer PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("passive_calender"))
                {
                    query = "Create table passive_calender(ID Integer, Calender varchar(255),Temp_Index Integer PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Active_Season"))
                {
                    query = "Create table Active_Season(ID Integer, Calender varchar(255),Active_time varchar(255),week varchar(255),Temp_Index Integer PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("passive_Season"))
                {
                    query = "Create table passive_Season(ID Integer, Calender varchar(255),Active_time varchar(255),week varchar(255),Temp_Index Integer PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Active_Week"))
                {
                    query = "Create table Active_Week(ID Integer, Monday varchar(255), Tuesday varchar(255), Wednesday varchar(255), Thursday varchar(255), Friday varchar(255), Saturday varchar(255), Sunday varchar(255), week varchar(255),  Temp_Index Integer PRIMARY KEY,Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("passive_Week"))
                {
                    query = "Create table passive_Week(ID Integer, Monday varchar(255), Tuesday varchar(255), Wednesday varchar(255), Thursday varchar(255), Friday varchar(255), Saturday varchar(255), Sunday varchar(255), week varchar(255),  Temp_Index Integer PRIMARY KEY,Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Programable_parameter"))
                {
                    query = "Create table Programable_parameter(ID Integer, Programbledate varchar(255),Demand Period varchar(255),Profile Period varchar(255), Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("transction_tamper"))
                {
                    query = "Create table transction_tamper(Event Type varchar(255),Event_Status varchar(255) ,Event_Code varchar(255),RTC varchar(255),Voltage varchar(255),Active ccurrent varchar(255),Cumulative Energy kWh varchar(255),Temper_index Integer PRIMARY KEY, Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("consumer_report"))
                {
                    query = "Create table consumer_report( ConsumerName varchar(255),ConsumerId varchar(255),MeterserialNo varchar(255), Index Integer,Location varchar(255))";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("UploadTxtfile"))
                {
                    query = "Create table UploadTxtfile( ConsumerName varchar(255),ConsumerId varchar(255),MeterserialNo varchar(255),Location varchar(255))";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Power_Tmp_Log"))
                {
                    query = "Create table Power_Tmp_Log(Temp_Index Integer PRIMARY KEY,Index Integer, RTC varchar(255), Voltage varchar(255), Active ccurrent varchar(255), Cumulative Energy kWh varchar(255), Power Factor varchar(255), Event Type varchar(255), Event_Status varchar(255), Event_Code varchar(255))";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Up_Power_Tmp_Log"))
                {
                    query = "Create table Up_Power_Tmp_Log(Temp_Index Integer PRIMARY KEY,Index Integer, RTC varchar(255),Duration varchar(255), Voltage varchar(255), Active ccurrent varchar(255), Cumulative Energy kWh varchar(255), Power Factor varchar(255), Event Type varchar(255), Event_Status varchar(255), Event_Code varchar(255))";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                if (!TableExist("Voltage_tamp"))
                {
                    query = "Create table Voltage_tamp(Sr varchar(255),Event Type varchar(255), Event_Status varchar(255), Event_Code varchar(255), Duration varchar(255), RTC varchar(255), Voltage varchar(255), Active ccurrent varchar(255),SIGNED PF(R-PHASE) varchar(255),SIGNED PF(Y-PHASE) varchar(255),SIGNED PF(B-PHASE) varchar(255),CURRENT(Ir) varchar(255),CURRENT(Iy) varchar(255),CURRENT(Ib) varchar(255),VOLTAGE(Vr) varchar(255),VOLTAGE(Vy) varchar(255),VOLTAGE(Vb) varchar(255),Neutral Current varchar(255),Phase Current varchar(255),Cumulative Energy kVAh varchar(255),Cumulative Energy kWh varchar(255),Power Factor varchar(255),TRANSACTION TAMP EVENT varchar(255),OTHER TAMPER EVENT varchar(255),Temper_index Integer PRIMARY KEY,Index Integer)";
                    cmd = new OleDbCommand(query, con);
                    cmd.ExecuteScalar();
                }
                
                con.Close();
            }
            catch(Exception o)
            {
            }

        }
        public static bool TableExist(string tblname)
        {
            bool exist = false;
            string query = "Select count(*) from " + tblname;
            OleDbCommand cmd = new OleDbCommand(query, con);
            try
            {
                cmd.ExecuteScalar();
                exist = true;
            }
            catch (OleDbException oldb)
            {
                if (oldb.Message == "The Microsoft Jet database engine cannot find the input table or query '" + tblname + "'.  Make sure it exists and that its name is spelled correctly.")
                    exist = false;
            }
            return exist;
        }
    }
}
